import json
import os
import re
import urllib.error
import urllib.request
from collections import defaultdict
from copy import deepcopy
from io import BytesIO

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph


MERGE_TAG_RE = re.compile(r"\{\{\s*(.*?)\s*\}\}", re.DOTALL)
FIELD_RE = re.compile(r"^\s*MERGEFIELD\s+([A-Z0-9_.]+)(.*)$", re.IGNORECASE | re.DOTALL)
LOOP_RE = re.compile(r"^\s*Table(Start|End)\s*:\s*([A-Za-z0-9_.]+)\s*$", re.IGNORECASE)
FORMAT_RE = re.compile(r'(?:\\#\s*("[^"]+"|[^\s]+)|\\\*\s*([A-Za-z]+))', re.IGNORECASE)
IF_BRANCH_RE = re.compile(r'^\s*(.*)\s+"([^"]*)"\s+"([^"]*)"\s*$', re.DOTALL)
IF_COMPARISON_RE = re.compile(r"^\s*(.+?)\s*(=|<>|!=|>=|<=|>|<)\s*(.+?)\s*$", re.DOTALL)
HTML_ESCAPE_TRANSLATION = str.maketrans(
    {"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"}
)

SAMPLE_DATA = {
    "ACCOUNT_NAME": "Acme Financial Group",
    "OPPORTUNITY_NAME": "Enterprise Data Platform — FY2026",
    "OPPORTUNITY_AMOUNT": 127500.0,
    "QUOTE_EXPIRATION_DATE": "2026-12-31",
    "CONTRACT_TERM_MONTHS": 36,
    "PAYMENT_TERMS_DAYS": 30,
    "EFFECTIVE_DATE": "2026-07-01",
    "INITIAL_TERM_MONTHS": 36,
    "ANNUAL_FEE": 42500.0,
    "RENEWAL_TERM_MONTHS": 12,
    "NON_RENEWAL_NOTICE_DAYS": 60,
    "PROCESSING_REGION": "US",
    "HAS_ENHANCED_LIABILITY_CAP": False,
    "AUTO_RENEW": True,
    "PROVIDER_SIGNER": "Morgan Chen, General Counsel",
    "CUSTOMER_SIGNER": "Jordan Lee, VP Procurement",
    "OppLineItems": [
        {
            "PRODUCT_NAME": "Northstar Data Cloud — Enterprise",
            "QUANTITY": 1,
            "UNIT_PRICE": 85000.0,
            "LINE_TOTAL": 85000.0,
            "Discounts": [
                {"DISCOUNT_NAME": "Launch partner incentive", "DISCOUNT_AMOUNT": 5000.0}
            ],
        },
        {
            "PRODUCT_NAME": "Implementation and migration services",
            "QUANTITY": 1,
            "UNIT_PRICE": 42500.0,
            "LINE_TOTAL": 42500.0,
            "Discounts": [
                {"DISCOUNT_NAME": "Services credit", "DISCOUNT_AMOUNT": 2500.0}
            ],
        },
    ],
    "RenewalTerms": [
        {
            "AutoRenewal": [
                {
                    "AUTO_RENEW": True,
                    "NON_RENEWAL_NOTICE_DAYS": 60,
                    "RENEWAL_TERM_MONTHS": 12,
                }
            ]
        }
    ],
    "Approvers": [
        {"SIGNER_NAME": "Jordan Lee", "SIGNER_TITLE": "VP, Procurement"}
    ],
}


def _xml_field_token(instruction):
    instruction = " ".join(instruction.split())
    match = FIELD_RE.match(instruction)
    if match:
        return "{{" + match.group(1).upper() + match.group(2) + "}}"
    if instruction.upper().startswith("IF "):
        return "{" + instruction + "}"
    return None


def _paragraph_text(paragraph, diagnostics=None):
    """Read visible paragraph text while replacing native Word fields by their codes."""
    pieces = []
    field_stack = []

    def visit(node):
        tag = node.tag
        if tag == qn("w:del"):
            if diagnostics is not None:
                diagnostics.append(
                    {"severity": "warning", "message": "Deleted tracked-change text was ignored."}
                )
            return
        if tag == qn("w:fldSimple"):
            token = _xml_field_token(node.get(qn("w:instr"), ""))
            if token:
                pieces.append(token)
            return
        if tag == qn("w:fldChar"):
            kind = node.get(qn("w:fldCharType"))
            if kind == "begin":
                field_stack.append([])
            elif kind == "end" and field_stack:
                instruction = field_stack.pop()
                token = _xml_field_token("".join(instruction))
                if token:
                    if field_stack:
                        field_stack[-1].append(token)
                    else:
                        pieces.append(token)
            return
        if tag == qn("w:instrText"):
            if field_stack:
                field_stack[-1].append(node.text or "")
            return
        if tag == qn("w:delText"):
            return
        if tag == qn("w:t"):
            if not field_stack:
                pieces.append(node.text or "")
            return
        if tag == qn("w:tab"):
            if not field_stack:
                pieces.append("\t")
            return
        if tag in (qn("w:br"), qn("w:cr")):
            if not field_stack:
                pieces.append("\n")
            return
        for child in node:
            visit(child)

    for child in paragraph._p:
        visit(child)
    return "".join(pieces)


def _iter_blocks(parent):
    if hasattr(parent, "element") and hasattr(parent.element, "body"):
        parent_element = parent.element.body
    elif hasattr(parent, "_tc"):
        parent_element = parent._tc
    else:
        parent_element = parent._element

    for child in parent_element.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, parent)
        elif child.tag == qn("w:tbl"):
            yield Table(child, parent)


def _document_parts(document):
    seen = set()
    for section in document.sections:
        for header in (section.header, section.first_page_header, section.even_page_header):
            part_key = str(header.part.partname) if header else None
            if header and part_key not in seen:
                seen.add(part_key)
                yield header, "header"
        for footer in (section.footer, section.first_page_footer, section.even_page_footer):
            part_key = str(footer.part.partname) if footer else None
            if footer and part_key not in seen:
                seen.add(part_key)
                yield footer, "footer"


def _walk_paragraphs(blocks):
    for block in blocks:
        if isinstance(block, Paragraph):
            yield block
        elif isinstance(block, Table):
            for row in block.rows:
                for cell in row.cells:
                    yield from _walk_paragraphs(_iter_blocks(cell))


def _format_switches(expression):
    switches = []
    for match in FORMAT_RE.finditer(expression):
        switches.append(match.group(1) or match.group(2))
    clean = FORMAT_RE.sub("", expression).strip()
    return clean, switches


def _field_name(expression):
    clean, switches = _format_switches(expression)
    return clean.strip().upper(), switches


def _if_branches(expression):
    match = IF_BRANCH_RE.match(expression)
    if not match:
        return None
    condition, truthy, falsy = match.groups()
    return condition.strip(), truthy, falsy


def _parse_if(expression):
    parts = _if_branches(expression)
    if not parts:
        return None
    condition_expression, truthy, falsy = parts
    match = IF_COMPARISON_RE.match(condition_expression)
    if not match:
        return None
    left, operator, right = match.groups()

    def operand(value):
        value = value.strip()
        quoted = len(value) >= 2 and value[0] == '"' and value[-1] == '"'
        if quoted:
            value = value[1:-1].strip()
        merge = MERGE_TAG_RE.fullmatch(value)
        if merge:
            name, _ = _field_name(merge.group(1))
            return name, [name]
        if not quoted and value.casefold() in ("true", "false"):
            return value.casefold(), []
        if not quoted and re.fullmatch(r"-?\d+(?:\.\d+)?", value):
            return value, []
        if not quoted and re.fullmatch(r"[A-Z_][A-Z0-9_.]*", value):
            return value, [value]
        return json.dumps(value), []

    operators = {"=": "==", "<>": "!=", "!=": "!=", ">=": ">=", "<=": "<=", ">": ">", "<": "<"}
    left_expression, left_variables = operand(left)
    right_expression, right_variables = operand(right)
    return {
        "condition": f"{left_expression} {operators[operator]} {right_expression}",
        "then": truthy,
        "else": falsy,
        "variables": list(dict.fromkeys(left_variables + right_variables)),
        "formula": condition_expression,
    }


def _translate_complex_if(expression):
    provider = os.getenv("OPENDOCGEN_LLM_PROVIDER", "openai").lower()
    if provider != "openai":
        return None, f"Unsupported LLM provider '{provider}'; deterministic parsing was used."
    api_key = os.getenv("OPENAI_API_KEY")
    if not api_key:
        return None, None

    request_body = {
        "model": os.getenv("OPENDOCGEN_LLM_MODEL", "gpt-4o-mini"),
        "temperature": 0,
        "messages": [
            {
                "role": "system",
                "content": (
                    "Translate a Microsoft Word IF field expression into a single "
                    "Jinja2 boolean expression. Return only the expression, no code fences."
                ),
            },
            {"role": "user", "content": expression},
        ],
    }
    request = urllib.request.Request(
        "https://api.openai.com/v1/chat/completions",
        data=json.dumps(request_body).encode("utf-8"),
        headers={
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(request, timeout=12) as response:
            result = json.loads(response.read().decode("utf-8"))
        translated = result["choices"][0]["message"]["content"].strip()
        if translated.startswith("```"):
            translated = re.sub(r"^```[^\n]*\n|\n```$", "", translated).strip()
        return translated, None
    except (urllib.error.URLError, KeyError, IndexError, json.JSONDecodeError, TimeoutError) as error:
        return None, f"Optional LLM IF translation failed: {error}"


def _tokenize(text):
    pattern = re.compile(
        r"\{\{.*?\}\}|\{\s*IF\b(?:(?:\{\{.*?\}\})|[^}])*\}",
        re.IGNORECASE | re.DOTALL,
    )
    cursor = 0
    for match in pattern.finditer(text):
        if match.start() > cursor:
            yield "text", text[cursor : match.start()]
        yield ("if" if match.group().lstrip().upper().startswith("{IF") else "tag"), match.group()
        cursor = match.end()
    if cursor < len(text):
        yield "text", text[cursor:]


def _paragraph_cell_id(paragraph):
    parent = paragraph._parent
    return id(parent._tc) if hasattr(parent, "_tc") else None


class CongaParser:
    def __init__(self, docx_bytes):
        try:
            self.document = Document(BytesIO(docx_bytes))
        except Exception as error:
            raise ValueError(f"Unable to read a valid .docx file: {error}") from error
        self.diagnostics = []
        self.variables = {}
        self.loop_nodes = []
        self.conditions = []
        self.schema_fields = defaultdict(list)

    def _all_paragraphs(self):
        for blocks in (list(_iter_blocks(self.document)),):
            yield from _walk_paragraphs(blocks)
        for part, _ in _document_parts(self.document):
            yield from _walk_paragraphs(_iter_blocks(part))

    def _analyze_paragraphs(self, paragraphs):
        self._diagnose_merge_delimiters(paragraphs)
        loop_stack = []
        for paragraph in paragraphs:
            text = _paragraph_text(paragraph, self.diagnostics)
            for kind, token in _tokenize(text):
                if kind == "text":
                    continue
                if kind == "tag":
                    expression = token[2:-2].strip()
                    loop = LOOP_RE.match(expression)
                    if loop:
                        action, dataset = loop.groups()
                        if action.lower() == "start":
                            node = {
                                "dataset": dataset,
                                "depth": len(loop_stack),
                                "fields": [],
                                "children": [],
                            }
                            target = loop_stack[-1]["children"] if loop_stack else self.loop_nodes
                            target.append(node)
                            loop_stack.append(node)
                        elif not loop_stack:
                            self.diagnostics.append(
                                {"severity": "warning", "message": f"TableEnd:{dataset} has no matching TableStart."}
                            )
                        elif loop_stack[-1]["dataset"].casefold() != dataset.casefold():
                            self.diagnostics.append(
                                {
                                    "severity": "warning",
                                    "message": f"TableEnd:{dataset} does not match open TableStart:{loop_stack[-1]['dataset']}.",
                                }
                            )
                        else:
                            loop_stack.pop()
                        continue

                    name, switches = _field_name(expression)
                    if not re.fullmatch(r"[A-Z_][A-Z0-9_.]*", name):
                        self.diagnostics.append(
                            {"severity": "warning", "message": f"Unrecognized merge tag: {token}"}
                        )
                        continue
                    variable = self.variables.setdefault(
                        name, {"name": name, "formatting_switches": [], "scope": None}
                    )
                    for switch in switches:
                        if switch not in variable["formatting_switches"]:
                            variable["formatting_switches"].append(switch)
                    scope = loop_stack[-1]["dataset"] if loop_stack else None
                    if scope:
                        field_names = loop_stack[-1]["fields"]
                        if name not in field_names:
                            field_names.append(name)
                        scope_key = ".".join(item["dataset"] for item in loop_stack)
                        if name not in self.schema_fields[scope_key]:
                            self.schema_fields[scope_key].append(name)
                        variable["scope"] = scope_key
                    else:
                        variable["scope"] = None
                        if name not in self.schema_fields[""]:
                            self.schema_fields[""].append(name)
                else:
                    expression = token[1:-1].strip()[2:].strip()
                    parsed = _parse_if(expression)
                    condition = {
                        "source": expression,
                        "condition": parsed["condition"] if parsed else None,
                        "then": parsed["then"] if parsed else None,
                        "else": parsed["else"] if parsed else None,
                    }
                    if parsed:
                        for name in parsed["variables"]:
                            self.variables.setdefault(
                                name, {"name": name, "formatting_switches": [], "scope": None}
                            )
                            if name not in self.schema_fields[""]:
                                self.schema_fields[""].append(name)
                    self.conditions.append(condition)
                    if not parsed:
                        branches = _if_branches(expression)
                        formula = branches[0] if branches else expression
                        if branches:
                            condition["then"], condition["else"] = branches[1:]
                        translated, message = _translate_complex_if(formula)
                        if translated:
                            condition["condition"] = translated
                            condition["translated_by"] = "openai"
                        elif message:
                            self.diagnostics.append({"severity": "warning", "message": message})
                        else:
                            self.diagnostics.append(
                                {
                                    "severity": "warning",
                                    "message": f"Could not deterministically parse IF field: {expression}",
                                }
                            )

        for open_loop in loop_stack:
            self.diagnostics.append(
                {"severity": "warning", "message": f"TableStart:{open_loop['dataset']} has no matching TableEnd."}
            )

    def _diagnose_merge_delimiters(self, paragraphs):
        open_tag = None
        for paragraph_index, paragraph in enumerate(paragraphs):
            text = _paragraph_text(paragraph)
            cell_id = _paragraph_cell_id(paragraph)
            for match in re.finditer(r"\{\{|\}\}", text):
                delimiter = match.group()
                if delimiter == "{{":
                    if open_tag is not None:
                        self.diagnostics.append(
                            {
                                "severity": "warning",
                                "message": "Unclosed '{{' merge tag before the next opening delimiter.",
                            }
                        )
                    open_tag = (paragraph_index, cell_id)
                elif open_tag is None:
                    self.diagnostics.append(
                        {"severity": "warning", "message": "Unmatched '}}' merge-tag delimiter."}
                    )
                else:
                    start_paragraph, start_cell = open_tag
                    if start_cell is not None and cell_id is not None and start_cell != cell_id:
                        self.diagnostics.append(
                            {
                                "severity": "warning",
                                "message": "A merge tag opens in one table cell and closes in another; tags cannot span cells.",
                            }
                        )
                    elif start_paragraph != paragraph_index:
                        self.diagnostics.append(
                            {
                                "severity": "warning",
                                "message": "A merge tag spans multiple paragraphs and cannot be normalized.",
                            }
                        )
                    open_tag = None
        if open_tag is not None:
            self.diagnostics.append(
                {"severity": "warning", "message": "Unclosed '{{' merge-tag delimiter."}
            )

    def _schema_and_data(self):
        payload = deepcopy(SAMPLE_DATA)

        def schema_for_fields(fields, example):
            properties = {}
            for field in fields:
                if field in example:
                    value = example[field]
                    kind = "boolean" if isinstance(value, bool) else (
                        "integer" if isinstance(value, int) else
                        "number" if isinstance(value, float) else
                        "string"
                    )
                    properties[field] = {"type": kind, "example": value}
                elif any(switch.casefold() == "currency" for switch in self.variables[field]["formatting_switches"]):
                    properties[field] = {"type": "number", "format": "currency", "example": 1250.0}
                else:
                    properties[field] = {"type": "string", "example": f"Sample {field.replace('_', ' ').title()}"}
            return properties

        def apply_loop_schema(nodes, example_parent, schema_parent):
            for node in nodes:
                dataset = node["dataset"]
                existing = example_parent.get(dataset)
                sample_item = existing[0] if isinstance(existing, list) and existing else {}
                loop_schema = {
                    "type": "array",
                    "items": {"type": "object", "properties": schema_for_fields(node["fields"], sample_item)},
                }
                schema_parent[dataset] = loop_schema
                if not isinstance(existing, list) or not existing:
                    existing = [{}]
                    example_parent[dataset] = existing
                apply_loop_schema(node["children"], existing[0], loop_schema["items"]["properties"])

        root_properties = schema_for_fields(self.schema_fields[""], payload)
        apply_loop_schema(self.loop_nodes, payload, root_properties)
        return {"type": "object", "properties": root_properties}, payload

    @staticmethod
    def _html_escape(text):
        return text.translate(HTML_ESCAPE_TRANSLATION).replace("\n", "<br>")

    def _jinja_expression(self, expression, loop_stack):
        name, switches = _field_name(expression)
        if not re.fullmatch(r"[A-Z_][A-Z0-9_.]*", name):
            self.diagnostics.append({"severity": "warning", "message": f"Unrecognized merge tag in output: {expression}"})
            return "{{ " + name + " }}"
        if "." in name:
            rendered = name
        elif loop_stack:
            rendered = f"{loop_stack[-1]['var']}.{name}"
        else:
            rendered = name

        for switch in switches:
            normalized = switch.strip('"').casefold()
            if normalized == "currency":
                rendered = f"format_currency({rendered})"
            elif "date" in normalized or normalized in ("mmmm d, yyyy", "mm/dd/yyyy"):
                rendered = f"format_date({rendered}, {json.dumps(switch.strip(chr(34)))})"
            else:
                self.diagnostics.append(
                    {"severity": "warning", "message": f"Unsupported formatting switch '{switch}' on {name}."}
                )
        return "{{ " + rendered + " }}"

    def _convert_text(self, text, loop_stack):
        result = []
        for kind, token in _tokenize(text):
            if kind == "text":
                result.append(self._html_escape(token))
                continue
            if kind == "tag":
                expression = token[2:-2].strip()
                loop = LOOP_RE.match(expression)
                if loop:
                    action, dataset = loop.groups()
                    if action.lower() == "start":
                        var = f"row{len(loop_stack) + 1}"
                        loop_stack.append({"dataset": dataset, "var": var})
                        iterable = dataset if len(loop_stack) == 1 else f"{loop_stack[-2]['var']}.{dataset}"
                        result.append(f"{{% for {var} in {iterable} %}}")
                    elif loop_stack and loop_stack[-1]["dataset"].casefold() == dataset.casefold():
                        loop_stack.pop()
                        result.append("{% endfor %}")
                    else:
                        result.append(f"<!-- unmatched TableEnd:{dataset} -->")
                    continue
                result.append(self._jinja_expression(expression, loop_stack))
                continue

            expression = token[1:-1].strip()[2:].strip()
            parsed = _parse_if(expression)
            if parsed:
                condition = parsed["condition"]
                result.append(
                    "{% if " + self._resolve_condition(condition, loop_stack) + " %}"
                    + self._html_escape(parsed["then"])
                    + "{% else %}"
                    + self._html_escape(parsed["else"])
                    + "{% endif %}"
                )
            else:
                matching_condition = next(
                    (item for item in self.conditions if item["source"] == expression and item["condition"]),
                    None,
                )
                if matching_condition:
                    result.append(
                        "{% if " + self._resolve_condition(matching_condition["condition"], loop_stack) + " %}"
                        + self._html_escape(matching_condition.get("then") or "")
                        + "{% else %}"
                        + self._html_escape(matching_condition.get("else") or "")
                        + "{% endif %}"
                    )
                else:
                    result.append(self._html_escape(token))
        return "".join(result)

    @staticmethod
    def _resolve_condition(condition, loop_stack):
        if not loop_stack:
            return condition
        current = loop_stack[-1]["var"]
        parts = re.split(r'("(?:\\.|[^"\\])*")', condition)
        for index in range(0, len(parts), 2):
            for name in re.findall(r"\b[A-Z_][A-Z0-9_]*\b", parts[index]):
                if name not in ("TRUE", "FALSE") and name != current:
                    parts[index] = re.sub(
                        rf"\b{re.escape(name)}\b", f"{current}.{name}", parts[index]
                    )
        return "".join(parts)

    def _paragraph_class(self, paragraph):
        style = (paragraph.style.name if paragraph.style else "Normal") or "Normal"
        return re.sub(r"[^A-Za-z0-9_-]+", "-", style.strip()).lower() or "normal"

    def _render_paragraph(self, paragraph, loop_stack):
        text = _paragraph_text(paragraph)
        content = self._convert_text(text, loop_stack)
        if not content.strip():
            return "<p></p>"
        style = self._paragraph_class(paragraph)
        declarations = []
        alignments = {0: "left", 1: "center", 2: "right", 3: "justify"}
        if paragraph.alignment is not None:
            alignment = alignments.get(int(paragraph.alignment))
            if alignment:
                declarations.append(f"text-align: {alignment}")

        visible_runs = [run for run in paragraph.runs if run.text.strip()]
        if visible_runs:
            for attribute, css_property in (("bold", "font-weight"), ("italic", "font-style")):
                values = [getattr(run, attribute) for run in visible_runs]
                if all(value is True for value in values):
                    declarations.append(f"{css_property}: {'bold' if attribute == 'bold' else 'italic'}")
            colors = [
                str(run.font.color.rgb)
                if run.font.color and run.font.color.rgb
                else None
                for run in visible_runs
            ]
            if colors[0] and all(color == colors[0] for color in colors):
                declarations.append(f"color: #{colors[0]}")
            sizes = [run.font.size.pt if run.font.size else None for run in visible_runs]
            if sizes[0] and all(size == sizes[0] for size in sizes):
                declarations.append(f"font-size: {sizes[0]:g}pt")
        style_attribute = f' style="{"; ".join(declarations)}"' if declarations else ""
        return f'<p class="{style}"{style_attribute}>{content}</p>'

    def _if_condition(self, expression, loop_stack):
        parsed = _parse_if(expression)
        if parsed:
            return self._resolve_condition(parsed["condition"], loop_stack)
        matching_condition = next(
            (item for item in self.conditions if item["source"] == expression and item["condition"]),
            None,
        )
        if matching_condition:
            return self._resolve_condition(matching_condition["condition"], loop_stack)
        return None

    def _row_gate(self, row, loop_stack):
        for cell in row.cells:
            for block in _iter_blocks(cell):
                if not isinstance(block, Paragraph):
                    continue
                for kind, token in _tokenize(_paragraph_text(block)):
                    if kind != "if":
                        continue
                    expression = token[1:-1].strip()[2:].strip()
                    branches = _if_branches(expression)
                    if not branches:
                        continue
                    condition = self._if_condition(expression, loop_stack)
                    if condition is None:
                        continue
                    then_text, else_text = branches[1:]
                    if not then_text.strip() and else_text.strip():
                        return f"not ({condition})"
                    if then_text.strip() and not else_text.strip():
                        return condition
        return None

    def _text_visibility(self, text, loop_stack):
        conditions = []
        for kind, token in _tokenize(text):
            if kind == "text":
                if token.strip():
                    return "true"
                continue
            if kind == "if":
                expression = token[1:-1].strip()[2:].strip()
                branches = _if_branches(expression)
                condition = self._if_condition(expression, loop_stack)
                if not branches or condition is None:
                    return "true"
                then_visible = self._text_visibility(branches[1], loop_stack)
                else_visible = self._text_visibility(branches[2], loop_stack)
                conditions.append(
                    f"(({condition}) and ({then_visible}) or not ({condition}) and ({else_visible}))"
                )
                continue

            expression = token[2:-2].strip()
            loop = LOOP_RE.match(expression)
            if loop:
                return "true"
            name, _ = _field_name(expression)
            if not re.fullmatch(r"[A-Z_][A-Z0-9_.]*", name):
                return "true"
            if "." not in name and loop_stack:
                name = f"{loop_stack[-1]['var']}.{name}"
            conditions.append(f"({name}|string|trim) != \"\"")
        return " or ".join(conditions) if conditions else "false"

    def _row_visibility(self, row, loop_stack):
        conditions = []
        for cell in row.cells:
            cell_conditions = []
            for block in _iter_blocks(cell):
                if isinstance(block, Paragraph):
                    cell_conditions.append(
                        self._text_visibility(_paragraph_text(block), loop_stack)
                    )
                else:
                    cell_conditions.append("true")
            conditions.extend(
                condition for condition in cell_conditions if condition != "false"
            )
        return " or ".join(conditions) if conditions else "false"

    def _render_table(self, table, loop_stack):
        rows = []
        for row in table.rows:
            row_conditions = []
            row_gate = self._row_gate(row, loop_stack)
            if row_gate:
                row_conditions.append(row_gate)
            visibility = self._row_visibility(row, loop_stack)
            if visibility != "true":
                row_conditions.append(f"({visibility})")
            cells = []
            for cell in row.cells:
                cell_content = "".join(
                    self._render_paragraph(block, loop_stack)
                    if isinstance(block, Paragraph)
                    else self._render_table(block, loop_stack)
                    for block in _iter_blocks(cell)
                )
                cells.append("<td>" + cell_content + "</td>")
            rendered_row = "<tr>" + "".join(cells) + "</tr>"
            if row_conditions:
                rendered_row = (
                    "{% if " + " and ".join(row_conditions) + " %}"
                    + rendered_row
                    + "{% endif %}"
                )
            rows.append(rendered_row)
        return '<table class="docx-table"><tbody>' + "".join(rows) + "</tbody></table>"

    def _render_blocks(self, blocks, loop_stack):
        result = []
        for block in blocks:
            if isinstance(block, Paragraph):
                result.append(self._render_paragraph(block, loop_stack))
            elif isinstance(block, Table):
                result.append(self._render_table(block, loop_stack))
        return "".join(result)

    def parse(self):
        paragraphs = list(self._all_paragraphs())
        self._analyze_paragraphs(paragraphs)
        schema, sample_data = self._schema_and_data()

        loop_stack = []
        body = self._render_blocks(_iter_blocks(self.document), loop_stack)
        headers = []
        footers = []
        for part, kind in _document_parts(self.document):
            rendered = self._render_blocks(_iter_blocks(part), [])
            if rendered.strip():
                (headers if kind == "header" else footers).append(rendered)

        styles = self._css()
        template = (
            "<!doctype html><html><head><meta charset=\"utf-8\"><style>"
            + styles
            + "</style></head><body>"
            + "".join(headers)
            + '<main class="document">'
            + body
            + "</main>"
            + "".join(footers)
            + "</body></html>"
        )
        return {
            "ast": {
                "variables": list(self.variables.values()),
                "loops": self.loop_nodes,
                "conditions": self.conditions,
            },
            "diagnostics": self.diagnostics,
            "schema": schema,
            "sample_data": sample_data,
            "template_html": template,
        }

    def _css(self):
        rules = [
            "body { font-family: Arial, sans-serif; color: #1f2937; font-size: 10pt; line-height: 1.45; margin: 28px; }",
            ".document { max-width: 900px; margin: 0 auto; }",
            "h1, h2, h3 { color: #1f4e79; }",
            "h1 { font-size: 16pt; margin-top: 20px; }",
            ".title { text-align: center; color: #1f4e79; font-size: 22pt; font-weight: bold; }",
            "table { width: 100%; margin: 12px 0; }",
            "td, th { border: 1px solid #cbd5e1; padding: 7px; vertical-align: top; }",
            "p { margin: 6px 0; }",
            ".header, .footer { color: #64748b; font-size: 8pt; text-align: right; }",
        ]
        for style in self.document.styles:
            if not hasattr(style, "font") or not style.name:
                continue
            class_name = re.sub(r"[^A-Za-z0-9_-]+", "-", style.name.strip()).lower()
            declarations = []
            if style.font.bold:
                declarations.append("font-weight: bold")
            if style.font.italic:
                declarations.append("font-style: italic")
            if style.font.size:
                declarations.append(f"font-size: {style.font.size.pt:g}pt")
            if style.font.color and style.font.color.rgb:
                declarations.append(f"color: #{style.font.color.rgb}")
            if declarations:
                rules.append(f".{class_name} {{ {'; '.join(declarations)}; }}")
        return "\n".join(rules)


def parse_docx(docx_bytes):
    return CongaParser(docx_bytes).parse()
