import unittest
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from backend.main import jinja
from backend.parser import parse_docx


def _docx_bytes(document):
    stream = BytesIO()
    document.save(stream)
    return stream.getvalue()


def _add_field(paragraph, instruction):
    begin_run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    begin_run._r.append(begin)

    instruction_run = paragraph.add_run()
    instruction_node = OxmlElement("w:instrText")
    instruction_node.text = instruction
    instruction_run._r.append(instruction_node)

    end_run = paragraph.add_run()
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    end_run._r.append(end)


def _add_split_field(paragraph, instruction_parts):
    begin_run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    begin_run._r.append(begin)
    for part in instruction_parts:
        instruction_run = paragraph.add_run()
        instruction_node = OxmlElement("w:instrText")
        instruction_node.text = part
        instruction_run._r.append(instruction_node)
    end_run = paragraph.add_run()
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    end_run._r.append(end)


class ParserEdgeCaseTests(unittest.TestCase):
    def test_split_field_instructions_and_loop_tokens_reach_ast(self):
        document = Document()
        start = document.add_paragraph()
        start.add_run("{{TableSta")
        start.add_run("rt:Items}}")
        _add_split_field(document.add_paragraph(), [" MERGE", "FIELD NATIVE"])
        document.add_paragraph("{{ITEM}}")
        end = document.add_paragraph()
        end.add_run("{{TableEnd:")
        end.add_run("Items}}")
        _add_split_field(
            document.add_paragraph(),
            [' IF FEATURE', ' = true "Enabled" "" '],
        )

        result = parse_docx(_docx_bytes(document))
        self.assertEqual(result["ast"]["loops"][0]["dataset"], "Items")
        names = {item["name"] for item in result["ast"]["variables"]}
        self.assertTrue({"NATIVE", "ITEM", "FEATURE"}.issubset(names))
        self.assertEqual(len(result["ast"]["conditions"]), 1)

    def test_run_split_tags_and_revisions_are_normalized(self):
        document = Document()
        paragraph = document.add_paragraph()
        paragraph.add_run("{{TA")
        paragraph.add_run("G}}")

        inserted = OxmlElement("w:ins")
        inserted_run = OxmlElement("w:r")
        inserted_text = OxmlElement("w:t")
        inserted_text.text = "{{INSERTED}}"
        inserted_run.append(inserted_text)
        inserted.append(inserted_run)
        paragraph._p.append(inserted)

        deleted = OxmlElement("w:del")
        deleted_run = OxmlElement("w:r")
        deleted_text = OxmlElement("w:delText")
        deleted_text.text = "{{DELETED}}"
        deleted_run.append(deleted_text)
        deleted.append(deleted_run)
        paragraph._p.append(deleted)

        result = parse_docx(_docx_bytes(document))
        names = {item["name"] for item in result["ast"]["variables"]}
        self.assertIn("TAG", names)
        self.assertIn("INSERTED", names)
        self.assertNotIn("DELETED", names)
        self.assertTrue(
            any("Deleted tracked-change text was ignored" in item["message"]
                for item in result["diagnostics"])
        )

    def test_cross_cell_split_tag_is_reported(self):
        document = Document()
        table = document.add_table(rows=1, cols=2)
        table.cell(0, 0).text = "{{CROSS"
        table.cell(0, 1).text = "}}"

        result = parse_docx(_docx_bytes(document))
        self.assertTrue(
            any("opens in one table cell and closes in another" in item["message"]
                for item in result["diagnostics"])
        )

    def test_unclosed_and_mismatched_tokens_are_reported(self):
        document = Document()
        document.add_paragraph("{{UNCLOSED")
        document.add_paragraph("{{TableStart:Items}}")
        document.add_paragraph("{{TableEnd:Other}}")

        result = parse_docx(_docx_bytes(document))
        messages = [item["message"] for item in result["diagnostics"]]
        self.assertTrue(any("Unclosed '{{'" in message for message in messages))
        self.assertTrue(any("does not match open TableStart:Items" in message for message in messages))
        self.assertTrue(any("TableStart:Items has no matching TableEnd" in message for message in messages))

    def test_false_row_if_does_not_emit_an_empty_row(self):
        document = Document()
        row = document.add_table(rows=1, cols=2).rows[0]
        _add_field(
            row.cells[0].paragraphs[0],
            ' IF SHOW_ROW = true "Visible" "" ',
        )
        row.cells[1].text = "{{VALUE}}"

        result = parse_docx(_docx_bytes(document))
        rendered = jinja.from_string(result["template_html"]).render(
            SHOW_ROW=False, VALUE=""
        )
        main = rendered.split('<main class="document">', 1)[1].split("</main>", 1)[0]
        self.assertNotIn("<tr>", main)

    def test_empty_dynamic_row_is_not_emitted(self):
        document = Document()
        row = document.add_table(rows=1, cols=2).rows[0]
        row.cells[0].text = "{{LEFT}}"
        row.cells[1].text = "{{RIGHT}}"

        result = parse_docx(_docx_bytes(document))
        rendered = jinja.from_string(result["template_html"]).render(
            LEFT="", RIGHT="  "
        )
        main = rendered.split('<main class="document">', 1)[1].split("</main>", 1)[0]
        self.assertNotIn("<tr>", main)

    def test_sample_templates_remain_parseable(self):
        samples = Path(__file__).resolve().parents[1] / "samples"
        for filename in ("Enterprise_Sales_Quote.docx", "MSA_Contract.docx"):
            with self.subTest(filename=filename):
                result = parse_docx((samples / filename).read_bytes())
                self.assertFalse(result["diagnostics"])
                self.assertTrue(result["ast"]["variables"])
                jinja.from_string(result["template_html"]).render(**result["sample_data"])


if __name__ == "__main__":
    unittest.main()
