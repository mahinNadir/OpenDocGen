import base64
import logging
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from io import BytesIO
from pathlib import Path
from typing import Literal

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import Response
from fastapi.staticfiles import StaticFiles
from jinja2 import StrictUndefined, select_autoescape
from jinja2.sandbox import SandboxedEnvironment
from pydantic import BaseModel, Field
from xhtml2pdf import pisa

if __package__:
    from .generate_samples import create_msa, create_quote
    from .parser import parse_docx
else:
    from generate_samples import create_msa, create_quote
    from parser import parse_docx


logging.basicConfig(level=logging.INFO)
logger = logging.getLogger("opendocgen")

app = FastAPI(
    title="OpenDocGen",
    description="Transpile legacy Conga Composer Word templates into portable HTML and PDFs.",
    version="0.1.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "http://localhost:5173",
        "http://127.0.0.1:5173",
        "http://localhost:3000",
        "http://127.0.0.1:3000",
    ],
    allow_credentials=False,
    allow_methods=["GET", "POST"],
    allow_headers=["*"],
)

jinja = SandboxedEnvironment(
    autoescape=select_autoescape(default_for_string=True),
    undefined=StrictUndefined,
)


def format_currency(value):
    try:
        amount = Decimal(str(value))
    except (InvalidOperation, ValueError, TypeError) as error:
        raise ValueError(f"Cannot format {value!r} as currency.") from error
    return f"${amount:,.2f}"


def format_date(value, pattern="MMMM d, yyyy"):
    try:
        parsed = value if isinstance(value, (date, datetime)) else date.fromisoformat(str(value)[:10])
    except (ValueError, TypeError) as error:
        raise ValueError(f"Cannot format {value!r} as a date.") from error

    pattern = pattern.strip('"')
    if pattern == "MMMM d, yyyy":
        return f"{parsed.strftime('%B')} {parsed.day}, {parsed.year}"
    if pattern == "MMMM d yyyy":
        return f"{parsed.strftime('%B')} {parsed.day} {parsed.year}"
    if pattern == "M/d/yyyy":
        return f"{parsed.month}/{parsed.day}/{parsed.year}"
    if pattern == "MM/dd/yyyy":
        return parsed.strftime("%m/%d/%Y")
    if pattern == "yyyy-MM-dd":
        return parsed.strftime("%Y-%m-%d")
    return parsed.isoformat()


jinja.globals.update(format_currency=format_currency, format_date=format_date)


def _safe_url_fetcher(url):
    if url.startswith("data:"):
        return url
    raise ValueError("PDF rendering permits embedded data URLs only.")


def _render_pdf(template_html, data):
    try:
        rendered_html = jinja.from_string(template_html).render(**data)
        output = BytesIO()
        result = pisa.CreatePDF(
            rendered_html,
            dest=output,
            link_callback=_safe_url_fetcher,
        )
        if result.err:
            raise ValueError("The PDF engine could not convert the rendered HTML.")
        return output.getvalue()
    except Exception as error:
        logger.exception("Document rendering failed")
        raise HTTPException(status_code=422, detail=f"Document rendering failed: {error}") from error


class RenderRequest(BaseModel):
    template_html: str = Field(min_length=1, max_length=2_000_000)
    data: dict = Field(default_factory=dict)
    filename: str = Field(default="opendocgen-preview.pdf", max_length=200)


class Recipient(BaseModel):
    name: str = Field(min_length=1, max_length=200)
    email: str = Field(min_length=3, max_length=320)


class ESignRequest(RenderRequest):
    provider: Literal["docusign", "onespan"] = "docusign"
    document_name: str = Field(default="Generated Document", max_length=200)
    email_subject: str = Field(default="Please review and sign", max_length=300)
    recipients: list[Recipient] = Field(
        default_factory=lambda: [
            Recipient(name="Jordan Lee", email="jordan.lee@example.com")
        ],
        min_length=1,
        max_length=20,
    )


def _sample_docx_bytes(sample):
    stream = BytesIO()
    generator = create_quote if sample == "quote" else create_msa
    generator(stream)
    return stream.getvalue()


@app.get("/api/health")
def health():
    return {"status": "ok", "service": "OpenDocGen"}


@app.get("/api/sample/{sample_name}")
def load_sample(sample_name: Literal["quote", "msa"]):
    filename = "Enterprise_Sales_Quote.docx" if sample_name == "quote" else "MSA_Contract.docx"
    try:
        result = parse_docx(_sample_docx_bytes(sample_name))
    except (ValueError, OSError) as error:
        logger.exception("Could not load generated sample %s", sample_name)
        raise HTTPException(status_code=500, detail=f"Could not load sample: {error}") from error
    result["filename"] = filename
    return result


@app.post("/api/transpile")
async def transpile(file: UploadFile = File(...)):
    filename = file.filename or ""
    if not filename.lower().endswith(".docx"):
        raise HTTPException(status_code=415, detail="Upload a Microsoft Word .docx file.")
    try:
        content = await file.read()
        if not content:
            raise HTTPException(status_code=400, detail="The uploaded file is empty.")
        if len(content) > 25 * 1024 * 1024:
            raise HTTPException(status_code=413, detail="The .docx file must be 25 MB or smaller.")
        result = parse_docx(content)
        result["filename"] = filename
        return result
    except ValueError as error:
        raise HTTPException(status_code=400, detail=str(error)) from error
    finally:
        await file.close()


@app.post("/api/render")
def render(request: RenderRequest):
    pdf = _render_pdf(request.template_html, request.data)
    filename = request.filename.replace('"', "").replace("\r", "").replace("\n", "")
    return Response(
        content=pdf,
        media_type="application/pdf",
        headers={"Content-Disposition": f'inline; filename="{filename}"'},
    )


@app.post("/api/esign-payload")
def esign_payload(request: ESignRequest):
    pdf = _render_pdf(request.template_html, request.data)
    encoded_pdf = base64.b64encode(pdf).decode("ascii")
    if request.provider == "docusign":
        payload = {
            "emailSubject": request.email_subject,
            "documents": [
                {
                    "documentBase64": encoded_pdf,
                    "name": request.document_name,
                    "fileExtension": "pdf",
                    "documentId": "1",
                }
            ],
            "recipients": {
                "signers": [
                    {
                        "email": recipient.email,
                        "name": recipient.name,
                        "recipientId": str(index),
                        "routingOrder": str(index),
                    }
                    for index, recipient in enumerate(request.recipients, start=1)
                ]
            },
            "status": "sent",
        }
        endpoint = "POST /v2.1/accounts/{accountId}/envelopes"
    else:
        payload = {
            "name": request.document_name,
            "description": request.email_subject,
            "documents": [
                {
                    "name": request.document_name,
                    "fileName": f"{request.document_name}.pdf",
                    "content": encoded_pdf,
                }
            ],
            "roles": [
                {
                    "id": f"Signer{index}",
                    "name": f"Signer {index}",
                    "signers": [{"email": recipient.email, "name": recipient.name}],
                }
                for index, recipient in enumerate(request.recipients, start=1)
            ],
            "status": "SENT",
        }
        endpoint = "POST /api/packages"
    return {
        "provider": request.provider,
        "endpoint": endpoint,
        "payload": payload,
        "note": "Replace example signer details, configure signature tabs or anchors as needed, and add provider authentication before sending.",
    }


frontend_dist = Path(__file__).resolve().parent.parent / "frontend" / "dist"
if frontend_dist.is_dir():
    app.mount("/", StaticFiles(directory=frontend_dist, html=True), name="frontend")
