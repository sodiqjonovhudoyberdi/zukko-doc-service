import io
from fastapi import FastAPI, HTTPException
from fastapi.responses import StreamingResponse
from pydantic import BaseModel
from docx import Document
from pptx import Presentation
from pptx.util import Inches, Pt

app = FastAPI(title="Zukko Doc Service")


class DocxRequest(BaseModel):
    title: str
    sections: list[str]


class PptxSlide(BaseModel):
    title: str
    bullets: list[str]


class PptxRequest(BaseModel):
    title: str
    slides: list[PptxSlide]


@app.get("/health")
def health():
    return {"status": "ok"}


@app.post("/generate-docx")
def generate_docx(req: DocxRequest):
    if not req.title.strip():
        raise HTTPException(status_code=400, detail="title is required")

    doc = Document()
    doc.add_heading(req.title, level=1)
    for text in req.sections:
        doc.add_paragraph(text)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": 'attachment; filename="document.docx"'},
    )


@app.post("/generate-pptx")
def generate_pptx(req: PptxRequest):
    if not req.title.strip():
        raise HTTPException(status_code=400, detail="title is required")

    prs = Presentation()
    title_slide = prs.slides.add_slide(prs.slide_layouts[0])
    title_slide.shapes.title.text = req.title

    for slide_data in req.slides:
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = slide_data.title
        body = slide.placeholders[1].text_frame
        body.clear()
        for idx, bullet in enumerate(slide_data.bullets):
            p = body.paragraphs[0] if idx == 0 else body.add_paragraph()
            p.text = bullet
            p.level = 0
            for run in p.runs:
                run.font.size = Pt(18)

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        headers={"Content-Disposition": 'attachment; filename="presentation.pptx"'},
    )
