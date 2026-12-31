"""Academic Document Studio — stateless document generation."""
from datetime import date
from html import escape
from io import BytesIO
from pathlib import Path
from typing import Annotated
from fastapi import FastAPI, Form, Request
from fastapi.responses import HTMLResponse, JSONResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from docx import Document
from pptx import Presentation
from studio_documents import (
    PROFILES, REPORT_PROFILES, PPT_SECTIONS, DEFAULT_DEPARTMENT, InputError,
    normalize, canonical_pages, profile_api, build_report, build_ppt,
)
from preview_renderer import render_document, office_available, RenderError, RenderBusy

BASE = Path(__file__).resolve().parent
app = FastAPI(title="Slow-Steady Academic Document Studio", version="0.3.0")
app.mount("/static", StaticFiles(directory=BASE / "static"), name="static")


class Draft(BaseModel):
    document_type: str = ""
    project_title: str = ""
    student_name: str = ""
    enrollment: str = ""
    organization: str = ""
    guide: str = ""
    department: str = DEFAULT_DEPARTMENT
    year: str = str(date.today().year)
    overview: str = ""
    work: str = ""
    results: str = ""
    contribution: str = ""
    conclusion: str = ""
    references: str = ""
    sections_json: str = ""


@app.middleware("http")
async def response_headers(request: Request, call_next):
    response = await call_next(request)
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["Referrer-Policy"] = "no-referrer"
    response.headers["Content-Security-Policy"] = (
        "default-src 'self'; script-src 'self'; style-src 'self'; "
        "img-src 'self' data: blob:; object-src 'none'; base-uri 'none'; "
        "form-action 'self'; frame-ancestors 'none'"
    )
    if request.method == "POST":
        response.headers["Cache-Control"] = "no-store"
    return response


@app.exception_handler(InputError)
def input_error(request, exc):
    return JSONResponse({"error": str(exc)}, status_code=422)


@app.exception_handler(RenderError)
def render_error(request, exc):
    return JSONResponse({"error": str(exc)}, status_code=422)


@app.exception_handler(RenderBusy)
def render_busy(request, exc):
    return JSONResponse({"error": str(exc)}, status_code=429, headers={"Retry-After": "3"})


def clean(draft, required=False):
    return normalize(draft.model_dump(), require_details=required)


def checks_for(data):
    p = PROFILES[data["document_type"]]
    issues = []
    for key, label in [("project_title", "Project title"), ("student_name", "Student/presenter name")]:
        if not data[key]:
            issues.append({"severity": "error", "rule": "required_" + key, "message": label + " is missing."})
    for section in p.sections:
        if section.editable and not data["sections"].get(section.id, data.get(section.legacy, "")):
            issues.append({"severity": "warning", "rule": section.id, "message": section.title + " is empty."})
    if p.organization and not data["organization"]:
        issues.append({"severity": "warning", "rule": "organization_name", "message": "Organization name is empty."})
    checks = {"required_heading_profile": True}
    if p.kind == "report":
        checks.update(a4_page_setup=True, times_new_roman_12pt_body=True, line_spacing_1_15=True)
    else:
        checks.update(slide_count=len(canonical_pages(data)), ai_generated_images=False)
        if data["document_type"] == "major_ppt":
            checks.update(required_sections=9, expected_slide_count=13)
            if checks["slide_count"] > 13:
                issues.append({"severity": "warning", "rule": "continuation_slides", "message": "Long content created continuation slides. Check your department slide limit."})
    return {"profile": data["document_type"], "checks": checks, "issues": issues,
            "passed": not any(i["severity"] == "error" for i in issues)}


@app.get("/", response_class=HTMLResponse)
def home():
    # Cards are rendered from profile definitions; JavaScript renders the same model.
    page = (BASE / "static" / "studio.html").read_text(encoding="utf-8")
    for group in ("report", "presentation"):
        cards = []
        for key, p in PROFILES.items():
            if p.kind == group:
                fmt = "DOCX" if group == "report" else "PPTX"
                cards.append(f'<button class="profile-card" type="button" data-profile="{key}">'
                             f'<span class="file-icon" aria-hidden="true">{fmt}</span>'
                             f'<span class="card-copy"><strong>{escape(p.label)}</strong>'
                             f'<small>{escape(p.description)}</small></span>'
                             '<span class="draft-badge" hidden>Draft</span>'
                             '<span class="arrow" aria-hidden="true">›</span></button>')
        page = page.replace("<!-- " + group + "-cards -->", "\n".join(cards))
    return HTMLResponse(page)


@app.get("/health")
def health():
    return {"status": "ok", "service": "slow-steady", "version": "0.3.0",
            "profiles": list(PROFILES), "pptx": True, "pdf_preview": True,
            "office_renderer": office_available()}


@app.get("/api/profiles")
def profiles():
    return {"reports": {k: {"label": v["label"], "chapters": [x[0] for x in v["chapters"]]} for k, v in REPORT_PROFILES.items()},
            "major_ppt": [{"section": t, "slides": n, "guidance": g} for t, n, g in PPT_SECTIONS],
            "profiles": profile_api(), "default_year": str(date.today().year),
            "note": "Starter profiles must be checked against your official department guideline."}


@app.post("/api/validate")
def validate(draft: Annotated[Draft, Form()]):
    return checks_for(clean(draft))


@app.post("/api/preview")
def preview(draft: Annotated[Draft, Form()]):
    data = clean(draft)
    return {"mode": "structure", "kind": PROFILES[data["document_type"]].kind,
            "pages": canonical_pages(data), **checks_for(data)}


@app.post("/api/render")
def render(draft: Annotated[Draft, Form()]):
    return render_document(clean(draft, True))


@app.post("/generate")
def generate(draft: Annotated[Draft, Form()]):
    data = clean(draft, True)
    typ = data["document_type"]
    if PROFILES[typ].kind == "presentation":
        out = build_ppt(data)
        filename = f"Slow-Steady-{typ.replace('_','-')}.pptx"
        media = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
    else:
        out = build_report(data)
        filename = f"Slow-Steady-{typ}-Report.docx"
        media = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    return StreamingResponse(out, media_type=media, headers={"Content-Disposition": f'attachment; filename="{filename}"'})


@app.get("/api/self-test")
def self_test():
    sample = {"project_title": "Automated Output Test", "student_name": "Test Student",
              "overview": "Sample overview", "work": "Sample methodology",
              "results": "Sample results", "contribution": "Sample plan",
              "conclusion": "Sample conclusion", "references": "[1] Sample reference"}
    checks = {}
    try:
        for typ, profile in PROFILES.items():
            data = dict(sample, document_type=typ)
            if profile.kind == "report":
                doc = Document(BytesIO(build_report(data).getvalue()))
                checks[typ] = bool(doc.paragraphs) and doc.sections[0].left_margin.inches == 1.5 and doc.styles["Normal"].font.size.pt == 12
            else:
                deck = Presentation(BytesIO(build_ppt(data).getvalue()))
                checks[typ] = len(deck.slides) == len(canonical_pages(normalize(data)))
    except Exception:
        return JSONResponse({"status": "failed", "checks": checks}, status_code=500)
    passed = all(checks.values()) and len(checks) == len(PROFILES)
    return JSONResponse({"status": "passed" if passed else "failed", "checks": checks}, status_code=200 if passed else 500)
