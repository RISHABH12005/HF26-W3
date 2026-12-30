"""PDF rendering of generated Office files, with a clearly labelled native draft.

No student content is retained: each Office conversion uses an isolated
private temporary directory. Native PDF draft is available on hosts without
LibreOffice and uses the exact same canonical content as Office exports.
"""
from __future__ import annotations

import base64
from io import BytesIO
from pathlib import Path
import shutil
import subprocess
import tempfile
import threading
from xml.sax.saxutils import escape

import pypdfium2 as pdfium
from reportlab import rl_config
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import inch
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
from reportlab.platypus import BaseDocTemplate, Frame, NextPageTemplate, PageBreak, PageTemplate, Paragraph, Spacer

from studio_documents import (
    PROFILES, UNIVERSITY, InputError, build_report, build_ppt, canonical_pages,
    SLIDE_WIDTH, SLIDE_HEIGHT, SLIDE_BG, SLIDE_ACCENT, SLIDE_TITLE, SLIDE_BODY,
    SLIDE_MUTED, wrap_lines,
)

MAX_PAGES = 120
MAX_PDF_BYTES = 10 * 1024 * 1024
MAX_IMAGE_BYTES = 16 * 1024 * 1024
PREVIEW_LOCK = threading.BoundedSemaphore(1)


class RenderBusy(RuntimeError):
    pass


class RenderError(RuntimeError):
    pass


def office_available():
    return bool(shutil.which("soffice") or shutil.which("libreoffice"))


def office_pdf(data):
    command = shutil.which("soffice") or shutil.which("libreoffice")
    if not command:
        raise RenderError("Office renderer is not installed.")
    report = PROFILES[data["document_type"]].kind == "report"
    source = build_report(data) if report else build_ppt(data)
    with tempfile.TemporaryDirectory(prefix="slow-steady-preview-") as directory:
        root = Path(directory)
        filename = root / ("document.docx" if report else "document.pptx")
        filename.write_bytes(source.getvalue())
        try:
            subprocess.run(
                [command, "-env:UserInstallation=" + (root / "profile").as_uri(),
                 "--headless", "--nologo", "--nodefault", "--norestore",
                 "--convert-to", "pdf", "--outdir", str(root), str(filename)],
                cwd=root, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                check=True, timeout=45,
            )
        except (OSError, subprocess.SubprocessError) as exc:
            raise RenderError("Office conversion did not complete.") from exc
        target = root / "document.pdf"
        if not target.is_file():
            raise RenderError("Office conversion produced no PDF.")
        if target.stat().st_size > MAX_PDF_BYTES:
            raise RenderError("PDF is too large to preview. Download the editable file instead.")
        result = target.read_bytes()
        if not result.startswith(b"%PDF-"):
            raise RenderError("Office conversion produced an invalid PDF.")
        return result


FONT_PAIRS = (
    ("Times New Roman", "/usr/share/fonts/truetype/msttcorefonts/Times_New_Roman.ttf", "/usr/share/fonts/truetype/msttcorefonts/Times_New_Roman_Bold.ttf"),
    ("Liberation Serif", "/usr/share/fonts/truetype/liberation2/LiberationSerif-Regular.ttf", "/usr/share/fonts/truetype/liberation2/LiberationSerif-Bold.ttf"),
    ("Liberation Serif", "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf", "/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf"),
    ("DejaVu Serif", "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf"),
    ("DejaVu Sans", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
)
SANS_PAIRS = (
    ("Liberation Sans", "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf", "/usr/share/fonts/truetype/liberation2/LiberationSans-Bold.ttf"),
    ("Liberation Sans", "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"),
    ("DejaVu Sans", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
)


def font_pair(pages, report):
    """Select a matching, available face. Refuse unsupported glyphs, not tofu."""
    text = "\n".join(p["title"] + "\n" + p["body"] + "\n" + "\n".join(p["lines"]) for p in pages)
    chars = {ord(c) for c in text if not c.isspace()}
    candidates = FONT_PAIRS if report else SANS_PAIRS
    for index, (family, regular, bold) in enumerate(candidates):
        if not (Path(regular).is_file() and Path(bold).is_file()):
            continue
        base = ("DraftReport" if report else "DraftSlide") + str(index)
        names = (base, base + "Bold")
        try:
            fonts = [TTFont(names[0], regular), TTFont(names[1], bold)]
        except Exception:
            continue
        if all(chars <= set(font.face.charWidths) for font in fonts):
            for font in fonts:
                if font.fontName not in pdfmetrics.getRegisteredFontNames():
                    pdfmetrics.registerFont(font)
            return names[0], names[1], family
    # PDF standard-font fallback is useful on lean Render environments. Only
    # use it when all input is representable in the chosen character encoding.
    try:
        text.encode("cp1252")
    except UnicodeEncodeError as exc:
        raise RenderError("Available PDF fonts cannot reliably display all entered characters. Use the editable Office file or enable a suitable renderer.") from exc
    return ("Times-Roman", "Times-Bold", "PDF Times") if report else ("Helvetica", "Helvetica-Bold", "PDF Helvetica")


def roman(number):
    result = []
    for value, digit in [(1000,"m"),(900,"cm"),(500,"d"),(400,"cd"),(100,"c"),(90,"xc"),(50,"l"),(40,"xl"),(10,"x"),(9,"ix"),(5,"v"),(4,"iv"),(1,"i")]:
        count, number = divmod(number, value)
        result.append(digit * count)
    return "".join(result)


def report_pdf(pages, regular, bold):
    out = BytesIO()
    doc = BaseDocTemplate(out, pagesize=A4, leftMargin=1.5*inch, rightMargin=inch, topMargin=inch, bottomMargin=inch)
    width, height = A4
    frame = Frame(1.5*inch, inch, width-2.5*inch, height-2*inch, leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
    first = {"front": None, "chapter": None}
    def footer(kind):
        def draw(c, document):
            if first[kind] is None:
                first[kind] = document.page
            n = document.page - first[kind] + 1
            c.saveState()
            c.setFont(regular, 10)
            c.drawCentredString(width/2, .48*inch, roman(n) if kind == "front" else str(n))
            c.restoreState()
        return draw
    doc.addPageTemplates([
        PageTemplate(id="cover", frames=[frame]),
        PageTemplate(id="front", frames=[frame], onPage=footer("front")),
        PageTemplate(id="chapter", frames=[frame], onPage=footer("chapter")),
    ])
    body = ParagraphStyle("ReportBody", fontName=regular, fontSize=12, leading=13.8, spaceAfter=6, splitLongWords=True)
    title = ParagraphStyle("ReportHeading", parent=body, fontName=bold, fontSize=16, leading=18.4, spaceAfter=14, keepWithNext=True)
    centered = ParagraphStyle("CoverLine", parent=body, alignment=TA_CENTER, spaceAfter=10)
    cover_title = ParagraphStyle("CoverTitle", parent=centered, fontName=bold, fontSize=16, leading=18.4, spaceAfter=24)
    cover_bold = ParagraphStyle("CoverBold", parent=centered, fontName=bold, fontSize=14, leading=16.1)
    story = [Spacer(1, 60), Paragraph(escape(pages[0]["title"]), cover_title)]
    for i, line in enumerate(pages[0]["lines"]):
        if line in {"Submitted by", UNIVERSITY}:
            story.append(Spacer(1, 12))
        story.append(Paragraph(escape(line), cover_bold if i == 0 or line == UNIVERSITY else centered))
    previous = "cover"
    for page in pages[1:]:
        kind = "front" if page["kind"] in {"front", "toc"} else "chapter"
        if kind != previous:
            story.append(NextPageTemplate(kind))
        story.append(PageBreak())
        story.append(Paragraph(escape(page["title"]), title))
        for line in page["body"].splitlines():
            if line.strip():
                story.append(Paragraph(escape(line.strip()), body))
        if page["kind"] == "toc":
            story.append(Paragraph("[Update the final table of contents and page numbers after completing and reviewing the report.]", body))
        previous = kind
        if len(story) > 25000:
            raise RenderError("Too much text to render in one preview.")
    doc.build(story)
    return out.getvalue()


def slide_pdf(pages, regular, bold):
    out = BytesIO()
    width, height = SLIDE_WIDTH * inch, SLIDE_HEIGHT * inch
    c = canvas.Canvas(out, pagesize=(width, height))
    def rgb(rgb):
        return colors.Color(*(v/255 for v in rgb))
    for i, page in enumerate(pages, 1):
        c.setFillColor(rgb(SLIDE_BG))
        c.rect(0,0,width,height,fill=1,stroke=0)
        c.setFillColor(rgb(SLIDE_ACCENT))
        c.rect(0,height-.13*inch,width,.13*inch,fill=1,stroke=0)
        title_style = ParagraphStyle("SlideTitle", fontName=bold, fontSize=23 if len(page["title"]) > 90 else 28, leading=26 if len(page["title"]) > 90 else 31, textColor=rgb(SLIDE_TITLE))
        title = Paragraph(escape(page["title"]), title_style)
        _, h = title.wrap(12*inch, 1.4*inch)
        title.drawOn(c, .7*inch, height-.5*inch-h)
        y = min(height-1.8*inch, height-.5*inch-h-.25*inch)
        body_style = ParagraphStyle("SlideBody", fontName=regular, fontSize=17 if page["kind"] == "cover" else 19, leading=20 if page["kind"] == "cover" else 23, textColor=rgb(SLIDE_BODY), spaceAfter=0)
        for line in page["lines"]:
            p = Paragraph(escape(line), body_style)
            _, h = p.wrap(11.75*inch, 5*inch)
            y -= h
            if y < .6*inch:
                raise RenderError("A slide's content cannot fit at a readable size. Shorten the long title or cover details.")
            p.drawOn(c, .85*inch, y)
            y -= 7 if page["kind"] == "cover" else 5
        c.setFont(regular, 10)
        c.setFillColor(rgb(SLIDE_MUTED))
        c.drawRightString(width-.65*inch, .25*inch, f"{i:02d} / {len(pages):02d}")
        c.showPage()
    c.save()
    return out.getvalue()


def native_pdf(data, pages):
    report = PROFILES[data["document_type"]].kind == "report"
    regular, bold, family = font_pair(pages, report)
    pdf = report_pdf(pages, regular, bold) if report else slide_pdf(pages, regular, bold)
    return pdf, family


def rasterize(pdf):
    if len(pdf) > MAX_PDF_BYTES:
        raise RenderError("PDF is too large to preview. Download the editable file instead.")
    document = pdfium.PdfDocument(pdf)
    try:
        count = len(document)
        if not 0 < count <= MAX_PAGES:
            raise RenderError(f"PDF has too many pages to preview (limit {MAX_PAGES}). Download the editable file instead.")
        result, total = [], 0
        for i in range(count):
            page = document[i]
            try:
                w, h = page.get_size()
                # The browser shows one page, without an inner document scrollbar.
                bitmap = page.render(scale=min(2.0, 1000/max(w,h)))
                try:
                    image = bitmap.to_pil()
                    buffer = BytesIO()
                    try:
                        image.save(buffer, format="PNG")
                        raw = buffer.getvalue()
                    finally:
                        image.close()
                    total += len(raw)
                    if total > MAX_IMAGE_BYTES:
                        raise RenderError("Page images are too large to preview. Download the editable file instead.")
                    result.append({"image": base64.b64encode(raw).decode("ascii"), "width": round(w,2), "height": round(h,2)})
                finally:
                    bitmap.close()
            finally:
                page.close()
        return result
    finally:
        document.close()


def render_document(data, prefer_office=True):
    """Actual PDF bytes and page images. Mode explicitly distinguishes renderers."""
    if not PREVIEW_LOCK.acquire(blocking=False):
        raise RenderBusy("Another preview is rendering. Please try again in a moment.")
    try:
        pages = canonical_pages(data)
        if prefer_office and office_available():
            try:
                pdf = office_pdf(data)
                return {
                    "mode": "office",
                    "label": "Rendered PDF · generated Office file",
                    "notice": "This PDF is rendered from the generated editable file by LibreOffice. Installed font substitutions and Word/PowerPoint may change pagination.",
                    "pdf": base64.b64encode(pdf).decode("ascii"),
                    "pages": rasterize(pdf),
                }
            except RenderError:
                # The native renderer remains useful even when LibreOffice cannot
                # run; label it honestly instead of showing stale results.
                pass
        pdf, font = native_pdf(data, pages)
        return {
            "mode": "draft",
            "label": "Rendered PDF · document draft",
            "notice": f"PDF draft rendered from the same document content ({font} font). It is a real PDF, but Word or PowerPoint may paginate differently. Review the editable file before submission.",
            "pdf": base64.b64encode(pdf).decode("ascii"),
            "pages": rasterize(pdf),
        }
    finally:
        PREVIEW_LOCK.release()
