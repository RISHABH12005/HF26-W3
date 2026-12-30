"""Shared document profiles, canonical content and editable Office exports.

The UI preview and Office generators consume the same structured content.
Only the documented internship formatting and major presentation structure are
verified from existing requirements; other profiles remain starter templates.
"""
from __future__ import annotations

from dataclasses import dataclass, asdict
from datetime import date
from io import BytesIO
import json
import re
import unicodedata

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor as DocxRGBColor
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches as PptInches, Pt as PptPt

UNIVERSITY = "JAYPEE UNIVERSITY OF ENGINEERING AND TECHNOLOGY"
DEFAULT_DEPARTMENT = "Computer Science and Engineering"
MAX_FIELD_CHARS = 25000
MAX_CONTENT_CHARS = 100000
MAX_SLIDES = 100
MAX_TITLE_CHARS = 240


@dataclass(frozen=True)
class Section:
    id: str
    title: str
    guidance: str
    legacy: str = ""
    kind: str = "chapter"
    editable: bool = True


@dataclass(frozen=True)
class Profile:
    label: str
    kind: str
    description: str
    sections: tuple[Section, ...]
    source: str
    organization: bool = False


def s(key, title, guidance, legacy="", kind="chapter", editable=True):
    return Section(key, title, guidance, legacy, kind, editable)


INTERNSHIP_FRONT = (
    s("declaration", "DECLARATION", "Paste the university-approved declaration text. Sign only after reviewing the completed report.", kind="front"),
    s("certificate", "INTERNSHIP COMPLETION CERTIFICATE", "Insert the authentic organization-issued certificate in Word. Do not fabricate certification or signatures.", kind="front", editable=False),
    s("acknowledgement", "ACKNOWLEDGEMENT", "Write a truthful acknowledgement of support received.", kind="front"),
    s("summary", "EXECUTIVE SUMMARY", "Summarize the purpose, work completed and learning outcomes.", "overview", "front"),
    s("contents", "TABLE OF CONTENTS", "The chapter titles are inserted from this document. Update the table of contents and page numbers in your final edited file.", kind="toc", editable=False),
)

INTERNSHIP_CHAPTERS = (
    s("intro", "1. INTRODUCTION", "Describe the project, problem, objectives and scope.", "overview"),
    s("organization", "2. DESCRIPTION OF ORGANIZATION", "Use verified information about the organization and team.", "organization"),
    s("activities", "3. DESCRIPTION OF WORK", "Describe internship activities in logical sections.", "work"),
    s("design", "4. SYSTEM ANALYSIS AND DESIGN", "Describe architecture, methodology and relevant DFD/UML for an application, or proposed research methodology.", "work"),
    s("implementation", "5. IMPLEMENTATION AND TESTING", "Explain the implementation and actual test results; do not include source code.", "work"),
    s("results", "6. RESULTS AND DISCUSSION", "Present verified results, interpretation and limitations.", "results"),
    s("conclusion", "7. CONCLUSION", "Summarize work, outcomes, limitations and learning.", "conclusion"),
    s("references", "8. REFERENCES", "List only sources actually cited; verify details and citation order.", "references"),
    s("appendices", "9. APPENDICES", "Add supplementary material labelled Appendix A, Appendix B, and so on."),
)

MAJOR_SLIDES = (
    s("intro", "Introduction", "Project context, motivation and objective.", "overview", "slide"),
    s("problem", "Problem Statement", "Define the problem, intended users, scope and constraints.", "overview", "slide"),
    s("literature", "Literature Review", "Summarize verified prior work and the gap your project addresses.", kind="slide"),
    s("plan", "Work Plan", "Timeline and milestones aligned with your weekly reports.", "contribution", "slide"),
    s("contribution", "Individual Contribution", "Identify each team member's actual contribution.", "contribution", "slide"),
    s("work1", "Work Done So Far (1)", "Overview of the design, implementation or research methodology.", "work", "slide"),
    s("work2", "Work Done So Far (2)", "Implementation or experiment evidence; describe only completed work.", "results", "slide"),
    s("work3", "Work Done So Far (3)", "Testing, experiments or analysis with actual evidence.", kind="slide"),
    s("work4", "Work Done So Far (4)", "Distinct design, evaluation or results summary.", kind="slide"),
    s("remaining", "Work to be Done", "Remaining tasks, milestones, owners and risks.", kind="slide"),
    s("conclusion", "Conclusion", "Evidence-backed conclusion and current progress.", "conclusion", "slide"),
    s("references", "References", "References in IEEE format; only include sources you used.", "references", "slide"),
)

STARTER = "Starter profile — check your current department guideline before submission."
PROFILES = {
    "internship": Profile("Summer Internship Report", "report", "Organization, internship work, testing, results and references.", INTERNSHIP_FRONT + INTERNSHIP_CHAPTERS, "Formatting based on previously supplied JUET internship guidelines; verify your official template.", True),
    "minor1": Profile("Minor Project I Report", "report", "Problem, literature review, methodology and project plan.", (
        s("intro", "1. INTRODUCTION", "Problem context, motivation, objectives and scope.", "overview"),
        s("problem", "2. PROBLEM STATEMENT", "Define the problem and intended users.", "overview"),
        s("literature", "3. LITERATURE REVIEW", "Summarize relevant prior work with verified citations."),
        s("methodology", "4. PROPOSED METHODOLOGY", "Describe your planned approach and rationale.", "work"),
        s("plan", "5. WORK PLAN", "Milestones, timeline and deliverables.", "contribution"),
        s("expected", "6. EXPECTED OUTCOMES", "State intended outcomes, not fabricated results.", "results"),
        s("conclusion", "7. CONCLUSION", "Summarize your proposal and next steps.", "conclusion"),
        s("references", "8. REFERENCES", "List sources actually cited.", "references"),
    ), STARTER),
    "minor2": Profile("Minor Project II Report", "report", "Implementation or research progress, analysis and results.", (
        s("intro", "1. INTRODUCTION", "Project context, objectives and scope.", "overview"),
        s("literature", "2. LITERATURE REVIEW", "Prior work and the identified gap."),
        s("design", "3. SYSTEM ANALYSIS AND DESIGN", "Requirements, architecture, design and diagrams.", "work"),
        s("implementation", "4. IMPLEMENTATION / METHODOLOGY", "Describe the actual work completed.", "work"),
        s("testing", "5. TESTING / ANALYSIS", "Test cases, experiments and verified outcomes.", "results"),
        s("results", "6. RESULTS AND DISCUSSION", "Interpret results and note limitations.", "results"),
        s("conclusion", "7. CONCLUSION AND FUTURE WORK", "Summarize progress and next steps.", "conclusion"),
        s("references", "8. REFERENCES", "List sources actually cited.", "references"),
    ), STARTER),
    "major1": Profile("Major Project I Report", "report", "Requirements, methodology, work completed and milestones.", (
        s("intro", "1. INTRODUCTION", "Context, motivation, problem and objectives.", "overview"),
        s("problem", "2. PROBLEM STATEMENT", "Specific problem, scope and constraints.", "overview"),
        s("literature", "3. LITERATURE REVIEW", "Prior work and research/engineering gap."),
        s("methodology", "4. REQUIREMENTS AND METHODOLOGY", "Requirements, proposed method, design and plan.", "work"),
        s("completed", "5. WORK COMPLETED", "Evidence-backed progress and contribution of each member.", "work"),
        s("plan", "6. WORK PLAN", "Remaining milestones and timeline.", "contribution"),
        s("conclusion", "7. CONCLUSION", "Current status, risks and next steps.", "conclusion"),
        s("references", "8. REFERENCES", "Verified sources in the department-required style.", "references"),
    ), STARTER),
    "major2": Profile("Major Project II Report", "report", "Final design, implementation, testing and evaluation.", (
        s("intro", "1. INTRODUCTION", "Context, problem, objectives and scope.", "overview"),
        s("literature", "2. LITERATURE REVIEW", "Prior work and gap."),
        s("design", "3. SYSTEM ANALYSIS AND DESIGN", "Architecture, methodology and relevant diagrams.", "work"),
        s("implementation", "4. IMPLEMENTATION / EXPERIMENTS", "Actual implementation or research experiments.", "work"),
        s("testing", "5. TESTING AND EVALUATION", "Methods, test cases, measurements and results.", "results"),
        s("results", "6. RESULTS AND DISCUSSION", "Interpretation, comparisons and limitations.", "results"),
        s("conclusion", "7. CONCLUSION AND FUTURE WORK", "Conclusions supported by evidence.", "conclusion"),
        s("references", "8. REFERENCES", "Verified sources in the required style.", "references"),
        s("appendices", "9. APPENDICES", "Supplementary material."),
    ), STARTER),
    "major_ppt": Profile("Major Project Presentation", "presentation", "Nine review sections, progress evidence, contributions and IEEE references.", MAJOR_SLIDES, "Based on the previously supplied major-project section requirements. No AI-generated images; verify the current slide limits and institution template."),
    "minor_ppt": Profile("Major & Minor Project PPT", "presentation", "Project problem, approach, progress and next steps.", (
        s("intro", "Introduction", "Introduce the project, motivation and intended users.", "overview", "slide"),
        s("problem", "Problem Statement", "Define the problem, scope and objectives.", "overview", "slide"),
        s("literature", "Literature Review", "Summarize verified related work and identify the gap.", kind="slide"),
        s("objectives", "Objectives", "List measurable objectives and expected deliverables.", kind="slide"),
        s("methodology", "Proposed Methodology", "Describe the approach, tools, architecture and workflow.", "work", "slide"),
        s("design", "System Design / Research Method", "Describe relevant system design or research methodology.", kind="slide"),
        s("completed", "Work Completed", "Describe the actual progress completed so far.", "work", "slide"),
        s("plan", "Work Plan", "Add milestones and timeline.", "contribution", "slide"),
        s("results", "Expected Outcomes / Initial Results", "Expected outcomes or verified initial results; do not invent results.", "results", "slide"),
        s("conclusion", "Conclusion and Next Steps", "Summarize the current status and next milestone.", "conclusion", "slide"),
        s("references", "References", "Add sources actually cited.", "references", "slide"),
    ), STARTER),
    "internship_ppt": Profile("Summer Internship Report PPT", "presentation", "Internship organization, work completed, outcomes and learning.", (
        s("organization", "Organization Profile", "Verified details of the organization, team and domain.", "organization", "slide"),
        s("objectives", "Internship Objectives", "Objectives and expected learning outcomes.", "overview", "slide"),
        s("problem", "Problem / Project Scope", "Explain the assigned problem, users and scope.", "overview", "slide"),
        s("tools", "Tools and Technologies", "Tools and technologies actually used.", "work", "slide"),
        s("work", "Work Completed", "Describe the work completed during the internship.", "work", "slide"),
        s("methodology", "Implementation / Methodology", "Approach, design and implementation steps.", "work", "slide"),
        s("results", "Results and Learning", "Verified outcomes, tests and lessons learned.", "results", "slide"),
        s("challenges", "Challenges and Solutions", "Real challenges and how they were addressed.", kind="slide"),
        s("contribution", "Individual Contribution", "Describe your personal contribution and actual responsibilities.", "contribution", "slide"),
        s("conclusion", "Conclusion and Future Work", "Summarize outcomes and possible next steps.", "conclusion", "slide"),
        s("references", "References", "Sources cited in the presentation.", "references", "slide"),
    ), STARTER, True),
}

REPORT_PROFILES = {key: {"label": p.label, "chapters": [(section.title, section.guidance) for section in p.sections if section.kind == "chapter"]} for key, p in PROFILES.items() if p.kind == "report"}
# Historical API: these are maximum section allocations, not total exported slides.
PPT_SECTIONS = [
    ("Introduction", 1, "Project context, motivation and objective."),
    ("Problem Statement", 1, "Specific problem, users, scope and constraints."),
    ("Literature Review", 2, "Use 1–2 slides."),
    ("Work Plan", 1, "Timeline and milestones."),
    ("Individual Contribution", 1, "Identify each member's actual contribution."),
    ("Work Done So Far", 4, "Use 3–4 slides with evidence."),
    ("Work to be Done", 1, "Remaining tasks and risks."),
    ("Conclusion", 1, "Evidence-backed conclusion."),
    ("References", 1, "IEEE format."),
]


class InputError(ValueError):
    """An invalid or excessively large user submission."""


def safe_text(value, limit):
    if not isinstance(value, str):
        raise InputError("All document values must be text.")
    if len(value) > limit:
        raise InputError(f"A field exceeds the {limit:,}-character limit.")
    value = value.replace("\r\n", "\n").replace("\r", "\n").strip()
    # XML 1.0 characters supported by both editable Office document formats.
    if any(not (ch in "\t\n" or 0x20 <= ord(ch) <= 0xD7FF or 0xE000 <= ord(ch) <= 0xFFFD or 0x10000 <= ord(ch) <= 0x10FFFF) for ch in value):
        raise InputError("Remove unsupported control characters from your document text.")
    return value


def normalize(data, require_details=False):
    typ = data.get("document_type")
    if typ not in PROFILES:
        raise InputError("Choose a valid document profile.")
    result = {"document_type": typ}
    defaults = {"department": DEFAULT_DEPARTMENT, "year": str(date.today().year)}
    for name, limit in {
        "project_title": MAX_TITLE_CHARS, "student_name": 180, "enrollment": 100,
        "organization": 200, "guide": 180, "department": 180, "year": 30,
        "overview": MAX_FIELD_CHARS, "work": MAX_FIELD_CHARS, "results": MAX_FIELD_CHARS,
        "contribution": MAX_FIELD_CHARS, "conclusion": MAX_FIELD_CHARS, "references": MAX_FIELD_CHARS,
    }.items():
        result[name] = safe_text(data.get(name, defaults.get(name, "")), limit)
    if require_details and (not result["project_title"] or not result["student_name"]):
        raise InputError("Project title and student/presenter name are required.")
    raw = data.get("sections_json", "")
    try:
        sections = json.loads(raw) if isinstance(raw, str) and raw else data.get("sections", {})
    except (json.JSONDecodeError, RecursionError) as exc:
        raise InputError("Invalid document section data.") from exc
    allowed = {section.id for section in PROFILES[typ].sections if section.editable}
    if not isinstance(sections, dict) or not set(sections) <= allowed:
        raise InputError("Document sections do not match the selected profile.")
    result["sections"] = {key: safe_text(value, MAX_FIELD_CHARS) for key, value in sections.items()}
    if sum(len(v) for v in result.values() if isinstance(v, str)) + sum(map(len, result["sections"].values())) > MAX_CONTENT_CHARS:
        raise InputError(f"Document exceeds {MAX_CONTENT_CHARS:,} characters. Split it into smaller drafts.")
    return result


def profile_api():
    return {key: {"label": p.label, "kind": p.kind, "description": p.description, "source": p.source, "organization": p.organization, "sections": [asdict(section) for section in p.sections]} for key, p in PROFILES.items()}


def cover_lines(data):
    p = PROFILES[data["document_type"]]
    student = data["student_name"] or "[Student name]"
    if data["enrollment"]:
        student += f" ({data['enrollment']})"
    lines = [p.label]
    if p.organization:
        lines.extend(["Completed at", data["organization"] or "[Organization name]"])
    lines.extend(["Submitted by", student])
    if data["guide"]:
        lines.append("Under the guidance of: " + data["guide"])
    lines.extend([UNIVERSITY, (data["department"] or "[Department]").upper(), f"Guna, Madhya Pradesh · {data['year'] or '[Academic year]'}"])
    return lines


def section_content(data, section):
    if not section.editable:
        if section.kind == "toc":
            return "\n".join(c.title for c in PROFILES[data["document_type"]].sections if c.kind == "chapter")
        return "[" + section.guidance + "]"
    if section.id in data["sections"]:
        supplied = data["sections"][section.id]
    else:
        supplied = data.get(section.legacy, "") if section.legacy else ""
    return supplied or "[To complete: " + section.guidance + "]"


def display_width(ch):
    if unicodedata.combining(ch):
        return 0
    if unicodedata.east_asian_width(ch) in {"F", "W"}:
        return 2
    if ch in "WMwm@%#":
        return 1.35
    return 1


def wrap_lines(text: str, width: int = 60):
    """Lossless conservative line wrapping for slide bodies (no text discarded)."""
    rows = []
    for paragraph in text.splitlines():
        if not paragraph.strip():
            continue
        # Preserve words; break an extremely long token only when necessary.
        # CJK/emoji wide characters receive a larger width allowance.
        line, size = "", 0.0
        for word in paragraph.split():
            wsize = sum(display_width(c) for c in word)
            if line and size + 1 + wsize > width:
                rows.append(line)
                line, size = "", 0.0
            if wsize <= width:
                line = (line + " " if line else "") + word
                size += wsize + (1 if size else 0)
                continue
            for ch in word:
                cw = display_width(ch)
                if line and size + cw > width:
                    rows.append(line)
                    line, size = "", 0.0
                line += ch
                size += cw
        if line:
            rows.append(line)
    return rows or [""]


def canonical_pages(data):
    """Ordered export content. A report section can span multiple physical pages."""
    p = PROFILES[data["document_type"]]
    title = data["project_title"] or "[PROJECT TITLE]"
    pages = [{"id": "cover", "field": None, "kind": "cover", "title": title.upper() if p.kind == "report" else title, "lines": cover_lines(data), "body": ""}]
    for section in p.sections:
        body = section_content(data, section)
        if p.kind == "presentation":
            rows = wrap_lines(body, width=54)
            for i in range(0, len(rows), 9):
                pages.append({"id": section.id + (f"-{i//9+1}" if i else ""), "field": section.id, "kind": "slide", "title": section.title + (" (continued)" if i else ""), "lines": rows[i:i+9], "body": "\n".join(rows[i:i+9])})
                if len(pages) > MAX_SLIDES:
                    raise InputError(f"This presentation exceeds {MAX_SLIDES} slides. Shorten the content or split the presentation.")
        else:
            pages.append({"id": section.id, "field": section.id if section.editable else None, "kind": section.kind, "title": section.title, "lines": [], "body": body})
    return pages


def set_page_field(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    paragraph._p.append(fld)


def set_page_numbering(section, fmt):
    section.footer.is_linked_to_previous = False
    footer = section.footer.paragraphs[0]
    footer.clear()
    set_page_field(footer)
    sect_pr = section._sectPr
    old = sect_pr.find(qn("w:pgNumType"))
    if old is not None:
        sect_pr.remove(old)
    field = OxmlElement("w:pgNumType")
    field.set(qn("w:fmt"), fmt)
    field.set(qn("w:start"), "1")
    sect_pr.append(field)


def configure_doc(doc):
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Inches(210 / 25.4), Inches(297 / 25.4)
    sec.top_margin = sec.bottom_margin = sec.right_margin = Inches(1)
    sec.left_margin = Inches(1.5)
    normal = doc.styles["Normal"]
    normal.font.name, normal.font.size = "Times New Roman", Pt(12)
    normal.font.color.rgb = DocxRGBColor(0, 0, 0)
    normal.paragraph_format.line_spacing = 1.15
    normal.paragraph_format.space_after = Pt(6)
    for name, size in [("Heading 1", 16), ("Heading 2", 14), ("Heading 3", 12)]:
        st = doc.styles[name]
        st.font.name, st.font.size, st.font.bold = "Times New Roman", Pt(size), True
        st.font.color.rgb = DocxRGBColor(0, 0, 0)
        st.paragraph_format.keep_with_next = True
        st.paragraph_format.line_spacing = 1.15
    # No page number on the cover. Roman front matter and Arabic chapter numbering
    # follow conventional draft formatting; users can verify local course rules.


def centered(doc, text, size=12, bold=False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    r.bold, r.font.name, r.font.size = bold, "Times New Roman", Pt(size)
    return p


def build_report(data):
    data = normalize(data)
    pages = canonical_pages(data)
    doc = Document()
    configure_doc(doc)
    doc.core_properties.title = data["project_title"] or "Academic report"
    doc.core_properties.author = data["student_name"]
    cover = pages[0]
    p = centered(doc, cover["title"], 16, True)
    p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(66), Pt(28)
    for i, line in enumerate(cover["lines"]):
        p = centered(doc, line, 14 if i == 0 or line == UNIVERSITY else 12, i == 0 or line == UNIVERSITY)
        if line in {"Submitted by", UNIVERSITY}:
            p.paragraph_format.space_before = Pt(18)
    if any(p["kind"] in {"front", "toc"} for p in pages):
        set_page_numbering(doc.add_section(WD_SECTION_START.NEW_PAGE), "lowerRoman")
    else:
        set_page_numbering(doc.add_section(WD_SECTION_START.NEW_PAGE), "decimal")
    started = False
    prev_kind = None
    for page in pages[1:]:
        if page["kind"] == "chapter" and prev_kind in {"front", "toc"}:
            set_page_numbering(doc.add_section(WD_SECTION_START.NEW_PAGE), "decimal")
        elif started:
            doc.add_page_break()
        doc.add_heading(page["title"], 1)
        if page["kind"] == "toc":
            # Chapter titles remain readable before Word updates the actual field.
            for line in page["body"].splitlines():
                p = doc.add_paragraph(line)
            doc.add_paragraph("[Update the final table of contents and page numbers after completing and reviewing the report.]")
        else:
            for line in page["body"].splitlines():
                if line.strip():
                    doc.add_paragraph(line.strip())
        started, prev_kind = True, page["kind"]
    out = BytesIO()
    doc.save(out)
    out.seek(0)
    return out


SLIDE_WIDTH = 13.333
SLIDE_HEIGHT = 7.5
SLIDE_BG = (15, 23, 38)
SLIDE_ACCENT = (110, 157, 255)
SLIDE_TITLE = (240, 245, 255)
SLIDE_BODY = (218, 227, 240)
SLIDE_MUTED = (165, 181, 202)


def add_slide(prs, page, number, total):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor(*SLIDE_BG)
    band = slide.shapes.add_shape(1, 0, 0, prs.slide_width, PptInches(.13))
    band.fill.solid()
    band.fill.fore_color.rgb = RGBColor(*SLIDE_ACCENT)
    band.line.fill.background()
    cover = page["kind"] == "cover"
    title = slide.shapes.add_textbox(PptInches(.65), PptInches(.45), PptInches(12.0), PptInches(1.15)).text_frame
    title.word_wrap = True
    p = title.paragraphs[0]
    p.text = page["title"]
    p.font.name = "Aptos Display"
    p.font.size = PptPt(23 if len(page["title"]) > 90 else 28)
    p.font.bold = True
    p.font.color.rgb = RGBColor(*SLIDE_TITLE)
    body = slide.shapes.add_textbox(PptInches(.8), PptInches(1.75), PptInches(11.75), PptInches(4.85)).text_frame
    body.word_wrap = True
    rows = page["lines"]
    for i, line in enumerate(rows):
        p = body.paragraphs[0] if i == 0 else body.add_paragraph()
        p.text = line
        p.font.name = "Aptos"
        p.font.size = PptPt(17 if cover else 19)
        p.font.color.rgb = RGBColor(*SLIDE_BODY)
        p.space_after = PptPt(7 if cover else 5)
        p.space_before = PptPt(0)
        p.line_spacing = 1.0
    footer = slide.shapes.add_textbox(PptInches(.65), PptInches(7.02), PptInches(12), PptInches(.3)).text_frame.paragraphs[0]
    footer.text = f"{number:02d} / {total:02d}"
    footer.font.name = "Aptos"
    footer.font.size = PptPt(10)
    footer.font.color.rgb = RGBColor(*SLIDE_MUTED)
    footer.alignment = PP_ALIGN.RIGHT


def build_ppt(data):
    # Preserve the historical direct helper default for callers that pass report data.
    typ = data.get("presentation_type") or data.get("document_type")
    if typ not in PROFILES or PROFILES[typ].kind != "presentation":
        typ = "major_ppt"
    data = normalize(dict(data, document_type=typ))
    pages = canonical_pages(data)
    prs = Presentation()
    prs.slide_width, prs.slide_height = PptInches(SLIDE_WIDTH), PptInches(SLIDE_HEIGHT)
    prs.core_properties.title = data["project_title"] or "Academic presentation"
    prs.core_properties.author = data["student_name"]
    for i, page in enumerate(pages, 1):
        add_slide(prs, page, i, len(pages))
    out = BytesIO()
    prs.save(out)
    out.seek(0)
    return out
