import os
import uuid
import re
from pptx import Presentation
from pptx.util import Pt
from docx import Document

OUTPUT_DIR = "outputs"
os.makedirs(OUTPUT_DIR, exist_ok=True)

SECTION_TITLES = [
    "Overview", "Introduction", "Prerequisites", "Principles", "Detailed Breakdown",
    "Formulas", "Terminology", "Examples", "Visual Descriptions", "Historical Context",
    "Summary", "Self-Assessment", "Further Resources"
]

def _parse_sections(notes_text):
    lines = notes_text.replace("\r\n", "\n").splitlines()
    normalized = []
    for i, ln in enumerate(lines):
        stripped = ln.strip()
        stripped_clean = re.sub(r'^\s*\d+[\.\)]\s*', '', stripped)
        stripped_clean = stripped_clean.rstrip(':').strip()
        normalized.append((i, stripped_clean))

    starts = {}
    lower_titles = [t.lower() for t in SECTION_TITLES]
    for idx, txt in normalized:
        if txt.lower() in lower_titles:
            title = SECTION_TITLES[lower_titles.index(txt.lower())]
            starts[title] = idx

    parsed = {}
    starts_by_line = sorted([(title, starts[title]) for title in starts], key=lambda x: x[1])
    for i, (title, start_line) in enumerate(starts_by_line):
        end_line = len(lines)
        if i + 1 < len(starts_by_line):
            end_line = starts_by_line[i + 1][1]
        content_lines = lines[start_line + 1:end_line]
        parsed[title] = "\n".join(content_lines).strip()

    return parsed

def create_ppt_from_notes(notes_text, topic, unit, metadata):
    prs = Presentation()

    # Title slide
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = topic
    slide.placeholders[1].text = f"Unit: {unit}\n{metadata.get('author', '')}\n{metadata.get('institution', '')}"

    # Agenda
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Agenda"
    slide.placeholders[1].text = "\n".join(SECTION_TITLES)

    # Add section slides
    sections = _parse_sections(notes_text)
    for title, content in sections.items():
        add_content_slide(prs, title, content)

    # Summary slide
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Conclusion & Key Takeaways"
    slide.placeholders[1].text = "This concludes our discussion on the topic."

    filename = f"{topic}_{uuid.uuid4().hex[:8]}.pptx"
    filepath = os.path.join(OUTPUT_DIR, filename)
    prs.save(filepath)
    return filepath

def add_content_slide(prs, title, content):
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = title
    tf = slide.placeholders[1].text_frame
    tf.clear()
    for para in [p.strip() for p in content.split("\n") if p.strip()]:
        p = tf.add_paragraph()
        p.text = para
        for run in p.runs:
            run.font.size = Pt(18) 
