import streamlit as st
import google.generativeai as genai
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE
import io
import re
import math
import tempfile
import os
import requests
from concurrent.futures import ThreadPoolExecutor
from PIL import Image
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
from pptx.oxml.ns import qn

# Load the API key securely from environment variable
api_key = os.getenv("GOOGLE_API_KEY")
if not api_key:
    st.error("GOOGLE_API_KEY environment variable not set!")
    st.stop()
genai.configure(api_key=api_key)

# Models are tried in this order. Set GEMINI_MODEL to override the first choice.
MODEL_CANDIDATES = [m for m in [
    os.getenv("GEMINI_MODEL"),
    "gemini-2.5-flash",
    "gemini-3.6-flash",
    "gemini-3.5-flash",
    "gemini-2.5-flash-lite",
] if m]

# Default theme configurations
DEFAULT_THEMES = {
    # Each theme pairs a heading font with a body font that suit its look.
    "Professional Blue": {   # dark navy, classic serif headings
        "background": RGBColor(11, 31, 58),
        "title_color": RGBColor(255, 255, 255),
        "text_color": RGBColor(214, 224, 238),
        "accent": RGBColor(0, 160, 223),
        "title_font": "Georgia",
        "text_font": "Calibri"
    },
    "Modern Green": {        # light and fresh, rounded humanist headings
        "background": RGBColor(244, 248, 242),
        "title_color": RGBColor(22, 82, 66),
        "text_color": RGBColor(38, 50, 44),
        "accent": RGBColor(46, 160, 90),
        "title_font": "Trebuchet MS",
        "text_font": "Calibri"
    },
    "Light Corporate": {     # white, formal serif headings
        "background": RGBColor(255, 255, 255),
        "title_color": RGBColor(13, 71, 161),
        "text_color": RGBColor(33, 33, 33),
        "accent": RGBColor(25, 118, 210),
        "title_font": "Cambria",
        "text_font": "Calibri"
    },
    "Dark Tech": {           # charcoal, monospaced headings
        "background": RGBColor(28, 30, 36),
        "title_color": RGBColor(0, 200, 255),
        "text_color": RGBColor(208, 212, 220),
        "accent": RGBColor(0, 150, 255),
        "title_font": "Consolas",
        "text_font": "Calibri"
    }
}

def hex_to_rgb(hex_color):
    """Convert hex color to RGBColor"""
    hex_color = hex_color.lstrip('#')
    return RGBColor(*tuple(int(hex_color[i:i+2], 16) for i in (0, 2, 4)))

def extract_theme_from_pptx(uploaded_file):
    """Extract theme colors and fonts from an uploaded PowerPoint file"""
    with tempfile.NamedTemporaryFile(delete=False) as tmp_file:
        tmp_file.write(uploaded_file.read())
        tmp_file_path = tmp_file.name
    
    prs = Presentation(tmp_file_path)
    theme = {
        "background": RGBColor(255, 255, 255),  # Default white if not found
        "title_color": RGBColor(0, 0, 0),       # Default black
        "text_color": RGBColor(0, 0, 0),        # Default black
        "accent": RGBColor(79, 129, 189),       # Default blue
        "title_font": "Calibri",
        "text_font": "Calibri",
        "template_path": tmp_file_path  # Store the template path for later use
    }
    
    try:
        # Get colors from master slide
        slide_master = prs.slide_master
        
        # Handle background color
        if hasattr(slide_master.background, 'fill'):
            if slide_master.background.fill.type == 1:  # Solid fill
                theme["background"] = slide_master.background.fill.fore_color.rgb
        
        # Try to get title and text colors from placeholders
        for shape in slide_master.shapes:
            if shape.has_text_frame and shape.text.strip():
                try:
                    if 'title' in shape.name.lower():
                        theme["title_color"] = shape.text_frame.paragraphs[0].font.color.rgb
                        theme["title_font"] = shape.text_frame.paragraphs[0].font.name
                    else:
                        theme["text_color"] = shape.text_frame.paragraphs[0].font.color.rgb
                        theme["text_font"] = shape.text_frame.paragraphs[0].font.name
                except:
                    continue
        
        # Try to get accent color from first shape with fill
        for shape in slide_master.shapes:
            if hasattr(shape, 'fill'):
                try:
                    if shape.fill.type == 1:  # Solid fill
                        theme["accent"] = shape.fill.fore_color.rgb
                        break
                except:
                    continue
    
    except Exception as e:
        st.warning(f"Couldn't fully extract theme: {str(e)}. Using default colors where needed.")
    
    return theme

def generate_slide_content(topic, slide_count):
    prompt = f"""Create a comprehensive presentation on '{topic}' with exactly {slide_count} slides. 
    For each slide, provide:
    1. A clear title in [Title:] format
    2. 3-5 detailed bullet points in [Content:] format (each point should be 2-3 lines/40-60 words)
    3. Optional speaker notes in [Notes:] format
    4. Layout suggestion in [Layout:] format (title-only, title-content, two-column, section-header)
    
    Structure your response like this:
    [Title:] Slide Title
    [Layout:] title-content
    [Content:]
    - Main Point 1: Detailed explanation spanning 1-2 lines with supporting information that provides context and value to the audience. This makes each point substantial.
    - Main Point 2: Another complete thought with sufficient detail to stand alone as a mini-paragraph, giving the audience concrete information they can use.
    - Main Point 3: Final point with enough depth to be meaningful, typically consisting of 2-3 sentences that develop a complete idea.
    [Notes:] Additional notes here
    
    Important guidelines:
    - Do not give only placeholders or labels. Write full, rich content for each bullet point.
    - Apply the same for the Questionnaire slide too, don't just keep placeholders, generate 10 questions.
    - Avoid general outlines — generate fully written content as if it's going directly into a slide.
    - Each bullet point should be 2-3 lines (30-50 words)
    - Provide complete thoughts with supporting details
    - Maintain parallel structure across points
    - Avoid single-sentence bullet points
    - Focus on substance over brevity
    
    Include these sections (adjust based on requested slide count):
    - Title slide
    - Introduction/Overview
    - Key Concepts
    - Detailed Analysis
    - Case Studies/Examples
    - Applications
    - Challenges
    - Future Trends
    - Conclusion
    
    After generating the content for the above presentation sections, add a clear separator:
    --- QUESTIONNAIRE ---
    
    Then generate 10 multiple-choice questions testing the user's understanding of the presentation:
    Format each question like:
    [Question: Your question text here?]
    - [A] Option A
    - [B] Option B
    - [C] Option C
    - [D] Option D
    [Correct: C]
    
    Ensure:
    - Questions cover all key areas: introduction, concepts, analysis, case studies, applications, challenges, and future trends
    - Each question has exactly 4 options
    - Clearly indicate the correct answer
    - Questions test comprehension of the presentation content
    
    Finally, add a separator:
    --- ANSWER KEY ---
    
    Then provide an answer key listing all correct answers in the format:
    [Answer Key]
    1. C
    2. A
    3. B
    ... [continue for all 10 questions]
    
    Please ensure the presentation content is presented first, followed by the questionnaire, then the answer key.

    Begin the content generation now.
    """

    last_error = None
    for model_name in MODEL_CANDIDATES:
        try:
            model = genai.GenerativeModel(model_name)
            response = model.generate_content(prompt)
            text = response.text
            if text and text.strip():
                return text
        except Exception as e:  # model retired, overloaded, quota, blocked...
            last_error = e
            continue
    raise RuntimeError(f"No Gemini model returned content. Last error: {last_error}")

# ---------------------------------------------------------------------------
# Parsing
# ---------------------------------------------------------------------------
TAG_RE = re.compile(r'\[(Title|Layout|Content|Notes)\s*:?\s*\]\**:?\s*(.*)', re.I)
BULLET_RE = re.compile(r'^(?:[-*\u2022\u2013]|\d+[.)])\s+(.*)')
SEP_RE = re.compile(r'^[\s\-_*=#]{3,}$')
LABEL_RE = re.compile(r'^\**[^:\n]{1,70}:\**\s')
VALID_LAYOUTS = ['title-only', 'title-content', 'two-column', 'section-header']

def clean_md(text):
    """Remove markdown emphasis characters, keep the words."""
    text = text.replace('**', '').replace('__', '').replace('`', '')
    return text.strip().strip('*_').strip()

def parse_main_slides(main_content):
    slides, cur, section = [], None, None
    for raw in main_content.split('\n'):
        line = raw.strip()
        if not line or SEP_RE.match(line):
            continue
        probe = re.sub(r'^[\s#>*_`]+', '', line)
        m = TAG_RE.match(probe)
        if m:
            tag, rest = m.group(1).lower(), clean_md(m.group(2))
            if tag == 'title':
                if cur:
                    slides.append(cur)
                cur = {'title': rest, 'content': [], 'notes': '', 'layout': 'title-content'}
                section = 'title'
            elif cur is None:
                continue
            elif tag == 'layout':
                layout = clean_md(rest).strip('[]').lower()
                cur['layout'] = layout if layout in VALID_LAYOUTS else 'title-content'
                section = 'content'
            elif tag == 'content':
                section = 'content'
                if rest:
                    cur['content'].append(rest)
            elif tag == 'notes':
                section = 'notes'
                cur['notes'] = rest
            continue
        if cur is None or re.match(r'^\W*Slide\s+\d+\W*$', line, re.I):
            continue
        if section == 'title' and not cur['title']:
            cur['title'] = clean_md(line)
            continue
        if section == 'notes':
            cur['notes'] = (cur['notes'] + ' ' + clean_md(line)).strip()
            continue
        b = BULLET_RE.match(line)
        if b:
            cur['content'].append(clean_md(b.group(1)))
        elif LABEL_RE.match(line) or not cur['content']:
            cur['content'].append(clean_md(line))
        else:  # wrapped continuation of the previous bullet
            cur['content'][-1] += ' ' + clean_md(line)
    if cur:
        slides.append(cur)
    for s in slides:
        s['content'] = [c for c in s['content'] if c]
    return slides

def parse_questionnaire(text):
    questions, cur = [], None
    for raw in text.split('\n'):
        line = clean_md(raw.strip())
        if not line or SEP_RE.match(line):
            continue
        mq = re.match(r'^\[?\s*Question\s*\d*\s*:\s*(.*?)\]?$', line, re.I)
        mc = re.match(r'^\[?\s*Correct(?:\s*Answer)?\s*:\s*\(?([A-D])', line, re.I)
        mo = re.match(r'^[-*\u2022]?\s*\[?\(?([A-D])[\]\).:]\s*(.*)$', line)
        if mq:
            if cur:
                questions.append(cur)
            cur = {'text': mq.group(1).strip(), 'options': [], 'correct': ''}
        elif cur is not None and mc:
            cur['correct'] = mc.group(1).upper()
        elif cur is not None and mo:
            cur['options'].append(mo.group(2).strip())
    if cur:
        questions.append(cur)
    return questions

def parse_slide_content(slide_text):
    parts = re.split(r'-{2,}\s*QUESTIONNAIRE\s*-{2,}', slide_text, maxsplit=1, flags=re.I)
    main_content = parts[0]
    remaining = parts[1] if len(parts) > 1 else ""
    qa_parts = re.split(r'-{2,}\s*ANSWER KEY\s*-{2,}', remaining, maxsplit=1, flags=re.I)
    questionnaire_content = qa_parts[0]
    answer_key_content = qa_parts[1] if len(qa_parts) > 1 else ""

    slides = parse_main_slides(main_content)
    questionnaire = parse_questionnaire(questionnaire_content) if questionnaire_content.strip() else []

    answer_key = []
    for line in answer_key_content.split('\n'):
        m = re.match(r'^\W*\d+[.)]\s*\W*([A-D])\b', line.strip())
        if m:
            answer_key.append(m.group(1))
    return slides, questionnaire, answer_key

# ---------------------------------------------------------------------------
# Layout and text-fitting helpers
# ---------------------------------------------------------------------------
LAYOUT_HINTS = {
    'title':          (["title slide"], 0),
    'title-only':     (["title only"], 5),
    'title-content':  (["title and content"], 1),
    'section-header': (["section header"], 2),
    'two-column':     (["two content"], 3),
}

def find_layout(prs, key):
    hints, fallback = LAYOUT_HINTS[key]
    for layout in prs.slide_layouts:
        if any(h in layout.name.lower() for h in hints):
            return layout
    return prs.slide_layouts[fallback if fallback < len(prs.slide_layouts) else 0]

def drop_existing_slides(prs):
    """Remove the sample slides that come with an uploaded template."""
    sld_id_lst = prs.slides._sldIdLst
    for sld_id in list(sld_id_lst):
        prs.part.drop_rel(sld_id.rId)
        sld_id_lst.remove(sld_id)

def fit_font_size(texts, width_in, height_in, max_pt=28, min_pt=12, pad_w=0.9, char_w=0.47):
    """Largest font size (pt) at which the paragraphs fit the box, and whether they fit at all."""
    usable_w = max(width_in - pad_w, 1.0)
    for size in range(max_pt, min_pt - 1, -1):
        chars_per_line = max(8, (usable_w * 72) / (char_w * size))
        lines = sum(math.ceil(max(len(t), 1) / chars_per_line) for t in texts)
        needed = lines * size * 1.2 + len(texts) * 8
        if needed <= height_in * 72 * 0.88:
            return size, True
    return min_pt, False

def chunk_for_fit(items, width_in, height_in, min_pt=14, char_w=0.47, pad_w=0.9):
    """Split bullets across several slides if they cannot fit one slide at a readable size."""
    chunks, cur = [], []
    for item in items:
        trial = cur + [item]
        if cur and not fit_font_size(trial, width_in, height_in, min_pt=min_pt, char_w=char_w, pad_w=pad_w)[1]:
            chunks.append(cur)
            cur = [item]
        else:
            cur = trial
    if cur:
        chunks.append(cur)
    return chunks

def split_label(text):
    """'Label: explanation' -> ('Label', 'explanation') when the label is short."""
    if ':' in text:
        label, rest = text.split(':', 1)
        if 0 < len(label.split()) <= 8 and rest.strip():
            return label.strip(), rest.strip()
    return None, text

def style_run(run, theme, use_theme, size_pt=None, bold=None, title=False):
    if size_pt:
        run.font.size = Pt(size_pt)
    if bold is not None:
        run.font.bold = bold
    if use_theme:
        run.font.color.rgb = theme["title_color"] if title else theme["text_color"]
        font = theme.get("title_font") if title else theme.get("text_font")
        if font:
            run.font.name = font

def no_bullet(p):
    pPr = p._p.get_or_add_pPr()
    pPr.set('marL', '0')
    pPr.set('indent', '0')
    for child in list(pPr):
        if child.tag.endswith('}buNone') or child.tag.endswith('}buChar') or child.tag.endswith('}buAutoNum'):
            pPr.remove(child)
    pPr.append(pPr.makeelement('{http://schemas.openxmlformats.org/drawingml/2006/main}buNone', {}))

def set_text_frame(tf, items, theme, use_theme, size_pt, bold_labels=True, bold_first=False,
                   align=PP_ALIGN.LEFT, bullets_have_labels=True, bullets=True):
    tf.clear()
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()  # reuse the empty first paragraph
        p.level = 0
        p.alignment = align
        p.space_after = Pt(8)
        if not bullets:
            no_bullet(p)
        label, rest = split_label(item) if (bold_labels and bullets_have_labels) else (None, item)
        if label:
            r1 = p.add_run()
            r1.text = label + ": "
            style_run(r1, theme, use_theme, size_pt, bold=True)
            r2 = p.add_run()
            r2.text = rest
            style_run(r2, theme, use_theme, size_pt)
        else:
            r = p.add_run()
            r.text = item
            style_run(r, theme, use_theme, size_pt, bold=True if (bold_first and i == 0) else None)
    try:
        tf.auto_size = MSO_AUTO_SIZE.NONE  # sizes come from fit_font_size(); avoids viewer-dependent shrinking
    except Exception:
        pass

def set_title(shape, text, theme, use_theme, default_size=None, align=PP_ALIGN.CENTER):
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    n = len(text)
    size = 36 if n <= 45 else 32 if n <= 60 else 28 if n <= 80 else 24
    if default_size:
        size = min(size, default_size)
    if use_theme:
        style_run(r, theme, use_theme, size, bold=True, title=True)
    elif n > 55:  # template title: only shrink when long
        r.font.size = Pt(size)

def set_geom(shape, left, top, width, height):
    shape.left, shape.top, shape.width, shape.height = Inches(left), Inches(top), Inches(width), Inches(height)

def geometry(kind, W, H):
    """Placeholder boxes (inches) for the built-in theme, scaled to the slide size."""
    m = 0.7
    if kind == 'title':
        return (m, 2.2, W - 2 * m, 1.7), [(m + 0.5, 4.1, W - 2 * m - 1.0, 1.3)]
    if kind == 'section-header':
        return (m, 2.4, W - 2 * m, 1.4), [(m + 0.5, 4.0, W - 2 * m - 1.0, 1.6)]
    if kind == 'two-column':
        cw = (W - 2 * m - 0.4) / 2
        return (m, 0.4, W - 2 * m, 1.1), [(m, 1.8, cw, H - 2.4), (m + cw + 0.4, 1.8, cw, H - 2.4)]
    if kind == 'title-only':
        return (m, 0.4, W - 2 * m, 1.1), []
    return (m, 0.4, W - 2 * m, 1.1), [(m, 1.8, W - 2 * m, H - 2.4)]

def body_placeholders(slide):
    return [ph for ph in slide.placeholders if ph.placeholder_format.idx != 0 and ph.has_text_frame]

def new_slide(prs, theme, use_theme, kind, title, W, H):
    """Create a slide of the given kind; returns (slide, [body shapes], [(w, h) of each body in inches])."""
    layout_key = 'title' if kind == 'title' else kind
    slide = prs.slides.add_slide(find_layout(prs, layout_key))
    if use_theme:
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = theme["background"]
        t_geom, b_geoms = geometry(kind, W, H)
        set_geom(slide.shapes.title, *t_geom)
        bodies = body_placeholders(slide)
        for shape, g in zip(bodies, b_geoms):
            set_geom(shape, *g)
    else:
        bodies = body_placeholders(slide)
    sizes = [(b.width / 914400, b.height / 914400) for b in bodies]
    set_title(slide.shapes.title, title, theme, use_theme)
    return slide, bodies, sizes

def template_body_size(prs, kind):
    """Body placeholder size for a layout (used to decide on splitting before creating slides)."""
    layout = find_layout(prs, kind)
    for ph in layout.placeholders:
        if ph.placeholder_format.idx != 0:
            return ph.width / 914400, ph.height / 914400
    return prs.slide_width / 914400 - 1.4, prs.slide_height / 914400 - 2.4

def short_subtitle(text, limit=160):
    text = split_label(text)[1] if split_label(text)[0] else text
    if len(text) <= limit:
        return text
    cut = text[:limit]
    end = max(cut.rfind('. '), cut.rfind('; '))
    return (cut[:end + 1] if end > 60 else cut.rsplit(' ', 1)[0] + '...')

# ---------------------------------------------------------------------------
# Slide builders
# ---------------------------------------------------------------------------
def create_question_slide(prs, question, question_num, theme, use_theme, W, H):
    slide, bodies, sizes = new_slide(prs, theme, use_theme, 'title-content', f"Question {question_num}", W, H)
    items = [question['text']] + [f"{chr(65 + j)}. {opt}" for j, opt in enumerate(question['options'])]
    w, h = sizes[0]
    size, _ = fit_font_size(items, w, h, max_pt=26, min_pt=14)
    set_text_frame(bodies[0].text_frame, items, theme, use_theme, size,
                   bold_labels=False, bold_first=True, bullets=False)
    slide.notes_slide.notes_text_frame.text = f"Correct Answer: {question['correct']}"
    return slide

def create_answer_key_slide(prs, questions, theme, use_theme, W, H):
    slide, bodies, sizes = new_slide(prs, theme, use_theme, 'title-content', "Answer Key", W, H)
    items = [f"Question {i + 1}: {q['correct']}" for i, q in enumerate(questions)]
    w, h = sizes[0]
    size, _ = fit_font_size(items, w, h, max_pt=26, min_pt=14)
    set_text_frame(bodies[0].text_frame, items, theme, use_theme, size, bold_labels=False, bullets=False)
    return slide

def add_content_slides(prs, info, theme, use_theme, W, H, is_first):
    title = info['title'] or "Untitled"
    content = info.get('content', [])
    kind = info.get('layout', 'title-content')
    notes = info.get('notes', '')

    if is_first:  # title slide
        slide, bodies, sizes = new_slide(prs, theme, use_theme, 'title', title, W, H)
        if bodies:
            sub = [short_subtitle(content[0])] if content else []
            if sub:
                w, h = sizes[0]
                size, _ = fit_font_size(sub, w, h, max_pt=24, min_pt=14)
                set_text_frame(bodies[0].text_frame, sub, theme, use_theme, size,
                               bold_labels=False, align=PP_ALIGN.CENTER, bullets=False)
            else:
                bodies[0]._element.getparent().remove(bodies[0]._element)  # no empty subtitle box
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
        return

    if kind == 'title-only' and not content:
        slide, _, _ = new_slide(prs, theme, use_theme, 'title-only', title, W, H)
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
        return

    if kind == 'section-header':
        slide, bodies, sizes = new_slide(prs, theme, use_theme, 'section-header', title, W, H)
        if bodies and content:
            items = content[:2]
            w, h = sizes[0]
            size, _ = fit_font_size(items, w, h, max_pt=22, min_pt=14)
            set_text_frame(bodies[0].text_frame, items, theme, use_theme, size,
                           align=PP_ALIGN.CENTER, bullets=False)
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
        return

    # two-column when it fits comfortably, otherwise single column split over several slides
    if kind == 'two-column' and len(content) >= 2:
        if use_theme:
            col_w, col_h = geometry('two-column', W, H)[1][0][2:4]
        else:
            col_w, col_h = template_body_size(prs, 'two-column')
        mid = math.ceil(len(content) / 2)
        left, right = content[:mid], content[mid:]
        size_l, ok_l = fit_font_size(left, col_w, col_h, min_pt=14)
        size_r, ok_r = fit_font_size(right, col_w, col_h, min_pt=14)
        two_bodies = len([ph for ph in find_layout(prs, 'two-column').placeholders
                          if ph.placeholder_format.idx != 0]) >= 2
        if ok_l and ok_r and two_bodies:
            slide, bodies, sizes = new_slide(prs, theme, use_theme, 'two-column', title, W, H)
            size = min(size_l, size_r)
            set_text_frame(bodies[0].text_frame, left, theme, use_theme, size)
            set_text_frame(bodies[1].text_frame, right, theme, use_theme, size)
            if notes:
                slide.notes_slide.notes_text_frame.text = notes
            return
        kind = 'title-content'

    if use_theme:
        bw, bh = geometry('title-content', W, H)[1][0][2:4]
    else:
        bw, bh = template_body_size(prs, 'title-content')
    chunks = chunk_for_fit(content, bw, bh) if content else [[]]
    # one font size for every part of a split slide, so the parts look consistent
    common_size = min((fit_font_size(c, bw, bh, min_pt=12)[0] for c in chunks if c), default=20)
    for i, chunk in enumerate(chunks):
        t = title if i == 0 else f"{title} (cont.)"
        slide, bodies, sizes = new_slide(prs, theme, use_theme, 'title-content', t, W, H)
        if bodies and chunk:
            set_text_frame(bodies[0].text_frame, chunk, theme, use_theme, common_size)
        if notes and i == 0:
            slide.notes_slide.notes_text_frame.text = notes

# ---------------------------------------------------------------------------
# Settings
# ---------------------------------------------------------------------------
KNOWLEDGE_CHECK_QUESTIONS = 10        # the Knowledge Check is exactly this many question slides
INCLUDE_KNOWLEDGE_CHECK_DIVIDER = False
INCLUDE_ANSWER_KEY_SLIDE = False      # correct answers are placed in each question's speaker notes
PEXELS_KEY = next((os.getenv(k) for k in ("PEXELS_API_KEY", "PEXELS_KEY", "PEXELS") if os.getenv(k)), None)

BAND_H = 1.75                         # height of the title banner on content slides (inches)
FONT_WIDTH = {"calibri": 0.45, "georgia": 0.52, "cambria": 0.50, "trebuchet ms": 0.50, "consolas": 0.55,
              "arial": 0.50, "segoe ui": 0.50, "verdana": 0.58, "courier new": 0.60}
WHITE = RGBColor(255, 255, 255)

def font_char_w(name):
    return FONT_WIDTH.get((name or "").lower(), 0.5)

# ---------------------------------------------------------------------------
# Colour and shape helpers
# ---------------------------------------------------------------------------
def luminance(c):
    return 0.299 * c[0] + 0.587 * c[1] + 0.114 * c[2]

def blend(a, b, t):
    return RGBColor(*[int(round(a[i] * (1 - t) + b[i] * t)) for i in range(3)])

def palette(theme):
    bg, txt, acc = theme["background"], theme["text_color"], theme["accent"]
    dark = luminance(bg) < 140
    return {
        "bg": bg, "text": txt, "title": theme["title_color"], "accent": acc, "dark": dark,
        "banner": blend(acc, (0, 0, 0), 0.35),
        "surface": blend(bg, (255, 255, 255), 0.08) if dark else blend(bg, (0, 0, 0), 0.05),
        "line": blend(bg, txt, 0.22),
        "muted": blend(txt, bg, 0.45),
    }

def add_rect(slide, x, y, w, h, fill, shape=MSO_SHAPE.RECTANGLE, line=None, radius=None):
    shp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line
        shp.line.width = Pt(1)
    shp.shadow.inherit = False
    if radius is not None and shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        shp.adjustments[0] = radius
    return shp

def add_overlay(slide, x, y, w, h, rgb, alpha_pct):
    """Semi-transparent rectangle (used to darken photos so white text stays readable)."""
    shp = add_rect(slide, x, y, w, h, RGBColor(*rgb))
    clr = shp._element.spPr.find(qn('a:solidFill'))[0]
    clr.append(clr.makeelement(qn('a:alpha'), {'val': str(int(alpha_pct * 1000))}))
    return shp

def add_cover_picture(slide, img_bytes, x, y, w, h, alt=""):
    """Place a picture so that it fills the box (cropping the overflow instead of stretching)."""
    iw, ih = Image.open(io.BytesIO(img_bytes)).size
    pic = slide.shapes.add_picture(io.BytesIO(img_bytes), Inches(x), Inches(y), Inches(w), Inches(h))
    target, src = w / h, iw / ih
    if src > target:
        c = (1 - target / src) / 2
        pic.crop_left = pic.crop_right = c
    else:
        c = (1 - src / target) / 2
        pic.crop_top = pic.crop_bottom = c
    try:
        pic._element.nvPicPr.cNvPr.set('descr', alt or "Illustration")
    except Exception:
        pass
    return pic

def add_textbox(slide, x, y, w, h, anchor=None, margin=0.05):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(margin)
    tf.margin_top = tf.margin_bottom = Inches(0.03)
    if anchor is not None:
        tf.vertical_anchor = anchor
    return tb

def bring_to_front(shape):
    el = shape._element
    parent = el.getparent()
    parent.remove(el)
    parent.append(el)

def add_bullet(p, color, char="\u2022"):
    pPr = p._p.get_or_add_pPr()
    pPr.set('marL', str(int(Inches(0.32))))
    pPr.set('indent', str(-int(Inches(0.32))))
    ns = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
    buClr = pPr.makeelement(ns + 'buClr', {})
    buClr.append(buClr.makeelement(ns + 'srgbClr', {'val': str(color)}))
    pPr.append(buClr)
    pPr.append(pPr.makeelement(ns + 'buFont', {'typeface': 'Arial'}))
    pPr.append(pPr.makeelement(ns + 'buChar', {'char': char}))

def style_font(font, name, size, color, bold=None):
    if name:
        font.name = name
    font.size = Pt(size)
    font.color.rgb = color
    if bold is not None:
        font.bold = bold

def set_bullets(tf, items, theme, pal, size, bullet=True, align=PP_ALIGN.LEFT,
                text_color=None, label_color=None, space_after=7):
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    font = theme.get("text_font")
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space_after)
        label, rest = split_label(item)
        if label:
            r1 = p.add_run()
            r1.text = label + ": "
            style_font(r1.font, font, size, label_color or pal["accent"], bold=True)
            r2 = p.add_run()
            r2.text = rest
            style_font(r2.font, font, size, text_color or pal["text"])
        else:
            r = p.add_run()
            r.text = item
            style_font(r.font, font, size, text_color or pal["text"])
        if bullet:
            add_bullet(p, pal["accent"])
        else:
            no_bullet(p)

def add_plain_text(tf, text, theme, color, size, bold=False, align=PP_ALIGN.LEFT):
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    style_font(r.font, theme.get("text_font"), size, color, bold=bold)

def place_title(slide, text, theme, color, x, y, w, h, align=PP_ALIGN.LEFT, max_pt=38, min_pt=22):
    t = slide.shapes.title
    set_geom(t, x, y, w, h)
    tf = t.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.05)
    size, _ = fit_font_size([text], w, h, max_pt=max_pt, min_pt=min_pt, pad_w=0.3,
                            char_w=font_char_w(theme.get("title_font")) * 1.08)
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    style_font(r.font, theme.get("title_font"), size, color, bold=True)
    return t

# ---------------------------------------------------------------------------
# Images (Pexels). Everything here fails soft: no key / no network = no images.
# ---------------------------------------------------------------------------
_STOP = {"a", "an", "the", "of", "in", "on", "for", "to", "and", "with", "how", "what", "is", "are", "at", "by", "using"}
_GENERIC = _STOP | {"introduction", "overview", "key", "concepts", "concept", "detailed", "analysis", "case", "studies",
                    "study", "applications", "application", "challenges", "barriers", "adoption", "future", "trends",
                    "conclusion", "modern", "successful", "implementations", "worldwide", "next", "horizon",
                    "real-world", "sector", "understanding", "role", "impact", "benefits", "knowledge", "check"}

def _words(text, drop):
    out, seen = [], set()
    for w in re.findall(r"[A-Za-z][A-Za-z\-]+", text):
        if w.lower() not in drop and w.lower() not in seen:
            seen.add(w.lower())
            out.append(w)
    return out

def image_query(topic, title):
    topic_core = _words(topic, _STOP)[:3]
    title_words = [w for w in _words(title.split(":")[-1], _GENERIC) if w.lower() not in {t.lower() for t in topic_core}]
    return " ".join(topic_core + title_words[:2]).strip() or topic

def _pexels_candidates(query):
    r = requests.get("https://api.pexels.com/v1/search",
                     headers={"Authorization": PEXELS_KEY, "User-Agent": "Mozilla/5.0"},
                     params={"query": query, "per_page": 12, "orientation": "landscape"}, timeout=10)
    r.raise_for_status()
    out = []
    for ph in r.json().get("photos", []):
        src = ph.get("src", {})
        url = src.get("large2x") or src.get("large") or src.get("original")
        if url:
            out.append((ph["id"], url, ph.get("photographer", "")))
    return out

def _safe_candidates(query, fallback):
    for q in (query, fallback):
        try:
            c = _pexels_candidates(q)
            if c:
                return c
        except Exception:
            continue
    return []

def _download_image(url):
    try:
        r = requests.get(url, timeout=20, headers={"User-Agent": "Mozilla/5.0"})
        if r.status_code != 200 or len(r.content) < 2000:
            return None
        im = Image.open(io.BytesIO(r.content)).convert("RGB")
        if im.width > 1600:
            im = im.resize((1600, int(im.height * 1600 / im.width)))
        buf = io.BytesIO()
        im.save(buf, "JPEG", quality=85)
        return buf.getvalue()
    except Exception:
        return None

def fetch_images_for_slides(slides_data, topic):
    """Returns {slide_index: {'bytes': jpeg_bytes, 'credit': photographer}}. Every slide gets a different photo."""
    if not PEXELS_KEY:
        return {}
    topic_core = " ".join(_words(topic, _STOP)[:3]) or topic
    jobs = {}
    for idx, info in enumerate(slides_data):
        query = topic_core if idx == 0 else image_query(topic, info.get("title", ""))
        jobs[idx] = (query, topic_core)
    with ThreadPoolExecutor(max_workers=6) as ex:
        futures = {idx: ex.submit(_safe_candidates, q, fq) for idx, (q, fq) in jobs.items()}
        candidates = {idx: f.result() for idx, f in futures.items()}
    used, chosen = set(), {}
    for idx in sorted(candidates):
        for pid, url, who in candidates[idx]:
            if pid not in used:
                used.add(pid)
                chosen[idx] = (url, who)
                break
    with ThreadPoolExecutor(max_workers=6) as ex:
        downloads = {idx: ex.submit(_download_image, url) for idx, (url, who) in chosen.items()}
        results = {}
        for idx, f in downloads.items():
            data = f.result()
            if data:
                results[idx] = {"bytes": data, "credit": chosen[idx][1]}
    return results

# ---------------------------------------------------------------------------
# Designed slides (built-in themes)
# ---------------------------------------------------------------------------
def d_new_slide(prs, pal):
    slide = prs.slides.add_slide(find_layout(prs, 'title-only'))
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = pal["bg"]
    return slide

def add_credit(slide, image, pal, theme, W, H):
    if image and image.get("credit"):
        tb = add_textbox(slide, 0.8, H - 0.55, 7.0, 0.3)
        add_plain_text(tb.text_frame, f"Photo: {image['credit']} / Pexels", theme, pal["muted"], 10)

def d_banner(slide, theme, pal, title, image, W):
    if image:
        add_cover_picture(slide, image["bytes"], 0, 0, W, BAND_H, "Banner photo")
        add_overlay(slide, 0, 0, W, BAND_H, (0, 0, 0), 55)
    else:
        add_rect(slide, 0, 0, W, BAND_H, pal["banner"])
    add_rect(slide, 0, BAND_H, W, 0.08, pal["accent"])
    t = place_title(slide, title, theme, WHITE, 0.8, 0.2, W - 1.6, BAND_H - 0.4, max_pt=36, min_pt=22)
    bring_to_front(t)

def d_title_slide(prs, theme, pal, info, image, W, H):
    s = d_new_slide(prs, pal)
    sub = short_subtitle(info["content"][0]) if info.get("content") else ""
    if image:
        px = W * 0.5
        add_cover_picture(s, image["bytes"], px, 0, W - px, H, "Cover photo")
        add_rect(s, px - 0.12, 0, 0.12, H, pal["accent"])
        text_w = px - 0.8 - 0.5
    else:
        add_rect(s, 8.3, -1.2, 7.2, 7.2, blend(pal["bg"], pal["accent"], 0.30), MSO_SHAPE.OVAL)
        add_rect(s, 10.2, 3.7, 4.6, 4.6, blend(pal["bg"], pal["accent"], 0.55), MSO_SHAPE.OVAL)
        text_w = 7.4
    add_rect(s, 0.8, 1.85, 1.2, 0.09, pal["accent"])
    t = place_title(s, info["title"], theme, pal["title"], 0.8, 2.05, text_w, 2.6, max_pt=44, min_pt=26)
    if sub:
        tb = add_textbox(s, 0.8, 4.85, text_w, 1.6)
        size, _ = fit_font_size([sub], text_w, 1.6, max_pt=22, min_pt=14, pad_w=0.2,
                                char_w=font_char_w(theme.get("text_font")))
        set_bullets(tb.text_frame, [sub], theme, pal, size, bullet=False)
    bring_to_front(t)
    if info.get("notes"):
        s.notes_slide.notes_text_frame.text = info["notes"]
    add_credit(s, image, pal, theme, W, H) if not image else None

def d_section_slide(prs, theme, pal, info, image, W, H):
    s = d_new_slide(prs, pal)
    if image:
        add_cover_picture(s, image["bytes"], 0, 0, W, H, "Background photo")
        add_overlay(s, 0, 0, W, H, (0, 0, 0), 58)
    else:
        add_rect(s, 0, 0, W, H, pal["banner"])
    add_rect(s, 1.2, 2.3, 1.2, 0.09, pal["accent"])
    t = place_title(s, info["title"], theme, WHITE, 1.2, 2.5, W - 2.4, 1.7, max_pt=44, min_pt=26)
    items = info.get("content", [])[:2]
    if items:
        tb = add_textbox(s, 1.2, 4.35, W - 2.4, 1.8)
        size, _ = fit_font_size(items, W - 2.4, 1.8, max_pt=22, min_pt=14, pad_w=0.2,
                                char_w=font_char_w(theme.get("text_font")))
        set_bullets(tb.text_frame, items, theme, pal, size, bullet=False,
                    text_color=RGBColor(235, 235, 235), label_color=WHITE)
    bring_to_front(t)
    if info.get("notes"):
        s.notes_slide.notes_text_frame.text = info["notes"]

def d_content_slides(prs, theme, pal, info, image, W, H):
    title, content = info["title"] or "Untitled", info.get("content", [])
    bx, by = 0.8, BAND_H + 0.4
    bw, bh = W - 1.6, H - by - 0.75
    cw = font_char_w(theme.get("text_font"))
    chunks = chunk_for_fit(content, bw, bh, min_pt=13, char_w=cw, pad_w=0.55) if content else [[]]
    common = min((fit_font_size(c, bw, bh, min_pt=12, char_w=cw, pad_w=0.55)[0] for c in chunks if c), default=20)
    for i, chunk in enumerate(chunks):
        s = d_new_slide(prs, pal)
        d_banner(s, theme, pal, title if i == 0 else f"{title} (cont.)", image, W)
        if chunk:
            tb = add_textbox(s, bx, by, bw, bh)
            set_bullets(tb.text_frame, chunk, theme, pal, common)
        add_credit(s, image, pal, theme, W, H)
        notes = info.get("notes", "") + (f"\nPhoto: {image['credit']} / Pexels" if image and image.get("credit") else "")
        if notes.strip() and i == 0:
            s.notes_slide.notes_text_frame.text = notes.strip()

def d_two_col_slide(prs, theme, pal, info, image, W, H):
    """Two cards side by side; returns False if the text does not fit comfortably (caller falls back)."""
    content = info.get("content", [])
    if len(content) < 2:
        return False
    mid = math.ceil(len(content) / 2)
    left, right = content[:mid], content[mid:]
    gap, top = 0.35, BAND_H + 0.4
    card_w, card_h = (W - 1.6 - gap) / 2, H - top - 0.75
    inner_w, inner_h = card_w - 0.5, card_h - 0.45
    cw = font_char_w(theme.get("text_font"))
    sl, ok_l = fit_font_size(left, inner_w, inner_h, max_pt=24, min_pt=14, pad_w=0.55, char_w=cw)
    sr, ok_r = fit_font_size(right, inner_w, inner_h, max_pt=24, min_pt=14, pad_w=0.55, char_w=cw)
    if not (ok_l and ok_r):
        return False
    s = d_new_slide(prs, pal)
    d_banner(s, theme, pal, info["title"], image, W)
    size = min(sl, sr)
    for k, items in enumerate((left, right)):
        x = 0.8 + k * (card_w + gap)
        add_rect(s, x, top, card_w, card_h, pal["surface"], MSO_SHAPE.ROUNDED_RECTANGLE,
                 line=pal["line"], radius=0.03)
        add_rect(s, x + 0.25, top, card_w - 0.5, 0.08, pal["accent"])
        tb = add_textbox(s, x + 0.25, top + 0.3, inner_w, inner_h)
        set_bullets(tb.text_frame, items, theme, pal, size)
    add_credit(s, image, pal, theme, W, H)
    notes = info.get("notes", "") + (f"\nPhoto: {image['credit']} / Pexels" if image and image.get("credit") else "")
    if notes.strip():
        s.notes_slide.notes_text_frame.text = notes.strip()
    return True

def d_question_slide(prs, theme, pal, q, n, total, W, H):
    s = d_new_slide(prs, pal)
    add_rect(s, 0, 0, W, 1.15, pal["banner"])
    add_rect(s, 0, 1.15, W, 0.08, pal["accent"])
    t = place_title(s, f"Question {n}", theme, WHITE, 0.8, 0.1, 8.0, 0.95, max_pt=32, min_pt=24)
    pill = add_textbox(s, W - 3.2, 0.3, 2.4, 0.55, anchor=MSO_ANCHOR.MIDDLE)
    add_plain_text(pill.text_frame, f"{n} / {total}", theme, WHITE, 18, bold=True, align=PP_ALIGN.RIGHT)
    bring_to_front(t)

    cw = font_char_w(theme.get("text_font"))
    add_rect(s, 0.8, 1.6, W - 1.6, 1.55, pal["surface"], MSO_SHAPE.ROUNDED_RECTANGLE, line=pal["line"], radius=0.08)
    qb = add_textbox(s, 1.05, 1.68, W - 2.1, 1.39, anchor=MSO_ANCHOR.MIDDLE)
    qsize, _ = fit_font_size([q["text"]], W - 2.1, 1.39, max_pt=30, min_pt=16, pad_w=0.2, char_w=cw * 1.05)
    add_plain_text(qb.text_frame, q["text"], theme, pal["text"], qsize, bold=True)

    options = q.get("options", [])[:4]
    card_w, card_h, gap = (W - 1.6 - 0.3) / 2, 1.4, 0.25
    opt_size = min((fit_font_size([o], card_w - 1.4, card_h - 0.16, max_pt=22, min_pt=13, pad_w=0.2, char_w=cw)[0]
                    for o in options), default=18)  # same size for all four options
    for j, opt in enumerate(options):
        x = 0.8 + (j % 2) * (card_w + 0.3)
        y = 3.4 + (j // 2) * (card_h + gap)
        add_rect(s, x, y, card_w, card_h, pal["surface"], MSO_SHAPE.ROUNDED_RECTANGLE, line=pal["line"], radius=0.1)
        circ = add_rect(s, x + 0.25, y + (card_h - 0.72) / 2, 0.72, 0.72, pal["accent"], MSO_SHAPE.OVAL)
        ctf = circ.text_frame
        ctf.margin_left = ctf.margin_right = ctf.margin_top = ctf.margin_bottom = 0
        ctf.vertical_anchor = MSO_ANCHOR.MIDDLE
        add_plain_text(ctf, chr(65 + j), theme, WHITE, 22, bold=True, align=PP_ALIGN.CENTER)
        ow, oh = card_w - 1.4, card_h - 0.16
        ob = add_textbox(s, x + 1.15, y + 0.08, ow, oh, anchor=MSO_ANCHOR.MIDDLE)
        add_plain_text(ob.text_frame, opt, theme, pal["text"], opt_size)

    correct = (q.get("correct") or "").upper()
    idx = ord(correct) - 65 if len(correct) == 1 else -1
    answer_text = options[idx] if 0 <= idx < len(options) else ""
    s.notes_slide.notes_text_frame.text = f"Correct answer: {correct}. {answer_text}".strip()
    return s

def add_slide_numbers(prs, theme, pal, kinds, W, H):
    total = len(prs.slides)
    for i, slide in enumerate(prs.slides):
        if kinds.get(i) != "content":
            continue
        tb = add_textbox(slide, W - 1.8, H - 0.55, 1.0, 0.3)
        add_plain_text(tb.text_frame, f"{i + 1} / {total}", theme, pal["muted"], 11, align=PP_ALIGN.RIGHT)

def create_detailed_pptx(slides_data, questions, theme, branding_options=None, images=None, topic=""):
    """Built-in themes get the designed look (banners, photos, cards). An uploaded template keeps its own look."""
    images = images or {}
    questions = list(questions or [])[:KNOWLEDGE_CHECK_QUESTIONS]
    has_template = "template_path" in theme and os.path.exists(theme["template_path"])

    if has_template:
        prs = Presentation(theme["template_path"])
        drop_existing_slides(prs)
        W, H = prs.slide_width / 914400, prs.slide_height / 914400
        for idx, slide_info in enumerate(slides_data):
            add_content_slides(prs, slide_info, theme, False, W, H, is_first=(idx == 0))
        if questions:
            if INCLUDE_KNOWLEDGE_CHECK_DIVIDER:
                section, bodies, sizes = new_slide(prs, theme, False, 'section-header', "Knowledge Check", W, H)
                for b in bodies:
                    b._element.getparent().remove(b._element)
            for i, question in enumerate(questions, 1):
                create_question_slide(prs, question, i, theme, False, W, H)
            if INCLUDE_ANSWER_KEY_SLIDE:
                create_answer_key_slide(prs, questions, theme, False, W, H)
    else:
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        W, H = 13.333, 7.5
        pal = palette(theme)
        kinds = {}
        for idx, info in enumerate(slides_data):
            start = len(prs.slides)
            img = images.get(idx)
            layout = info.get("layout", "title-content")
            if idx == 0:
                d_title_slide(prs, theme, pal, info, img, W, H)
                kind = "title"
            elif layout == "section-header":
                d_section_slide(prs, theme, pal, info, img, W, H)
                kind = "section"
            else:
                done = layout == "two-column" and d_two_col_slide(prs, theme, pal, info, img, W, H)
                if not done:
                    d_content_slides(prs, theme, pal, info, img, W, H)
                kind = "content"
            for k in range(start, len(prs.slides)):
                kinds[k] = kind
        if questions:
            if INCLUDE_KNOWLEDGE_CHECK_DIVIDER:
                start = len(prs.slides)
                d_section_slide(prs, theme, pal, {"title": "Knowledge Check", "content": []}, None, W, H)
                kinds[start] = "section"
            for i, question in enumerate(questions, 1):
                start = len(prs.slides)
                d_question_slide(prs, theme, pal, question, i, len(questions), W, H)
                kinds[start] = "question"
        add_slide_numbers(prs, theme, pal, kinds, W, H)

    pptx_io = io.BytesIO()
    prs.save(pptx_io)
    pptx_io.seek(0)
    if has_template:
        try:
            os.unlink(theme["template_path"])
        except OSError:
            pass
    return pptx_io

def main():
    st.set_page_config(page_title="Advanced PPTX Generator", layout="wide")
    
    st.title("Advanced PowerPoint Generator")
    st.markdown("Create professional presentations with AI")
    
    # Initialize session state for custom themes if not exists
    if 'custom_themes' not in st.session_state:
        st.session_state.custom_themes = {}
    
    # Combine default and custom themes
    ALL_THEMES = {**DEFAULT_THEMES, **st.session_state.custom_themes}
    col1, col2 = st.columns([3, 1])
    
    with col1:
        topic = st.text_input("Presentation Topic:", 
                            placeholder="Enter your topic (e.g., 'AI in Healthcare')")
        
        with st.expander("Advanced Options"):
            slide_count = st.slider("Number of Slides:", 5, 20, 10)
            use_images = st.checkbox("Add photos from Pexels", value=bool(PEXELS_KEY),
                                     help="Needs a PEXELS_API_KEY secret. Built-in themes only.")
            
            # Theme selection with example-based option
            theme_option = st.radio("Theme Selection Method:", 
                                  ["Predefined Theme", "Custom Theme", "Example-Based Theme"])
            
            theme = DEFAULT_THEMES["Professional Blue"]  # Default theme
            uploaded_file = None

            if theme_option == "Predefined Theme":
                theme_name = st.selectbox("Select Theme:", list(DEFAULT_THEMES.keys()))
                theme = DEFAULT_THEMES[theme_name]
            elif theme_option == "Custom Theme":
                theme_name = st.selectbox("Select Custom Theme:", 
                                        ["Create New..."] + list(st.session_state.custom_themes.keys()))
                
                if theme_name == "Create New...":
                    with st.form("custom_theme_form"):
                        new_theme_name = st.text_input("Theme Name")
                        bg_color = st.color_picker("Background Color", "#0C2340")
                        title_color = st.color_picker("Title Color", "#FFFFFF")
                        text_color = st.color_picker("Text Color", "#C8C8C8")
                        accent_color = st.color_picker("Accent Color", "#0070C0")
                        title_font = st.text_input("Title Font", "Calibri")
                        text_font = st.text_input("Text Font", "Calibri")
                        
                        if st.form_submit_button("Save Custom Theme"):
                            if new_theme_name:
                                st.session_state.custom_themes[new_theme_name] = {
                                    "background": hex_to_rgb(bg_color),
                                    "title_color": hex_to_rgb(title_color),
                                    "text_color": hex_to_rgb(text_color),
                                    "accent": hex_to_rgb(accent_color),
                                    "title_font": title_font,
                                    "text_font": text_font
                                }
                                st.success(f"Theme '{new_theme_name}' saved successfully!")
                            else:
                                st.warning("Please enter a theme name")
                elif theme_name in st.session_state.custom_themes:
                    theme = st.session_state.custom_themes[theme_name]
            else:  # Example-Based Theme
                uploaded_file = st.file_uploader("Upload PowerPoint Template", type=["pptx"])
                if uploaded_file:
                    with st.spinner("Extracting theme from template..."):
                        theme = extract_theme_from_pptx(uploaded_file)
                        st.success("Theme extracted from template!")
                else:
                    st.info("Please upload a PowerPoint file to extract its theme")
    
    with col2:
        st.markdown("### Instructions")
        st.markdown("1. Enter your presentation topic")
        st.markdown("2. Select slide count and theme")
        st.markdown("3. Click 'Generate Presentation'")
        st.markdown("4. Download your PowerPoint file")
    
    if st.button("Generate Presentation", type="primary", key="generate_btn"):
        if not topic:
            st.warning("Please enter a topic first!")
        elif theme_option == "Example-Based Theme" and not uploaded_file:
            st.warning("Please upload a PowerPoint template file first")
        else:
            with st.spinner(f"Creating {slide_count}-slide presentation about '{topic}'..."):
                try:
                    slide_text = generate_slide_content(topic, slide_count)
                    slides_data, questionnaire, answer_key = parse_slide_content(slide_text)

                    with st.expander("Raw model output (for debugging)"):
                        st.code(slide_text)

                    empty = sum(1 for s in slides_data[1:] if not s.get('content'))
                    if not slides_data:
                        st.error("The model reply could not be parsed into slides. See the raw output above.")
                        st.stop()
                    if empty > 0:
                        st.warning(f"{empty} slide(s) have no bullet content after parsing. See the raw output above.")
                    
                    # Show slide overview with detailed content
                    with st.expander("Slide Overview (Detailed)"):
                        for i, slide in enumerate(slides_data, 1):
                            st.subheader(f"Slide {i}: {slide['title']}")
                            st.markdown("**Content:**")
                            for point in slide.get('content', []):
                                st.markdown(f"- {point}")
                            if slide.get('notes'):
                                st.markdown(f"**Notes:** {slide['notes']}")
                            st.markdown("---")
                        
                        if questionnaire:
                            st.subheader("Questionnaire")
                            for i, q in enumerate(questionnaire, 1):
                                st.subheader(f"Question {i}")
                                st.markdown(f"**{q['text']}**")
                                for j, opt in enumerate(q['options']):
                                    st.markdown(f"{chr(65+j)}. {opt}")
                                st.markdown(f"*Correct: {q['correct']}*")
                                st.markdown("---")
                            
                            if answer_key:
                                st.subheader("Answer Key")
                                for i, ans in enumerate(answer_key, 1):
                                    st.markdown(f"{i}. {ans}")
                    
                    if len(questionnaire) < KNOWLEDGE_CHECK_QUESTIONS:
                        st.warning(f"The model returned {len(questionnaire)} quiz questions instead of "
                                   f"{KNOWLEDGE_CHECK_QUESTIONS}. Generate again for a full Knowledge Check.")

                    images = {}
                    if use_images and PEXELS_KEY and "template_path" not in theme:
                        with st.spinner("Finding photos..."):
                            images = fetch_images_for_slides(slides_data, topic)
                        if not images:
                            st.info("No photos could be fetched, so the deck uses colour banners instead.")
                    elif use_images and not PEXELS_KEY:
                        st.info("Add a PEXELS_API_KEY secret to enable photos.")

                    pptx_file = create_detailed_pptx(slides_data, questionnaire, theme, images=images, topic=topic)
                    
                    st.success("Presentation generated successfully!")
                    
                    st.download_button(
                        label="Download PowerPoint",
                        data=pptx_file,
                        file_name=f"{topic.replace(' ', '_')}_presentation.pptx",
                        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                    )
                    
                except Exception as e:
                    st.error(f"An error occurred: {str(e)}")

if __name__ == "__main__":
    main()
