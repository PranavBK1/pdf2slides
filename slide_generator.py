from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_PARAGRAPH_ALIGNMENT
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from PIL import Image, ImageDraw
import os
import re


def generate_enhanced_pptx(slide_contents, out_path, title="Lecture", subtitle="Auto-generated"):
    meta = {"title": title, "author": subtitle, "department": "", "date": "", "location": ""}
    return generate_demo_style_pptx(slide_contents, out_path, meta)


def slides_to_images_enhanced(slide_contents, out_dir, size=(1280, 720)):
    if not os.path.exists(out_dir):
        os.makedirs(out_dir, exist_ok=True)
    return []


def add_cover_slide(prs, title, author, department, date, location):
    layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(layout)
    slide.shapes.title.text = title or "Untitled"
    subtitle_text = "\n".join([t for t in [author, department, date, location] if t])
    if len(slide.placeholders) > 1:
        slide.placeholders[1].text = subtitle_text

    # Set fixed background color (light blue)
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor(220, 235, 250)

    # Add border (dark blue)
    border_color = RGBColor(30, 60, 150)
    border_thickness = Pt(6)
    slide_width = prs.slide_width
    slide_height = prs.slide_height
    # Top border
    slide.shapes.add_shape(1, 0, 0, slide_width, border_thickness).fill.solid()
    slide.shapes[-1].fill.fore_color.rgb = border_color
    # Bottom border
    slide.shapes.add_shape(1, 0, slide_height - border_thickness, slide_width, border_thickness).fill.solid()
    slide.shapes[-1].fill.fore_color.rgb = border_color
    # Left border
    slide.shapes.add_shape(1, 0, 0, border_thickness, slide_height).fill.solid()
    slide.shapes[-1].fill.fore_color.rgb = border_color
    # Right border
    slide.shapes.add_shape(1, slide_width - border_thickness, 0, border_thickness, slide_height).fill.solid()
    slide.shapes[-1].fill.fore_color.rgb = border_color

    return slide


def _one_line(title: str) -> str:
    title = " ".join((title or "").strip().split())
    title = re.sub(r"[\s\-–—,:;]+$", "", title)
    return title if len(title) <= 80 else (title[:77] + "...")


def _filter_points(points, heading):
    import string
    out = []
    # Normalize heading: lowercase, strip, remove punctuation
    h = (heading or "").strip().lower().translate(str.maketrans('', '', string.punctuation))
    for p in points or []:
        if not p or p.isdigit():
            continue
        # Normalize point: lowercase, strip, remove punctuation
        p_norm = p.strip().lower().translate(str.maketrans('', '', string.punctuation))
        if p_norm == h:
            continue
        out.append(p.strip())
    return out


def add_bullet_slide(prs, section_title, points):
    bullet_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(bullet_layout)
    slide.shapes.title.text = _one_line(section_title) or "Slide"

    # Set fixed background color (light blue)
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor(220, 235, 250)

    # Add border (dark blue)
    border_color = RGBColor(30, 60, 150)
    border_thickness = Pt(6)
    slide_width = prs.slide_width
    slide_height = prs.slide_height
    # Top border
    slide.shapes.add_shape(1, 0, 0, slide_width, border_thickness).fill.solid()
    slide.shapes[-1].fill.fore_color.rgb = border_color
    # Bottom border
    slide.shapes.add_shape(1, 0, slide_height - border_thickness, slide_width, border_thickness).fill.solid()
    slide.shapes[-1].fill.fore_color.rgb = border_color
    # Left border
    slide.shapes.add_shape(1, 0, 0, border_thickness, slide_height).fill.solid()
    slide.shapes[-1].fill.fore_color.rgb = border_color
    # Right border
    slide.shapes.add_shape(1, slide_width - border_thickness, 0, border_thickness, slide_height).fill.solid()
    slide.shapes[-1].fill.fore_color.rgb = border_color

    body_shape = slide.shapes.placeholders[1]
    tf = body_shape.text_frame
    tf.clear()

    for point in points[:3]:  # max 3 per slide
        p = tf.add_paragraph()
        p.text = point
        p.level = 0
        p.font.size = Pt(18)
        p.font.name = "Calibri"

    return slide


def add_notes_slide(prs, notes, color=RGBColor(199, 0, 0)):
    layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(layout)
    slide.shapes.title.text = "Additional Notes"

    body_shape = slide.shapes.placeholders[1]
    tf = body_shape.text_frame
    tf.clear()

    for note in notes or []:
        p = tf.add_paragraph()
        p.text = str(note)
        p.font.size = Pt(16)
        p.font.color.rgb = color

    return slide


def add_table_slide(prs, title, table_data):
    if not table_data or not table_data[0]:
        return None
    layout = prs.slide_layouts[5]
    slide = prs.slides.add_slide(layout)
    slide.shapes.title.text = _one_line(title or "Table")

    rows, cols = len(table_data), len(table_data[0])
    left, top, width, height = Inches(0.8), Inches(1.8), Inches(8.4), Inches(4.0)
    table = slide.shapes.add_table(rows, cols, left, top, width, height).table

    for r, row in enumerate(table_data):
        for c, val in enumerate(row):
            table.cell(r, c).text = "" if val is None else str(val)
    return slide


def add_chart_slide(prs, title, categories, values):
    layout = prs.slide_layouts[5]
    slide = prs.slides.add_slide(layout)
    slide.shapes.title.text = _one_line(title or "Chart")

    chart_data = CategoryChartData()
    chart_data.categories = list(categories or [])
    chart_data.add_series("Series 1", list(values or []))

    x, y, cx, cy = Inches(1.2), Inches(1.8), Inches(7.5), Inches(4.2)
    chart = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, x, y, cx, cy, chart_data).chart
    chart.chart_title.text_frame.text = _one_line(title or "Chart")
    return slide


def add_diagram_slide(prs, title, images):
    layout = prs.slide_layouts[5]
    slide = prs.slides.add_slide(layout)
    slide.shapes.title.text = _one_line(title or "Diagram")

    if images:
        for i, img_path in enumerate(images):
            if isinstance(img_path, str) and os.path.exists(img_path):
                left = Inches(2)
                top = Inches(2) + Inches(i) * 2.5
                width = Inches(3)
                slide.shapes.add_picture(img_path, left, top, width=width)
    else:
        placeholder_path = "auto_diagram.png"
        generate_auto_diagram(placeholder_path)
        left = Inches(2)
        top = Inches(2)
        width = Inches(3)
        slide.shapes.add_picture(placeholder_path, left, top, width=width)
    return slide


def generate_auto_diagram(img_path):
    img = Image.new("RGB", (400, 300), color=(235, 245, 255))
    d = ImageDraw.Draw(img)
    d.rectangle([70, 60, 320, 220], outline="blue", width=5)
    d.line([70, 160, 320, 160], fill="red", width=3)
    d.text((100, 100), "Auto-generated Diagram", fill=(10, 20, 60))
    img.save(img_path)


def add_header_footer(slide, header, footer):
    # Keep only header (footer removed to reduce clutter)
    try:
        prs = slide.part.presentation
        slide_width, slide_height = prs.slide_width, prs.slide_height
    except Exception:
        slide_width, slide_height = Inches(10), Inches(7.5)

    header_box = slide.shapes.add_textbox(Inches(0.1), Inches(0.05), slide_width - Inches(0.2), Inches(0.5))
    header_frame = header_box.text_frame
    header_frame.text = header or ""
    header_frame.paragraphs[0].alignment = PP_PARAGRAPH_ALIGNMENT.CENTER
    header_frame.paragraphs[0].font.size = Pt(14)
    header_frame.paragraphs[0].font.bold = True
    header_frame.paragraphs[0].font.name = "Calibri"


def _chunk(seq, n):
    for i in range(0, len(seq), n):
        yield seq[i:i + n]


def generate_demo_style_pptx(slide_contents, out_path, meta):
    prs = Presentation()
    add_cover_slide(
        prs,
        meta.get("title", "Presentation Title"),
        meta.get("author", "Author"),
        meta.get("department", ""),
        meta.get("date", ""),
        meta.get("location", ""),
    )

    def extract_important_word(points, used_titles):
        # Use first non-stopword, unique per section
        import string
        stopwords = set([
            'the','is','in','at','of','a','an','and','to','for','by','with','on','as','from','that','this','it','be','or','are','has','have','was','were','but','can','will','not','do','does','did','so','if','then','than','which','who','whom','whose','what','when','where','why','how','all','any','some','such','no','nor','too','very','just','into','out','up','down','over','under','again','further','once','here','there','about','above','below','between','after','before','more','most','less','least','own','same','other','another','each','few','both','many','much','every','either','neither','one','two','three','first','second','third'
        ])
        for pt in points:
            for w in pt.split():
                w_clean = w.strip(string.punctuation).capitalize()
                if w_clean.lower() not in stopwords and w_clean not in used_titles and w_clean:
                    used_titles.add(w_clean)
                    return w_clean
        # fallback: first word of first point not used
        for pt in points:
            for w in pt.split():
                w_clean = w.strip(string.punctuation).capitalize()
                if w_clean and w_clean not in used_titles:
                    used_titles.add(w_clean)
                    return w_clean
        return "Slide"

    for section in slide_contents or []:
        title = _one_line(section.get("title", "Section"))
        summary_points = _filter_points(
            [s.strip() for s in section.get("summary", "").replace("\n", " ").split(".") if s.strip()],
            title
        )
        bullets = _filter_points(section.get("bullets", []), title)

        used_titles = set()

        # --- Summary slides (3 points max)
        summary_chunks = [chunk for chunk in _chunk(summary_points, 3) if chunk]
        for chunk in summary_chunks:
            if chunk:
                slide_title = extract_important_word(chunk, used_titles)
                slide = add_bullet_slide(prs, slide_title, chunk)
                add_header_footer(slide, meta.get("title", ""), meta.get("author", ""))

        # --- Bullets slides (3 points max)
        bullet_chunks = [chunk for chunk in _chunk(bullets, 3) if chunk]
        for chunk in bullet_chunks:
            if chunk:
                slide_title = extract_important_word(chunk, used_titles)
                slide = add_bullet_slide(prs, slide_title, chunk)
                add_header_footer(slide, meta.get("title", ""), meta.get("author", ""))

    prs.save(out_path)
    return out_path
