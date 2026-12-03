from flask import Flask, render_template, request, send_from_directory
from docx import Document
from docx.shared import Pt, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from werkzeug.utils import secure_filename

import os
import uuid
import re
import logging

app = Flask(__name__)

BASE_DIR = app.root_path

UPLOAD_FOLDER = os.path.join(BASE_DIR, "uploads")
CORRECTED_FOLDER = os.path.join(BASE_DIR, "corrected")
IMAGE_FOLDER = os.path.join(BASE_DIR, "image_uploads")

for folder in [UPLOAD_FOLDER, CORRECTED_FOLDER, IMAGE_FOLDER]:
    os.makedirs(folder, exist_ok=True)

app.config["MAX_CONTENT_LENGTH"] = 20 * 1024 * 1024

logging.basicConfig(level=logging.INFO)


# --------------------------------------------------
# ALIGNMENT SETTINGS
# --------------------------------------------------

ALIGNMENTS = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY
}

TABLE_ALIGNMENTS = {
    "left": WD_TABLE_ALIGNMENT.LEFT,
    "center": WD_TABLE_ALIGNMENT.CENTER,
    "right": WD_TABLE_ALIGNMENT.RIGHT
}


# --------------------------------------------------
# SAFE NUMBER
# --------------------------------------------------

def safe_number(value, default, minimum, maximum, kind=float):
    try:
        result = kind(value)

        if minimum <= result <= maximum:
            return result

        return default

    except (ValueError, TypeError):
        return default


# --------------------------------------------------
# HEADING DETECTION
# --------------------------------------------------

def is_heading(paragraph):

    style = paragraph.style.name.lower()

    if style.startswith("heading"):
        return True

    if style in ["title", "subtitle"]:
        return True

    text = paragraph.text.strip()

    if text and len(text) <= 80 and text.isupper():
        return True

    return False


# --------------------------------------------------
# LIST DETECTION
# --------------------------------------------------

def is_list_paragraph(paragraph):

    style_name = paragraph.style.name.lower()

    if "list" in style_name:
        return True

    p_pr = paragraph._p.pPr

    if p_pr is not None and p_pr.numPr is not None:
        return True

    return False


# --------------------------------------------------
# FORMAT LISTS
# --------------------------------------------------

def format_list(paragraph, spacing):

    if not is_list_paragraph(paragraph):
        return

    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(spacing)

    # Preserve existing numbering and bullet definitions.
    # Only adjust paragraph indentation if it is missing.
    if paragraph.paragraph_format.left_indent is None:
        paragraph.paragraph_format.left_indent = Cm(0.75)

    if paragraph.paragraph_format.first_line_indent is None:
        paragraph.paragraph_format.first_line_indent = Cm(-0.25)


# --------------------------------------------------
# FORMAT PARAGRAPH
# --------------------------------------------------

def format_paragraph(
    paragraph,
    font_name,
    font_size,
    heading_size,
    alignment,
    line_spacing,
    paragraph_spacing,
    list_spacing
):

    text = paragraph.text

    # Clean repeated spaces without rebuilding paragraph XML.
    for run in paragraph.runs:
        if run.text:
            run.text = re.sub(r"[ \t]{2,}", " ", run.text)

    heading = is_heading(paragraph)
    size = heading_size if heading else font_size

    paragraph.alignment = alignment

    paragraph.paragraph_format.line_spacing = line_spacing

    paragraph.paragraph_format.space_after = Pt(
        paragraph_spacing
    )

    for run in paragraph.runs:
        run.font.name = font_name
        run.font.size = Pt(size)

        if heading:
            run.bold = True

    if is_list_paragraph(paragraph):
        format_list(paragraph, list_spacing)


# --------------------------------------------------
# FORMAT TABLES
# --------------------------------------------------

def format_tables(
    tables,
    font_name,
    font_size,
    cell_alignment,
    table_alignment,
    line_spacing,
    paragraph_spacing,
    list_spacing
):

    for table in tables:

        # Align the complete table
        table.alignment = TABLE_ALIGNMENTS.get(
            table_alignment,
            WD_TABLE_ALIGNMENT.CENTER
        )

        for row in table.rows:

            for cell in row.cells:

                for paragraph in cell.paragraphs:

                    format_paragraph(
                        paragraph,
                        font_name,
                        font_size,
                        font_size,
                        cell_alignment,
                        line_spacing,
                        paragraph_spacing,
                        list_spacing
                    )

                # Support nested tables
                if cell.tables:
                    format_tables(
                        cell.tables,
                        font_name,
                        font_size,
                        cell_alignment,
                        table_alignment,
                        line_spacing,
                        paragraph_spacing,
                        list_spacing
                    )


# --------------------------------------------------
# PAGE SETTINGS
# --------------------------------------------------

def apply_page_settings(
    doc,
    page_size,
    orientation,
    margin_preset,
    custom_margins
):

    if page_size == "Letter":
        width = Inches(8.5)
        height = Inches(11)
    else:
        width = Cm(21)
        height = Cm(29.7)

    for section in doc.sections:

        if orientation == "landscape":
            section.orientation = WD_ORIENT.LANDSCAPE
            section.page_width = height
            section.page_height = width
        else:
            section.orientation = WD_ORIENT.PORTRAIT
            section.page_width = width
            section.page_height = height

        if margin_preset == "custom":
            top, bottom, left, right = custom_margins

        elif margin_preset == "narrow":
            top = bottom = left = right = 1.27

        elif margin_preset == "wide":
            top = bottom = 2.54
            left = right = 5.08

        else:
            top = bottom = left = right = 2.54

        section.top_margin = Cm(top)
        section.bottom_margin = Cm(bottom)
        section.left_margin = Cm(left)
        section.right_margin = Cm(right)


# --------------------------------------------------
# HEADER AND FOOTER
# --------------------------------------------------

def format_headers_footers(doc, font_name, font_size):

    for section in doc.sections:

        for paragraph in section.header.paragraphs:
            for run in paragraph.runs:
                run.font.name = font_name
                run.font.size = Pt(font_size)

        for paragraph in section.footer.paragraphs:
            for run in paragraph.runs:
                run.font.name = font_name
                run.font.size = Pt(font_size)


# --------------------------------------------------
# PAGE NUMBERS
# --------------------------------------------------

def add_page_numbers(doc):

    for section in doc.sections:

        paragraph = section.footer.paragraphs[0]

        # Avoid adding another page number if one already exists.
        if "PAGE" in paragraph._p.xml:
            continue

        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.add_run("Page ")

        run = paragraph.add_run()

        begin = OxmlElement("w:fldChar")
        begin.set(qn("w:fldCharType"), "begin")

        instruction = OxmlElement("w:instrText")
        instruction.set(qn("xml:space"), "preserve")
        instruction.text = " PAGE "

        separate = OxmlElement("w:fldChar")
        separate.set(qn("w:fldCharType"), "separate")

        text = OxmlElement("w:t")
        text.text = "1"

        end = OxmlElement("w:fldChar")
        end.set(qn("w:fldCharType"), "end")

        run._r.append(begin)
        run._r.append(instruction)
        run._r.append(separate)
        run._r.append(text)
        run._r.append(end)


# --------------------------------------------------
# HOME
# --------------------------------------------------

@app.route("/")
def home():
    return render_template("index.html")


# --------------------------------------------------
# ABOUT
# --------------------------------------------------

@app.route("/about")
def about():
    return render_template("about.html")


# --------------------------------------------------
# HELP
# --------------------------------------------------

@app.route("/help")
def help_page():
    return render_template("help.html")


# --------------------------------------------------
# SETTINGS
# --------------------------------------------------

@app.route("/settings")
def settings():
    return render_template("settings.html")


# --------------------------------------------------
# UPLOAD AND FORMAT
# --------------------------------------------------

@app.route("/upload", methods=["POST"])
def upload():

    uploaded_path = None

    try:

        if "document" not in request.files:
            return "Please select a Word document."

        file = request.files["document"]

        if not file.filename:
            return "No document selected."

        original_name = secure_filename(file.filename)

        if not original_name.lower().endswith(".docx"):
            return "Please upload a .docx Word document."

        unique_id = uuid.uuid4().hex

        uploaded_path = os.path.join(
            UPLOAD_FOLDER,
            unique_id + ".docx"
        )

        file.save(uploaded_path)

        # User settings
        font_name = request.form.get("font_name", "Arial")

        if font_name not in [
            "Arial",
            "Times New Roman",
            "Calibri"
        ]:
            font_name = "Arial"

        font_size = safe_number(
            request.form.get("font_size"), 12, 8, 24, int
        )

        heading_size = safe_number(
            request.form.get("heading_size"), 16, 10, 36, int
        )

        line_spacing = safe_number(
            request.form.get("line_spacing"), 1.5, 1, 3
        )

        paragraph_spacing = safe_number(
            request.form.get("paragraph_spacing"), 6, 0, 30
        )

        list_spacing = safe_number(
            request.form.get("list_spacing"), 4, 0, 20
        )

        alignment_choice = request.form.get(
            "alignment", "justify"
        )

        alignment = ALIGNMENTS.get(
            alignment_choice,
            WD_ALIGN_PARAGRAPH.JUSTIFY
        )

        cell_alignment_choice = request.form.get(
            "cell_alignment", "left"
        )

        cell_alignment = ALIGNMENTS.get(
            cell_alignment_choice,
            WD_ALIGN_PARAGRAPH.LEFT
        )

        table_alignment = request.form.get(
            "table_alignment", "center"
        )

        if table_alignment not in TABLE_ALIGNMENTS:
            table_alignment = "center"

        page_size = request.form.get("page_size", "A4")

        if page_size not in ["A4", "Letter"]:
            page_size = "A4"

        orientation = request.form.get(
            "orientation", "portrait"
        )

        if orientation not in ["portrait", "landscape"]:
            orientation = "portrait"

        margin_preset = request.form.get(
            "margin_preset", "normal"
        )

        if margin_preset not in [
            "normal", "narrow", "wide", "custom"
        ]:
            margin_preset = "normal"

        custom_margins = (
            safe_number(request.form.get("margin_top"), 2.54, 0, 10),
            safe_number(request.form.get("margin_bottom"), 2.54, 0, 10),
            safe_number(request.form.get("margin_left"), 2.54, 0, 10),
            safe_number(request.form.get("margin_right"), 2.54, 0, 10)
        )

        doc = Document(uploaded_path)

        # Page setup
        apply_page_settings(
            doc,
            page_size,
            orientation,
            margin_preset,
            custom_margins
        )

        # Main paragraphs
        for paragraph in doc.paragraphs:

            format_paragraph(
                paragraph,
                font_name,
                font_size,
                heading_size,
                alignment,
                line_spacing,
                paragraph_spacing,
                list_spacing
            )

        # Tables and nested tables
        format_tables(
            doc.tables,
            font_name,
            font_size,
            cell_alignment,
            table_alignment,
            line_spacing,
            paragraph_spacing,
            list_spacing
        )

        # Header and footer
        format_headers_footers(
            doc,
            font_name,
            font_size
        )

        # Optional images
        image_count = 0

        for image in request.files.getlist("images"):

            if not image or not image.filename:
                continue

            image_name = secure_filename(image.filename)

            extension = os.path.splitext(image_name)[1].lower()

            if extension not in [".jpg", ".jpeg", ".png"]:
                continue

            image_path = os.path.join(
                IMAGE_FOLDER,
                uuid.uuid4().hex + extension
            )

            image.save(image_path)

            try:
                paragraph = doc.add_paragraph()
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

                paragraph.add_run().add_picture(
                    image_path,
                    width=Inches(4.5)
                )

                image_count += 1

            except Exception:
                logging.exception("Image insertion failed")

            finally:
                if os.path.exists(image_path):
                    os.remove(image_path)

        # Optional page numbers
        if request.form.get("add_page_numbers") == "yes":
            add_page_numbers(doc)

        # Save result
        corrected_filename = "corrected_" + unique_id + ".docx"

        corrected_path = os.path.join(
            CORRECTED_FOLDER,
            corrected_filename
        )

        doc.save(corrected_path)

        return render_template(
            "result.html",
            message="Document Formatted Successfully!",
            filename=corrected_filename,
            image_count=image_count
        )

    except Exception:

        logging.exception("Formatting error")

        return (
            "Unable to format the document. "
            "Please check the file and try again."
        ), 400

    finally:

        if uploaded_path and os.path.exists(uploaded_path):
            os.remove(uploaded_path)


# --------------------------------------------------
# DOWNLOAD
# --------------------------------------------------

@app.route("/download/<filename>")
def download(filename):

    safe_name = secure_filename(filename)

    if safe_name != filename:
        return "Invalid filename.", 400

    return send_from_directory(
        CORRECTED_FOLDER,
        safe_name,
        as_attachment=True
    )


# --------------------------------------------------
# FILE SIZE ERROR
# --------------------------------------------------

@app.errorhandler(413)
def file_too_large(error):
    return "Maximum upload size is 20 MB.", 413


# --------------------------------------------------
# RUN
# --------------------------------------------------

if __name__ == "__main__":
    app.run(
        host="127.0.0.1",
        port=5000,
        debug=False
    )