"""Local document conversions, including the two PDF/Word scripts."""

from contextlib import closing
from getpass import getuser
from html import escape
from io import BytesIO
import os
from pathlib import Path
import re
from zipfile import ZipFile

from bs4 import BeautifulSoup
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from markdown_it import MarkdownIt
from odf import teletype
from odf.opendocument import OpenDocumentText, load as load_odt
from odf.text import H, P
from PIL import Image
from pypdf import PdfReader
import pypdfium2 as pdfium
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT, TA_RIGHT
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Image as PDFImage
from reportlab.platypus import LongTable, PageBreak, Paragraph, SimpleDocTemplate, TableStyle
from striprtf.striprtf import rtf_to_text


def body_font():
    if "LocalArial" in pdfmetrics.getRegisteredFontNames():
        return "LocalArial"
    folder = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    names = ("LocalArial", "LocalArial-Bold", "LocalArial-Italic", "LocalArial-BoldItalic")
    paths = [folder / f"arial{suffix}.ttf" for suffix in ("", "bd", "i", "bi")]
    if not all(path.is_file() for path in paths):
        return "Helvetica"
    for name, path in zip(names, paths):
        pdfmetrics.registerFont(TTFont(name, str(path)))
    pdfmetrics.registerFontFamily(
        names[0], normal=names[0], bold=names[1], italic=names[2], boldItalic=names[3]
    )
    return names[0]


def read_text(path):
    data = path.read_bytes()
    if data.startswith((b"\xff\xfe\0\0", b"\0\0\xfe\xff")):
        return data.decode("utf-32")
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        return data.decode("utf-16")
    try:
        return data.decode("utf-8-sig")
    except UnicodeDecodeError:
        return data.decode("cp1252", errors="replace")


def document_lines(source, kind):
    if kind == "docx":
        for block in Document(source).iter_inner_content():
            if hasattr(block, "rows"):
                for row in block.rows:
                    yield "p", "\t".join(cell.text for cell in row.cells)
            else:
                yield heading_name(block.style.name), block.text
        return
    if kind == "odt":
        doc = load_odt(str(source))
        def visit(node):
            for child in getattr(node, "childNodes", ()):
                tag = getattr(child, "tagName", None)
                if tag in {"text:h", "text:p"}:
                    level = int(child.getAttribute("outlinelevel") or 1) if tag == "text:h" else 0
                    yield f"h{min(6, max(1, level))}" if level else "p", teletype.extractText(child)
                else:
                    yield from visit(child)
        yield from visit(doc.text)
        return
    if kind in {"html", "md"}:
        raw = read_text(source)
        if kind == "md":
            raw = MarkdownIt().enable("table").render(raw)
        soup = BeautifulSoup(raw, "html.parser")
        for element in soup(["script", "style", "template", "iframe"]):
            element.decompose()
        root = soup.body or soup
        tags = {"h1", "h2", "h3", "h4", "h5", "h6", "p", "li", "pre", "blockquote", "tr"}
        blocks = root.find_all(tags)
        if not blocks:
            yield "p", root.get_text(" ", strip=True)
        for element in blocks:
            if element.find(tags) and element.name != "tr":
                continue
            if element.name == "tr":
                value = "\t".join(cell.get_text(" ", strip=True) for cell in element.find_all(["td", "th"], recursive=False))
            else:
                value = element.get_text("" if element.name != "pre" else "\n", strip=False).strip()
            yield element.name, value
        return
    text = read_text(source)
    if kind == "rtf":
        text = rtf_to_text(text, errors="replace")
    for line in text.splitlines():
        yield "p", line


def heading_name(name):
    if name == "Title":
        return "h1"
    match = re.match(r"Heading ([1-6])$", name or "")
    return f"h{match[1]}" if match else "p"


def save_lines(lines, destination, kind, title):
    lines = list(lines)
    if kind == "txt":
        destination.write_text("\n".join(value for _, value in lines) + "\n", encoding="utf-8")
    elif kind == "md":
        rendered = []
        for tag, value in lines:
            prefix = "#" * int(tag[1]) + " " if tag.startswith("h") else "- " if tag == "li" else ""
            rendered.append(prefix + value)
        destination.write_text("\n\n".join(rendered) + "\n", encoding="utf-8")
    elif kind == "html":
        rendered = []
        for tag, value in lines:
            tag = tag if tag in {"h1", "h2", "h3", "h4", "h5", "h6", "pre"} else "p"
            content = escape(value).replace("\n", "<br>") if tag != "pre" else escape(value)
            rendered.append(f"<{tag}>{content}</{tag}>")
        heading = f'<!doctype html>\n<html lang="en">\n<meta charset="utf-8">\n<title>{escape(title)}</title>\n'
        destination.write_text(heading + "<body>\n" + "\n".join(rendered) + "\n</body>\n</html>\n", encoding="utf-8")
    elif kind == "docx":
        doc = Document()
        doc.core_properties.title = title
        for tag, value in lines:
            if tag.startswith("h"):
                doc.add_heading(value, level=int(tag[1]))
            else:
                doc.add_paragraph(value, "List Bullet" if tag == "li" else None)
        doc.save(destination)
    elif kind == "odt":
        doc = OpenDocumentText()
        for tag, value in lines:
            item = H(outlinelevel=int(tag[1])) if tag.startswith("h") else P()
            teletype.addTextToElement(item, value)
            doc.text.addElement(item)
        doc.save(str(destination), addsuffix=False)
    elif kind == "rtf":
        def rtf_char(char):
            if char in "{}\\":
                return "\\" + char
            if char == "\t":
                return r"\tab "
            if char == "\n":
                return r"\line "
            if ord(char) < 128:
                return char
            units = char.encode("utf-16le")
            return "".join(f"\\u{int.from_bytes(units[i:i + 2], 'little', signed=True)}?"
                           for i in range(0, len(units), 2))
        body = ("".join(map(rtf_char, value)) for _, value in lines)
        destination.write_text(r"{\rtf1\ansi\uc1 " + "\\par\n".join(body) + "}", encoding="ascii")
    elif kind == "pdf":
        styles = getSampleStyleSheet()
        font = body_font()
        flow = []
        for tag, value in lines:
            base = styles[f"Heading{tag[1]}"] if tag.startswith("h") else styles["BodyText"]
            style = ParagraphStyle("LocalText", parent=base, fontName=font)
            bullet = "•" if tag == "li" else None
            if bullet:
                style.leftIndent = 14
            flow.append(Paragraph(escape(value).replace("\t", "    ").replace("\n", "<br/>") or "&#160;", style, bulletText=bullet))
        SimpleDocTemplate(str(destination), pagesize=(612, 792), title=title, creator="ReportLab").build(
            flow or [Paragraph("&#160;", styles["BodyText"])]
        )


def _paragraph_style(paragraph, width, default_font):
    formatting = paragraph.paragraph_format
    inherited = paragraph.style.paragraph_format
    def points(attribute, default):
        value = getattr(formatting, attribute)
        if value is None:
            value = getattr(inherited, attribute)
        return default if value is None else value.pt

    heading = heading_name(paragraph.style.name)
    font = paragraph.style.font
    size = font.size.pt if font.size is not None else (18 if heading != "p" else 11)
    alignment = paragraph.alignment if paragraph.alignment is not None else inherited.alignment
    numeric = {0: TA_LEFT, 1: TA_CENTER, 2: TA_RIGHT, 3: TA_JUSTIFY}
    base_font = default_font
    if font.bold:
        base_font = "LocalArial-Bold" if default_font == "LocalArial" else "Helvetica-Bold"
    left = min(points("left_indent", 0), width / 3)
    right = min(points("right_indent", 0), width / 3)
    color = font.color.rgb
    return ParagraphStyle(
        "WordParagraph", fontName=base_font, fontSize=size, leading=max(size * 1.23, 10),
        textColor=colors.HexColor(f"#{color}") if color is not None else colors.black,
        leftIndent=left, rightIndent=right, firstLineIndent=max(-left, points("first_line_indent", 0)),
        spaceBefore=max(0, points("space_before", 6 if heading != "p" else 0)),
        spaceAfter=max(0, points("space_after", 5)),
        alignment=numeric.get(alignment, TA_LEFT), keepWithNext=heading != "p" or formatting.keep_with_next,
        bulletIndent=left,
    )


def _run_markup(value, run):
    text = escape(value).replace("\t", "    ").replace("\n", "<br/>")
    font = run.font
    modifiers = []
    if font.size is not None:
        modifiers.append(f'size="{max(1, font.size.pt):.2f}"')
    if font.color.rgb is not None:
        modifiers.append(f'color="#{font.color.rgb}"')
    if modifiers:
        text = f"<font {' '.join(modifiers)}>{text}</font>"
    for enabled, tag in ((run.bold, "b"), (run.italic, "i"), (run.underline, "u"),
                         (font.strike, "strike"), (font.superscript, "super"), (font.subscript, "sub")):
        if enabled:
            text = f"<{tag}>{text}</{tag}>"
    return text


def _word_paragraph(paragraph, width, height, font, lists, inside_table=False):
    style = _paragraph_style(paragraph, width, font)
    bullet = None
    numbering = paragraph._p.pPr.numPr if paragraph._p.pPr is not None else None
    if numbering is None:
        inherited = paragraph.style.element.pPr
        numbering = inherited.numPr if inherited is not None else None
    if numbering is not None and numbering.numId is not None:
        number_id = numbering.numId.val
        level = numbering.ilvl.val if numbering.ilvl is not None else 0
        template = lists["types"].get((number_id, level), ("decimal", 1))
        if number_id and template[0] != "none":
            if template[0] == "bullet":
                bullet = "•"
            else:
                key = (number_id, level)
                count = lists["counts"].get(key, template[1] - 1) + 1
                lists["counts"][key] = count
                bullet = f"{count}."
            style.bulletIndent = max(style.leftIndent, 10 + level * 14)
            style.leftIndent = style.bulletIndent + 16
            style.firstLineIndent = 0
    if inside_table:
        style.keepWithNext = False
    flow = []
    fragments = []
    if paragraph.paragraph_format.page_break_before and not inside_table:
        flow.append(PageBreak())

    def flush():
        nonlocal bullet
        if fragments:
            flow.append(Paragraph("".join(fragments), style, bulletText=bullet))
            fragments.clear()
            bullet = None

    for inline in paragraph.iter_inner_content():
        for run in inline.runs if hasattr(inline, "runs") else [inline]:
            for item in run._r:
                if item.tag == qn("w:t") and item.text:
                    fragments.append(_run_markup(item.text, run))
                elif item.tag == qn("w:tab"):
                    fragments.append("    ")
                elif item.tag in {qn("w:br"), qn("w:cr")}:
                    if item.get(qn("w:type")) == "page" and not inside_table:
                        flush()
                        flow.append(PageBreak())
                    else:
                        fragments.append("<br/>")
                elif item.tag == qn("w:drawing"):
                    for blip in item.iter(qn("a:blip")):
                        part = paragraph.part.related_parts.get(blip.get(qn("r:embed")))
                        if part is None:
                            continue
                        try:
                            with Image.open(BytesIO(part.blob)) as picture:
                                pixels = picture.convert("RGBA" if "A" in picture.mode else "RGB")
                                image_bytes = BytesIO()
                                pixels.save(image_bytes, "PNG")
                        except (OSError, ValueError):
                            continue
                        extent = next(item.iter(qn("wp:extent")), None)
                        iw = int(extent.get("cx")) / 12700 if extent is not None else pixels.width * .75
                        ih = int(extent.get("cy")) / 12700 if extent is not None else pixels.height * .75
                        iw, ih = max(1, iw), max(1, ih)
                        ratio = min(1, max(10, width - style.leftIndent - style.rightIndent) / iw,
                                    max(10, height - 24) / ih)
                        flush()
                        graphic = PDFImage(image_bytes, iw * ratio, ih * ratio)
                        graphic.hAlign = {TA_CENTER: "CENTER", TA_RIGHT: "RIGHT"}.get(style.alignment, "LEFT")
                        flow.append(graphic)
    flush()
    if not flow:
        flow.append(Paragraph("&#160;", style))
    return flow


def _word_table(table, width, height, font, lists):
    columns = len(table.columns)
    sizes = [column.width.pt if column.width else 1 for column in table.columns]
    widths = [width * size / sum(sizes) for size in sizes]
    grid = []
    positions = {}
    commands = [
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("GRID", (0, 0), (-1, -1), .45, colors.HexColor("#a7afb5")),
    ]
    for row_index, row in enumerate(table.rows):
        values = [""] * columns
        for column, cell in enumerate(row.cells, start=row.grid_cols_before):
            if column >= columns:
                break
            if cell._tc in positions:
                positions[cell._tc][2:] = [max(column, positions[cell._tc][2]), row_index]
                continue
            positions[cell._tc] = [column, row_index, column, row_index]
            end = min(columns, column + cell.grid_span)
            space = max(12, sum(widths[column:end]) - 12)
            flow = []
            for block in cell.iter_inner_content():
                if hasattr(block, "rows"):
                    flow.append(_word_table(block, space, height, font, lists))
                else:
                    flow.extend(_word_paragraph(block, space, height, font, lists, inside_table=True))
            values[column] = flow or ""
            shading = cell._tc.find(f"{qn('w:tcPr')}/{qn('w:shd')}")
            fill = shading.get(qn("w:fill")) if shading is not None else None
            if fill and re.fullmatch(r"[0-9a-fA-F]{6}", fill):
                commands.append(("BACKGROUND", (column, row_index), (end - 1, row_index), colors.HexColor(f"#{fill}")))
        grid.append(values)
    for x1, y1, x2, y2 in positions.values():
        if (x1, y1) != (x2, y2):
            commands.append(("SPAN", (x1, y1), (x2, y2)))
    repeat = int(bool(table.rows) and
                 table.rows[0]._tr.find(f"{qn('w:trPr')}/{qn('w:tblHeader')}") is not None)
    return LongTable(grid or [[""] * columns], colWidths=widths, repeatRows=repeat,
                     splitByRow=True, splitInRow=True, style=TableStyle(commands), hAlign="LEFT")


def _word_list_types(doc):
    try:
        root = doc.part.numbering_part.element
    except NotImplementedError:
        return {}
    abstracts = {}
    for groups in root.findall(qn("w:abstractNum")):
        number_id = groups.get(qn("w:abstractNumId"))
        for item in groups.findall(qn("w:lvl")):
            fmt_el = item.find(qn("w:numFmt"))
            start_el = item.find(qn("w:start"))
            fmt = fmt_el.get(qn("w:val")) if fmt_el is not None else "decimal"
            start = int(start_el.get(qn("w:val"))) if start_el is not None else 1
            abstracts.setdefault(number_id, {})[int(item.get(qn("w:ilvl")))] = (fmt, start)
    result = {}
    for item in root.findall(qn("w:num")):
        reference = item.find(qn("w:abstractNumId"))
        if reference is not None:
            number_id = int(item.get(qn("w:numId")))
            for level, value in abstracts.get(reference.get(qn("w:val")), {}).items():
                result[(number_id, level)] = value
    return result


def default_pdf_author():
    """Get the local account name used as the default PDF author."""
    try:
        return getuser()
    except OSError:
        return ""


def docx_to_pdf(source, destination, *, author=None):
    """Use ReportLab to render the Word document and write standard PDF metadata."""
    source, destination = Path(source), Path(destination)
    pdf_author = (author or "").strip() or default_pdf_author()
    doc = Document(source)
    section = doc.sections[0]
    size = (section.page_width.pt if section.page_width else 612,
            section.page_height.pt if section.page_height else 792)
    margins = [value.pt if value is not None else 72 for value in (
        section.left_margin, section.right_margin, section.top_margin, section.bottom_margin)]
    left, right = [min(max(6, value), size[0] / 3) for value in margins[:2]]
    top, bottom = [min(max(6, value), size[1] / 3) for value in margins[2:]]
    width, height = size[0] - left - right - 12, size[1] - top - bottom - 12
    font = body_font()
    lists = {"types": _word_list_types(doc), "counts": {}}
    story = []
    for block in doc.iter_inner_content():
        if hasattr(block, "rows"):
            if block.rows and block.columns:
                story.append(_word_table(block, width, height, font, lists))
        else:
            story.extend(_word_paragraph(block, width, height, font, lists))

    def page_chrome(canvas, _):
        canvas.setFont(font, 9)
        for part, y in ((section.header, size[1] - top / 2), (section.footer, bottom / 2)):
            lines = [paragraph.text.strip() for paragraph in part.paragraphs if paragraph.text.strip()]
            for index, line in enumerate(lines):
                if index * 11 >= min(top, bottom) / 2:
                    break
                canvas.drawString(left + 6, y - index * 11, line)

    writer = SimpleDocTemplate(
        str(destination), pagesize=size, leftMargin=left, rightMargin=right, topMargin=top,
        bottomMargin=bottom, title=doc.core_properties.title or source.stem,
        author=pdf_author, creator="ReportLab",
    )
    writer.build(story or [Paragraph("&#160;", ParagraphStyle("Empty", fontName=font))],
                 onFirstPage=page_chrome, onLaterPages=page_chrome)


def _pdf_reader(source):
    reader = PdfReader(source)
    if reader.is_encrypted and not reader.decrypt(""):
        raise ValueError("This PDF is password protected. Save an unlocked copy first.")
    return reader


def _safe_xml(text):
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]", "", text)


def _add_page_picture(doc, pdf, index):
    with closing(pdf[index]) as page:
        with closing(page.render(scale=1.85, fill_color=(255, 255, 255, 255))) as bitmap:
            image = bitmap.to_pil().convert("RGB")
            raw = BytesIO()
            image.save(raw, "PNG")
    raw.seek(0)
    size_ratio = min(7.8 / image.width, 9.7 / image.height)
    doc.add_picture(raw, width=Inches(size_ratio * image.width))


def pdf_to_docx(source, destination, visual=False):
    """Rebuild editable text, or put the rendered PDF pages into a Word document."""
    source, destination = Path(source), Path(destination)
    reader = _pdf_reader(source)
    doc = Document()
    doc.core_properties.title = source.stem
    section = doc.sections[0]
    section.left_margin = section.right_margin = Inches(.35 if visual else .7)
    section.top_margin = section.bottom_margin = Inches(.35 if visual else .65)
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(10)
    style.paragraph_format.space_after = Pt(4)
    rendered = 0
    pdf = None
    try:
        for index, page in enumerate(reader.pages):
            if index:
                doc.add_page_break()
            text = "" if visual else _safe_xml(page.extract_text(extraction_mode="layout") or "")
            if text.strip():
                for paragraph in re.split(r"\n[ \t]*\n+", text.strip()):
                    lines = [re.sub(r"^ +", "", line).rstrip() for line in paragraph.splitlines()]
                    doc.add_paragraph("\n".join(lines))
            else:
                if pdf is None:
                    pdf = pdfium.PdfDocument(source)
                _add_page_picture(doc, pdf, index)
                rendered += 1
    finally:
        if pdf is not None:
            pdf.close()
    doc.save(destination)
    if visual:
        return "Pages were inserted as images."
    if rendered:
        return f"{rendered} page(s) without extractable text were inserted as images."
    return "Text is editable. Complex layouts may shift."


def pdf_to_text(source, destination):
    pages = [_safe_xml(page.extract_text(extraction_mode="layout") or "").strip("\n")
             for page in _pdf_reader(source).pages]
    if not any(page.strip() for page in pages):
        raise ValueError("This PDF has no extractable text. Choose DOCX to keep scanned pages as images.")
    destination.write_text("\n\n\f\n\n".join(pages) + "\n", encoding="utf-8")


def pdf_page_count(source):
    with closing(pdfium.PdfDocument(source)) as pdf:
        return len(pdf)


def pdf_to_images(source, destination, kind):
    extension = "jpg" if kind == "jpg" else kind
    image_format = "JPEG" if kind == "jpg" else "PNG"
    with closing(pdfium.PdfDocument(source)) as pdf:
        if len(pdf) == 0:
            raise ValueError("This PDF has no pages.")
        if len(pdf) == 1:
            with closing(pdf[0]) as page, closing(page.render(scale=2)) as bitmap:
                bitmap.to_pil().convert("RGB").save(destination, image_format)
            return ""
        with ZipFile(destination, "w") as archive:
            for index, page in enumerate(pdf, 1):
                with closing(page), closing(page.render(scale=2)) as bitmap:
                    raw = BytesIO()
                    bitmap.to_pil().convert("RGB").save(raw, image_format)
                    archive.writestr(f"page-{index:04d}.{extension}", raw.getvalue())
        return f"{len(pdf)} page images were saved in a ZIP archive."
