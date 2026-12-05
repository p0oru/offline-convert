"""Spreadsheet data and PowerPoint exports."""

import csv
from datetime import date, datetime, time, timedelta
from html import escape
from io import BytesIO, StringIO
import json
import math
import re

from odf import teletype
from odf.opendocument import OpenDocumentSpreadsheet
from odf.table import Table as OdsTable, TableCell, TableRow
from odf.text import P
from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from pptx import Presentation
from pptx.enum.dml import MSO_FILL
from pptx.enum.shapes import MSO_SHAPE_TYPE
from python_calamine import CalamineWorkbook
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen.canvas import Canvas
from reportlab.platypus import LongTable, PageBreak, Paragraph, SimpleDocTemplate, TableStyle

from documents import body_font, read_text


def _json_rows(payload):
    if isinstance(payload, list):
        if all(isinstance(item, list) for item in payload):
            return payload
        if all(isinstance(item, dict) for item in payload):
            columns = list(dict.fromkeys(key for item in payload for key in item))
            return [columns, *[[item.get(key) for key in columns] for item in payload]]
        if all(not isinstance(item, (list, dict)) for item in payload):
            return [[item] for item in payload]
    if isinstance(payload, dict) and all(not isinstance(value, (list, dict)) for value in payload.values()):
        return [["Key", "Value"], *[list(item) for item in payload.items()]]
    raise ValueError("Use a JSON array of rows or records, or a flat JSON object.")


def _string(value):
    if value is None:
        return ""
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False, allow_nan=False)
    return str(value)


def _sheet_data(source, kind):
    if kind in {"csv", "tsv"}:
        with StringIO(read_text(source), newline="") as stream:
            yield source.stem, list(csv.reader(stream, delimiter="\t" if kind == "tsv" else ","))
    elif kind == "json":
        value = json.loads(read_text(source))
        sheets = value.get("sheets") if isinstance(value, dict) else None
        if isinstance(sheets, dict) and sheets:
            for name, rows in sheets.items():
                yield name, _json_rows(rows)
        else:
            yield source.stem, _json_rows(value)
    elif kind in {"xlsx", "xlsm"}:
        workbook = load_workbook(source, read_only=True, data_only=True, keep_links=False)
        try:
            for sheet in workbook.worksheets:
                yield sheet.title, list(sheet.values)
        finally:
            workbook.close()
    else:
        with CalamineWorkbook.from_path(str(source)) as workbook:
            for name in workbook.sheet_names:
                yield name, workbook.get_sheet_by_name(name).to_python(skip_empty_area=False)


def _sheet_name(name, used, limit=31):
    base = re.sub(r"[\[\]:*?/\\\x00-\x1f]", "_", name).strip("' ") or "Sheet"
    candidate = base[:limit]
    index = 2
    while candidate.casefold() in used:
        suffix = f" ({index})"
        candidate = base[:limit - len(suffix)] + suffix
        index += 1
    used.add(candidate.casefold())
    return candidate


def _xlsx_value(value):
    if isinstance(value, (dict, list)):
        value = _string(value)
    if isinstance(value, datetime) and value.tzinfo:
        value = value.isoformat()
    if isinstance(value, str):
        return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", value)
    return value


def _to_xlsx(data, destination):
    workbook = Workbook(write_only=True)
    used = set()
    for name, rows in data:
        sheet = workbook.create_sheet(_sheet_name(name, used))
        for row in rows:
            cells = []
            for value in row:
                value = _xlsx_value(value)
                cell = WriteOnlyCell(sheet, value=value)
                if isinstance(value, str):
                    cell.data_type = "s"
                cells.append(cell)
            sheet.append(cells)
    workbook.save(destination)


def _ods_cell(value):
    if value is None:
        return TableCell()
    if isinstance(value, bool):
        return TableCell(valuetype="boolean", booleanvalue=str(value).lower())
    if isinstance(value, (int, float)) and math.isfinite(value):
        return TableCell(valuetype="float", value=str(value))
    if isinstance(value, (datetime, date)):
        return TableCell(valuetype="date", datevalue=value.isoformat())
    cell = TableCell(valuetype="string")
    paragraph = P()
    teletype.addTextToElement(paragraph, _string(value))
    cell.addElement(paragraph)
    return cell


def _to_ods(data, destination):
    output = OpenDocumentSpreadsheet()
    used = set()
    for name, rows in data:
        sheet = OdsTable(name=_sheet_name(name, used, limit=100))
        for row in rows:
            line = TableRow()
            for value in row:
                line.addElement(_ods_cell(value))
            sheet.addElement(line)
        output.spreadsheet.addElement(sheet)
    output.save(str(destination), addsuffix=False)


def _to_sheet_pdf(data, destination, title):
    font = body_font()
    body = ParagraphStyle("Cell", fontName=font, fontSize=8.3, leading=11, splitLongWords=True)
    heading = ParagraphStyle("Sheet", fontName=font, fontSize=15, leading=19, spaceAfter=12, keepWithNext=True)
    story = []
    for name, rows in data:
        columns = max((len(row) for row in rows), default=0)
        chunks = range(0, columns, 9) if columns else (0,)
        for start in chunks:
            if story:
                story.append(PageBreak())
            label = name if columns <= 9 else f"{name}   (columns {start + 1}–{min(start + 9, columns)})"
            story.append(Paragraph(escape(label), heading))
            if not columns:
                story.append(Paragraph("Empty sheet", body))
                continue
            end = min(start + 9, columns)
            values = [
                [Paragraph(escape(_string(row[index])).replace("\n", "<br/>"), body) if index < len(row) else ""
                 for index in range(start, end)]
                for row in rows
            ]
            style = TableStyle([
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("GRID", (0, 0), (-1, -1), .35, colors.HexColor("#c0cad2")),
                ("ROWBACKGROUNDS", (0, 0), (-1, -1), [colors.white, colors.HexColor("#f1f5f7")]),
            ])
            story.append(LongTable(values, colWidths=[(688 / (end - start))] * (end - start),
                                   splitByRow=True, splitInRow=True, hAlign="LEFT", style=style))
    writer = SimpleDocTemplate(str(destination), pagesize=(792, 612), leftMargin=42, rightMargin=42,
                               topMargin=35, bottomMargin=35, title=title, creator="ReportLab")
    writer.build(story)


def convert_sheet(source, destination, kind, target):
    data = list(_sheet_data(source, kind))
    if not data:
        raise ValueError("This workbook does not contain a worksheet.")
    if target in {"csv", "tsv"}:
        with destination.open("w", encoding="utf-8-sig", newline="") as stream:
            writer = csv.writer(stream, delimiter="\t" if target == "tsv" else ",")
            writer.writerows([_string(value) for value in row] for row in data[0][1])
        if len(data) > 1:
            return f'Only the first sheet, “{data[0][0]},” was saved.'
    elif target == "json":
        def json_value(value):
            if isinstance(value, (datetime, date, time, timedelta)):
                return _string(value)
            if isinstance(value, float) and not math.isfinite(value):
                return None
            return value
        sheets = {name: [[json_value(value) for value in row] for row in rows] for name, rows in data}
        destination.write_text(json.dumps({"sheets": sheets}, indent=2, ensure_ascii=False, allow_nan=False) + "\n",
                               encoding="utf-8")
    elif target == "xlsx":
        _to_xlsx(data, destination)
    elif target == "ods":
        _to_ods(data, destination)
    else:
        _to_sheet_pdf(data, destination, source.stem)
    return "Spreadsheet output uses stored values." if kind in {"xlsx", "xlsm", "xls", "xlsb", "ods"} else ""


def _slide_shapes(shapes):
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _slide_shapes(shape.shapes)
        else:
            yield shape


def _shape_text(shape):
    if shape.has_text_frame:
        yield from (paragraph.text for paragraph in shape.text_frame.paragraphs)
    if shape.has_table:
        for row in shape.table.rows:
            yield "\t".join(cell.text for cell in row.cells)


def _color(formatting, fallback):
    try:
        value = formatting.rgb
        return colors.HexColor(f"#{value}") if value is not None else fallback
    except (AttributeError, TypeError, ValueError):
        return fallback


def _draw_slide_text(canvas, frame, x, top, width, height, default_size, font):
    from pptx.enum.text import PP_ALIGN
    calc = lambda length: (length or 0) / 12700
    offset = calc(frame.margin_top)
    x += calc(frame.margin_left)
    width -= calc(frame.margin_left) + calc(frame.margin_right)
    height -= calc(frame.margin_bottom)
    if width <= 2 or height <= 2:
        return
    for paragraph in frame.paragraphs:
        size = calc(paragraph.font.size) or default_size
        styles = ParagraphStyle(
            "Slide", fontName=font, fontSize=size, leading=size * 1.2,
            alignment={PP_ALIGN.CENTER: 1, PP_ALIGN.RIGHT: 2, PP_ALIGN.JUSTIFY: 4}.get(paragraph.alignment, 0),
            leftIndent=paragraph.level * 12, textColor=_color(paragraph.font.color, colors.HexColor("#16222e")),
        )
        parts = []
        for run in paragraph.runs:
            line = escape(run.text)
            if run.font.bold:
                line = f"<b>{line}</b>"
            if run.font.italic:
                line = f"<i>{line}</i>"
            if run.font.size is not None:
                line = f'<font size="{run.font.size.pt:.2f}">{line}</font>'
            parts.append(line)
        markup = "".join(parts) if "".join(run.text for run in paragraph.runs) == paragraph.text else escape(paragraph.text)
        item = Paragraph(markup.replace("\v", "<br/>").replace("\n", "<br/>") or "&#160;", styles)
        _, block_height = item.wrap(width, height)
        if offset + block_height > height + 1:
            remaining = height - offset
            if remaining > 4:
                canvas.saveState()
                clip = canvas.beginPath()
                clip.rect(x, top - height, width, remaining)
                canvas.clipPath(clip, stroke=0)
                item.drawOn(canvas, x, top - offset - block_height)
                canvas.restoreState()
            break
        item.drawOn(canvas, x, top - offset - block_height)
        offset += block_height + calc(paragraph.space_after)


def convert_slide_deck(source, destination, target):
    deck = Presentation(source)
    if not len(deck.slides):
        raise ValueError("This presentation contains no slides.")
    if target == "txt":
        pages = []
        for index, slide in enumerate(deck.slides, 1):
            lines = [text for shape in _slide_shapes(slide.shapes) for text in _shape_text(shape) if text.strip()]
            pages.append(f"Slide {index}\n" + "\n".join(lines))
        destination.write_text("\n\n".join(pages) + "\n", encoding="utf-8")
        return ""
    width, height = deck.slide_width / 12700, deck.slide_height / 12700
    canvas = Canvas(str(destination), pagesize=(width, height))
    canvas.setTitle(source.stem)
    canvas.setCreator("ReportLab")
    font = body_font()
    for slide in deck.slides:
        background = slide.background.fill
        if background.type == MSO_FILL.SOLID:
            canvas.setFillColor(_color(background.fore_color, colors.white))
            canvas.rect(0, 0, width, height, stroke=0, fill=1)
        for shape in _slide_shapes(slide.shapes):
            x, top, w, h = (shape.left / 12700, height - shape.top / 12700,
                            shape.width / 12700, shape.height / 12700)
            if w <= 0 or h <= 0:
                continue
            if shape.shape_type in {MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.LINKED_PICTURE}:
                try:
                    canvas.drawImage(ImageReader(BytesIO(shape.image.blob)), x, top - h, w, h, mask="auto")
                except (OSError, ValueError, AttributeError):
                    pass
                continue
            fill = getattr(shape, "fill", None)
            if fill is not None and fill.type == MSO_FILL.SOLID:
                canvas.setFillColor(_color(fill.fore_color, colors.white))
                canvas.rect(x, top - h, w, h, stroke=0, fill=1)
            if shape.has_text_frame and shape.text_frame.text.strip():
                title = shape.is_placeholder and "TITLE" in str(shape.placeholder_format.type)
                _draw_slide_text(canvas, shape.text_frame, x, top, w, h, 30 if title else 17, font)
            if shape.has_table:
                row_top = top
                for row in shape.table.rows:
                    row_height = row.height / 12700
                    column_left = x
                    for cell, column in zip(row.cells, shape.table.columns):
                        column_width = column.width / 12700
                        canvas.setStrokeColor(colors.HexColor("#b0bac2"))
                        canvas.rect(column_left, row_top - row_height, column_width, row_height, stroke=1)
                        _draw_slide_text(canvas, cell.text_frame, column_left, row_top,
                                         column_width, row_height, 12, font)
                        column_left += column_width
                    row_top -= row_height
        canvas.showPage()
    canvas.save()
    return "Basic slide elements were exported. Complex slide layouts may shift."
