from __future__ import annotations

from pathlib import Path
from typing import Any, Iterable, Sequence

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt


TABLE_STYLES: dict[str, dict[str, Any]] = {
    "all_ticket": {
        "header": "1F4E78",
        "border": "B4C7E7",
        "font_size": 8.5,
        "widths": (0.18, 0.18, 0.22, 0.22, 0.20),
        "alignments": ("center", "right", "right", "right", "right"),
    },
    "down_ticket": {
        "header": "C65911",
        "border": "F4B183",
        "font_size": 8.5,
        "widths": (0.18, 0.18, 0.22, 0.22, 0.20),
        "alignments": ("center", "right", "right", "right", "right"),
    },
    "long_contributor": {
        "header": "5B9BD5",
        "border": "B4C7E7",
        "font_size": 9.0,
        "widths": (0.56, 0.25, 0.19),
        "alignments": ("left", "right", "right"),
    },
    "pending_category": {
        "header": "5B9BD5",
        "border": "B4C7E7",
        "font_size": 8.5,
        "widths": (0.48, 0.28, 0.24),
        "alignments": ("left", "right", "right"),
    },
    "travel_summary": {
        "header": "ED7D31",
        "border": "F4B183",
        "font_size": 7.5,
        "widths": (0.50, 0.27, 0.23),
        "alignments": ("center", "right", "right"),
    },
    "sla_summary": {
        "header": "548235",
        "border": "A9D18E",
        "font_size": 8.5,
        "widths": (0.72, 0.28),
        "alignments": ("left", "right"),
    },
    "top10": {
        "header": "548235",
        "border": "A9D18E",
        "font_size": 7.0,
        "widths": (0.08, 0.12, 0.20, 0.32, 0.12, 0.16),
        "alignments": ("center", "left", "center", "left", "right", "left"),
    },
}


def _iter_shapes(shapes: Iterable[Any]) -> Iterable[Any]:
    for shape in shapes:
        yield shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes(shape.shapes)


def _shape_text(shape: Any) -> str:
    if not getattr(shape, "has_text_frame", False):
        return ""
    return shape.text.strip()


def _find_by_text(slide: Any, needle: str, exact: bool = False) -> Any:
    needle_lower = needle.lower()
    for shape in _iter_shapes(slide.shapes):
        text = _shape_text(shape)
        if exact and text.lower() == needle_lower:
            return shape
        if not exact and needle_lower in text.lower():
            return shape
    raise KeyError(f"Shape dengan teks '{needle}' tidak ditemukan pada slide")


def _find_by_name(slide: Any, name: str) -> Any:
    for shape in slide.shapes:
        if shape.name == name:
            return shape
    raise KeyError(f"Shape bernama '{name}' tidak ditemukan pada slide")


def _find_by_names(slide: Any, names: str | Sequence[str]) -> Any:
    candidates = (names,) if isinstance(names, str) else tuple(names)
    for name in candidates:
        try:
            return _find_by_name(slide, name)
        except KeyError:
            continue
    raise KeyError(f"Tidak ada shape yang cocok. Kandidat: {', '.join(candidates)}")


def _set_text(shape: Any, value: Any) -> None:
    text = "-" if value is None or value == "" else str(value)
    if not getattr(shape, "has_text_frame", False):
        raise TypeError(f"Shape {shape.name!r} tidak mempunyai text frame")
    frame = shape.text_frame
    first_paragraph = frame.paragraphs[0]
    if first_paragraph.runs:
        first_paragraph.runs[0].text = text
        for run in first_paragraph.runs[1:]:
            run.text = ""
    else:
        first_paragraph.text = text
    for paragraph in frame.paragraphs[1:]:
        for run in paragraph.runs:
            run.text = ""


def _set_font_size(shape: Any, points: float) -> None:
    if not getattr(shape, "has_text_frame", False):
        return
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            run.font.size = Pt(points)


def _decimal_hours(value: Any) -> str:
    try:
        hours_float = float(value)
    except (TypeError, ValueError):
        return "-"
    total_minutes = int(round(hours_float * 60))
    hours, minutes = divmod(total_minutes, 60)
    return f"{hours}:{minutes:02d}"


def _percentage(value: Any) -> str:
    try:
        number = float(value)
    except (TypeError, ValueError):
        return "-"
    if abs(number) <= 1.5:
        number *= 100
    return f"{number:.2f}%"


def _remove_shape(shape: Any) -> None:
    element = shape._element
    element.getparent().remove(element)


def _bring_to_front(shape: Any) -> None:
    element = shape._element
    parent = element.getparent()
    parent.remove(element)
    parent.append(element)


def _replace_picture(
    slide: Any,
    picture_names: str | Sequence[str],
    image_path: str,
    new_name: str,
    padding_inches: float = 0.02,
    top_padding_inches: float | None = None,
) -> Any:
    """Replace a template slot and preserve the source image aspect ratio."""
    old_picture = _find_by_names(slide, picture_names)
    padding = Inches(padding_inches)
    top_padding = Inches(
        padding_inches if top_padding_inches is None else top_padding_inches
    )
    box_left = old_picture.left + padding
    box_top = old_picture.top + top_padding
    box_width = max(1, old_picture.width - (2 * padding))
    box_height = max(1, old_picture.height - top_padding - padding)

    with Image.open(image_path) as source_image:
        image_width, image_height = source_image.size

    if image_width <= 0 or image_height <= 0:
        raise ValueError(f"Ukuran gambar tidak valid: {image_path}")

    scale = min(box_width / image_width, box_height / image_height)
    target_width = max(1, int(round(image_width * scale)))
    target_height = max(1, int(round(image_height * scale)))
    target_left = box_left + int((box_width - target_width) / 2)
    target_top = box_top + int((box_height - target_height) / 2)

    picture = slide.shapes.add_picture(
        str(image_path),
        target_left,
        target_top,
        width=target_width,
        height=target_height,
    )
    picture.name = new_name
    _remove_shape(old_picture)
    return picture


def _set_cell_border(cell: Any, color: str, width_points: float = 1.0) -> None:
    properties = cell._tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        tag = qn(f"a:{edge}")
        line = properties.find(tag)
        if line is None:
            line = OxmlElement(f"a:{edge}")
            properties.append(line)
        for child in list(line):
            line.remove(child)
        line.set("w", str(int(width_points * 12700)))
        line.set("cap", "flat")
        line.set("cmpd", "sng")
        line.set("algn", "ctr")

        solid_fill = OxmlElement("a:solidFill")
        rgb = OxmlElement("a:srgbClr")
        rgb.set("val", color)
        solid_fill.append(rgb)
        line.append(solid_fill)

        dash = OxmlElement("a:prstDash")
        dash.set("val", "solid")
        line.append(dash)


def _normalized_table(data: dict[str, Any]) -> tuple[list[str], list[list[str]]]:
    headers = [str(value or "-").strip() or "-" for value in data.get("headers", [])]
    rows_raw = data.get("rows", [])
    if not headers:
        raise ValueError("Native table harus mempunyai minimal satu header")

    rows: list[list[str]] = []
    for raw_row in rows_raw:
        values = list(raw_row) if isinstance(raw_row, (list, tuple)) else [raw_row]
        normalized = [
            str(value if value not in (None, "") else "-").strip() or "-"
            for value in values
        ]
        normalized = (normalized + (["-"] * len(headers)))[: len(headers)]
        if any(value != "-" for value in normalized):
            rows.append(normalized)
    return headers, rows


def _alignment(value: str) -> PP_ALIGN:
    if value == "left":
        return PP_ALIGN.LEFT
    if value == "right":
        return PP_ALIGN.RIGHT
    return PP_ALIGN.CENTER


def _replace_with_native_table(
    slide: Any,
    slot_names: str | Sequence[str],
    table_data: dict[str, Any],
    new_name: str,
    style_name: str,
) -> Any:
    slot = _find_by_names(slide, slot_names)
    left, top, width, height = slot.left, slot.top, slot.width, slot.height
    headers, rows = _normalized_table(table_data)
    row_count = len(rows) + 1
    column_count = len(headers)
    style = TABLE_STYLES[style_name]
    effective_font_size = float(style["font_size"])
    if len(rows) > 12:
        effective_font_size = max(7.0, effective_font_size - 1.5)
    elif len(rows) > 9:
        effective_font_size = max(7.5, effective_font_size - 0.75)
    vertical_margin = 0.006 if len(rows) > 9 else 0.012

    table_shape = slide.shapes.add_table(
        row_count,
        column_count,
        left,
        top,
        width,
        height,
    )
    table_shape.name = new_name
    table = table_shape.table

    widths = tuple(style["widths"])
    if len(widths) != column_count:
        widths = tuple(1 / column_count for _ in range(column_count))
    assigned_width = 0
    for index, fraction in enumerate(widths):
        column_width = width - assigned_width if index == column_count - 1 else int(width * fraction)
        table.columns[index].width = column_width
        assigned_width += column_width

    header_height = int(height * (1.2 / (len(rows) + 1.2)))
    data_height = int((height - header_height) / max(1, len(rows)))
    table.rows[0].height = header_height
    for row_index in range(1, row_count):
        table.rows[row_index].height = (
            height - header_height - (data_height * (len(rows) - 1))
            if row_index == row_count - 1
            else data_height
        )

    all_rows = [headers, *rows]
    alignments = tuple(style["alignments"])
    for row_index, values in enumerate(all_rows):
        for column_index, value in enumerate(values):
            cell = table.cell(row_index, column_index)
            cell.fill.solid()
            fill_color = (
                style["header"]
                if row_index == 0
                else ("F3F6FA" if row_index % 2 == 0 else "FFFFFF")
            )
            cell.fill.fore_color.rgb = RGBColor.from_string(fill_color)
            cell.margin_left = Inches(0.025)
            cell.margin_right = Inches(0.025)
            cell.margin_top = Inches(vertical_margin)
            cell.margin_bottom = Inches(vertical_margin)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            _set_cell_border(cell, style["border"])

            frame = cell.text_frame
            frame.clear()
            frame.word_wrap = True
            paragraph = frame.paragraphs[0]
            paragraph.alignment = _alignment(
                "center" if row_index == 0 else alignments[column_index]
            )
            run = paragraph.add_run()
            run.text = value
            run.font.name = "Arial"
            run.font.size = Pt(effective_font_size + (0.5 if row_index == 0 else 0))
            run.font.bold = row_index == 0
            run.font.color.rgb = RGBColor.from_string("FFFFFF" if row_index == 0 else "000000")

    _remove_shape(slot)
    return table_shape


def _render_table_or_legacy_image(
    slide: Any,
    slot_names: str | Sequence[str],
    table_data: dict[str, Any],
    table_key: str,
    legacy_tables: dict[str, str],
    legacy_key: str,
    new_name: str,
    style_name: str,
) -> Any:
    native_data = table_data.get(table_key)
    if isinstance(native_data, dict) and native_data.get("headers"):
        return _replace_with_native_table(
            slide,
            slot_names,
            native_data,
            new_name,
            style_name,
        )

    legacy_path = legacy_tables.get(legacy_key)
    if not legacy_path:
        raise ValueError(
            f"Payload tidak mempunyai table_data.{table_key} atau tables.{legacy_key}"
        )
    return _replace_picture(slide, slot_names, legacy_path, new_name)


def _update_common_header(slide: Any, header_label: str, total_ticket: Any) -> None:
    try:
        target = _find_by_text(slide, "Total:")
        _set_text(target, f"{header_label}  |  Total: {int(float(total_ticket))} TT")
    except (KeyError, TypeError, ValueError):
        pass


def _render_report_ppt(
    payload: dict[str, Any],
    template_path: Path,
    output_path: Path,
    report_type: str,
) -> Path:
    template_path = template_path.resolve()
    output_path = output_path.resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    prs = Presentation(template_path)
    if len(prs.slides) != 4:
        raise RuntimeError("Template PPT production harus memiliki tepat 4 slide")

    period = payload["period_label"]
    period_short = payload.get("period_short", period)
    is_weekly = report_type.upper() == "WEEKLY"
    report_label = "Weekly" if is_weekly else "Monthly"
    header_label = (
        payload.get("week_label", "WEEKLY")
        if is_weekly
        else payload.get("month_label") or period_short
    )
    kpi = payload["kpi"]
    sla = payload["sla"]
    charts = payload["charts"]
    legacy_tables = payload.get("tables") or {}
    table_data = payload.get("table_data") or {}
    narrative = payload["narrative"]

    slide1 = prs.slides[0]
    _set_text(
        _find_by_text(slide1, "Monthly Performance Report", exact=True),
        f"{report_label} Performance Report",
    )
    _set_text(_find_by_text(slide1, "Juny 2026", exact=True), period_short)

    slide2 = prs.slides[1]
    _update_common_header(slide2, header_label, kpi["total_ticket"])
    _set_text(_find_by_text(slide2, "490", exact=True), int(float(kpi["total_ticket"])))
    _set_text(_find_by_text(slide2, "363", exact=True), int(float(kpi["ticket_down"])))
    _set_text(_find_by_text(slide2, "127", exact=True), int(float(kpi["ticket_others"])))
    _set_text(_find_by_text(slide2, "3:57", exact=True), _decimal_hours(kpi["mttr_all"]))
    _set_text(_find_by_text(slide2, "3:20", exact=True), _decimal_hours(kpi["mttr_down"]))
    _set_text(_find_by_name(slide2, "Text 21"), f"All Ticket - {report_label} Period")
    _set_text(_find_by_name(slide2, "Text 22"), f"DOWN - {report_label} Period")
    _replace_picture(
        slide2,
        ("PPT_SLOT_TICKET_CATEGORY", "Picture 37"),
        charts["ticket_category"],
        "PPT_ASSET_TICKET_CATEGORY",
    )
    _render_table_or_legacy_image(
        slide2,
        ("PPT_SLOT_ALL_TICKET_TABLE", "Picture 39"),
        table_data,
        "all_ticket",
        legacy_tables,
        "all_ticket_table",
        "PPT_TABLE_ALL_TICKET",
        "all_ticket",
    )
    _render_table_or_legacy_image(
        slide2,
        ("PPT_SLOT_DOWN_TICKET_TABLE", "Picture 40"),
        table_data,
        "down_ticket",
        legacy_tables,
        "down_ticket_table",
        "PPT_TABLE_DOWN_TICKET",
        "down_ticket",
    )
    _replace_picture(
        slide2,
        ("PPT_SLOT_TREND_ALL", "Picture 41"),
        charts["trend_all"],
        "PPT_ASSET_TREND_ALL",
    )
    _replace_picture(
        slide2,
        ("PPT_SLOT_TREND_DOWN", "Picture 42"),
        charts["trend_down"],
        "PPT_ASSET_TREND_DOWN",
    )
    donut_total2 = _find_by_name(slide2, "TextBox 38")
    _set_text(donut_total2, int(float(kpi["total_ticket"])))
    _bring_to_front(donut_total2)

    slide3 = prs.slides[2]
    _update_common_header(slide3, header_label, kpi["total_ticket"])
    _set_text(_find_by_text(slide3, "Top long contributor TT"), f"Top Long Contributor TT - {period_short} (DOWN)")
    _set_text(_find_by_text(slide3, "Average Each Contributor"), "Average Each Contributor (DOWN)")
    _replace_picture(
        slide3,
        ("PPT_SLOT_LONG_CONTRIBUTOR_CHART", "Picture 22"),
        charts["long_contributor"],
        "PPT_ASSET_LONG_CONTRIBUTOR_CHART",
    )
    _replace_picture(
        slide3,
        ("PPT_SLOT_AVG_CONTRIBUTOR_CHART", "Picture 21"),
        charts["average_contributor"],
        "PPT_ASSET_AVG_CONTRIBUTOR_CHART",
    )
    _render_table_or_legacy_image(
        slide3,
        ("PPT_SLOT_LONG_CONTRIBUTOR_TABLE", "Picture 18"),
        table_data,
        "long_contributor",
        legacy_tables,
        "long_contributor_table",
        "PPT_TABLE_LONG_CONTRIBUTOR",
        "long_contributor",
    )
    _render_table_or_legacy_image(
        slide3,
        ("PPT_SLOT_PENDING_CATEGORY_TABLE", "Picture 20"),
        table_data,
        "pending_category",
        legacy_tables,
        "pending_category_table",
        "PPT_TABLE_PENDING_CATEGORY",
        "pending_category",
    )
    _render_table_or_legacy_image(
        slide3,
        ("PPT_SLOT_TRAVEL_TABLE", "Picture 16"),
        table_data,
        "travel_summary",
        legacy_tables,
        "travel_summary_table",
        "PPT_TABLE_TRAVEL_SUMMARY",
        "travel_summary",
    )
    _replace_picture(
        slide3,
        ("PPT_SLOT_TRAVEL_CATEGORY", "Picture 14"),
        charts["travel_category"],
        "PPT_ASSET_TRAVEL_CATEGORY",
        top_padding_inches=0.28,
    )
    donut_total3 = _find_by_name(slide3, "TextBox 15")
    _set_text(donut_total3, int(float(kpi["total_ticket"])))
    _bring_to_front(donut_total3)

    slide4 = prs.slides[3]
    _set_text(_find_by_text(slide4, "FE Resolution Threshold"), "Field Engineer  |  SLA - Highlights & Operational Concerns")
    _set_text(_find_by_text(slide4, "Jun 2026", exact=True), period_short)
    _set_text(_find_by_text(slide4, "Highlighted, Top Ten"), "Top 10 Longest MTTR Bersih")
    _set_text(_find_by_text(slide4, "Threshold FE Resolution Time", exact=True), "SLA Achievement Summary")
    obsolete_detail_title = _find_by_text(slide4, "Trip ticket >1 onsite", exact=True)
    achievement = (
        f"Average MTTR Bersih: {float(sla['average_mttr']):.2f} jam  |  "
        f"Total SLA: {_percentage(sla['total_achievement'])}"
    )
    _set_text(_find_by_text(slide4, "Average ALL TT Achievement"), achievement)
    _render_table_or_legacy_image(
        slide4,
        ("PPT_SLOT_SLA_SUMMARY", "Picture 63"),
        table_data,
        "sla_summary",
        legacy_tables,
        "sla_summary_table",
        "PPT_TABLE_SLA_SUMMARY",
        "sla_summary",
    )
    obsolete_detail_picture = _find_by_name(slide4, "Picture 84")
    _remove_shape(obsolete_detail_title)
    _remove_shape(obsolete_detail_picture)
    _render_table_or_legacy_image(
        slide4,
        ("PPT_SLOT_TOP10", "Picture 17"),
        table_data,
        "top10",
        legacy_tables,
        "top10_table",
        "PPT_TABLE_TOP10",
        "top10",
    )
    concern_shape = _find_by_text(slide4, "TT Duration is calculated manually")
    improvement_shape = _find_by_text(slide4, "Automation using Agentic AI")
    _set_text(concern_shape, f"⚠  {narrative['operational_concern']}")
    _set_text(improvement_shape, f"🚀  {narrative['improvement']}")
    _set_font_size(concern_shape, 12)
    _set_font_size(improvement_shape, 12)

    prs.save(output_path)
    return output_path


def render_weekly_ppt(payload: dict[str, Any], template_path: Path, output_path: Path) -> Path:
    return _render_report_ppt(payload, template_path, output_path, "WEEKLY")


def render_monthly_ppt(payload: dict[str, Any], template_path: Path, output_path: Path) -> Path:
    return _render_report_ppt(payload, template_path, output_path, "MONTHLY")
