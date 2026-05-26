"""Small, no-network PowerPoint renderer for Rockie tenant runtimes."""

from __future__ import annotations

from pathlib import Path
from zipfile import BadZipFile, ZipFile

from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

MAX_SLIDES = 30


def render_presentation(request: dict, output_path: str | Path) -> dict:
    prompt = str(request.get("prompt") or "").strip()
    if not prompt:
        raise ValueError("request.prompt is required")
    slide_count = int(request.get("slide_count") or 5)
    if slide_count < 1 or slide_count > MAX_SLIDES:
        raise ValueError(f"slide_count must be between 1 and {MAX_SLIDES}")

    output = Path(output_path)
    if output.suffix.lower() != ".pptx":
        raise ValueError("output path must end in .pptx")
    output.parent.mkdir(parents=True, exist_ok=True)

    prs = Presentation(str(request["template_path"])) if request.get("template_path") else Presentation()
    title = str(request.get("title") or "Rockie Findings")
    findings = request.get("findings") if isinstance(request.get("findings"), list) else []
    theme = request.get("theme") if isinstance(request.get("theme"), dict) else {}
    charts = request.get("charts") if isinstance(request.get("charts"), list) else []
    tables = request.get("tables") if isinstance(request.get("tables"), list) else []

    _add_title_slide(prs, title, prompt, theme)
    for idx in range(1, slide_count):
        finding = findings[idx - 1] if idx - 1 < len(findings) else {}
        chart = charts[idx - 1] if idx - 1 < len(charts) else None
        table = tables[idx - 1] if idx - 1 < len(tables) else None
        _add_content_slide(prs, idx + 1, finding, prompt, theme, chart=chart, table=table)

    prs.save(output)
    _verify_pptx(output)
    return {"ok": True, "output_path": str(output), "slide_count": slide_count, "warnings": []}


def _add_title_slide(prs: Presentation, title: str, prompt: str, theme: dict) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = title
    subtitle = slide.placeholders[1] if len(slide.placeholders) > 1 else None
    if subtitle is not None:
        subtitle.text = prompt[:240]
    _style_slide(slide, theme)


def _add_content_slide(
    prs: Presentation,
    number: int,
    finding: dict,
    prompt: str,
    theme: dict,
    *,
    chart: dict | None = None,
    table: dict | None = None,
) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    heading = str(finding.get("title") or f"Finding {number}")
    body = str(finding.get("summary") or finding.get("body") or prompt[:280])
    slide.shapes.title.text = heading[:120]
    body_shape = slide.placeholders[1] if len(slide.placeholders) > 1 else None
    if body_shape is not None:
        body_shape.text = body
    if table:
        _add_table(slide, table)
    if chart:
        _add_chart(slide, chart)
    _style_slide(slide, theme)


def _add_table(slide, table_spec: dict) -> None:
    headers = table_spec.get("headers") or []
    rows = table_spec.get("rows") or []
    if not headers or not rows:
        return
    shape = slide.shapes.add_table(
        len(rows) + 1,
        len(headers),
        Inches(0.7),
        Inches(3.35),
        Inches(8.6),
        Inches(1.8),
    )
    table = shape.table
    for col, header in enumerate(headers):
        table.cell(0, col).text = str(header)
    for row_idx, row in enumerate(rows[:5], start=1):
        for col_idx, value in enumerate(row[: len(headers)]):
            table.cell(row_idx, col_idx).text = str(value)


def _add_chart(slide, chart_spec: dict) -> None:
    categories = chart_spec.get("categories") or []
    values = chart_spec.get("values") or []
    if not categories or not values:
        return
    chart_data = CategoryChartData()
    chart_data.categories = [str(v) for v in categories]
    chart_data.add_series(chart_spec.get("name") or "Series", [float(v) for v in values])
    chart_type = {
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "line": XL_CHART_TYPE.LINE,
    }.get(chart_spec.get("type"), XL_CHART_TYPE.COLUMN_CLUSTERED)
    slide.shapes.add_chart(
        chart_type,
        Inches(0.8),
        Inches(3.25),
        Inches(8.4),
        Inches(2.2),
        chart_data,
    )


def _style_slide(slide, theme: dict) -> None:
    bg = _hex_color(str(theme.get("background") or "#FAF5E7"), RGBColor(0xFA, 0xF5, 0xE7))
    fg = _hex_color(str(theme.get("foreground") or "#1F1A17"), RGBColor(0x1F, 0x1A, 0x17))
    background = slide.background.fill
    background.solid()
    background.fore_color.rgb = bg
    for shape in slide.shapes:
        if not getattr(shape, "has_text_frame", False):
            continue
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.name = str(theme.get("heading_font") or "Space Grotesk")
                run.font.size = run.font.size or Pt(22)
                run.font.color.rgb = fg


def _hex_color(value: str, fallback: RGBColor) -> RGBColor:
    raw = value.strip().lstrip("#")
    if len(raw) != 6:
        return fallback
    try:
        return RGBColor(int(raw[0:2], 16), int(raw[2:4], 16), int(raw[4:6], 16))
    except ValueError:
        return fallback


def _verify_pptx(path: Path) -> None:
    try:
        with ZipFile(path) as zf:
            names = set(zf.namelist())
    except BadZipFile as exc:
        raise ValueError(f"output is not a valid pptx package: {exc}") from exc
    if "[Content_Types].xml" not in names or "ppt/presentation.xml" not in names:
        raise ValueError("output missing required pptx package parts")
