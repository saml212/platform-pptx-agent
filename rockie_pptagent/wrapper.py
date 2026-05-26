"""Small, no-network PowerPoint renderer for Rockie tenant runtimes."""

from __future__ import annotations

from pathlib import Path
from zipfile import BadZipFile, ZipFile

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Pt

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

    _add_title_slide(prs, title, prompt)
    for idx in range(1, slide_count):
        finding = findings[idx - 1] if idx - 1 < len(findings) else {}
        _add_content_slide(prs, idx + 1, finding, prompt)

    prs.save(output)
    _verify_pptx(output)
    return {"ok": True, "output_path": str(output), "slide_count": slide_count, "warnings": []}


def _add_title_slide(prs: Presentation, title: str, prompt: str) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = title
    subtitle = slide.placeholders[1] if len(slide.placeholders) > 1 else None
    if subtitle is not None:
        subtitle.text = prompt[:240]
    _style_slide(slide)


def _add_content_slide(prs: Presentation, number: int, finding: dict, prompt: str) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    heading = str(finding.get("title") or f"Finding {number}")
    body = str(finding.get("summary") or finding.get("body") or prompt[:280])
    slide.shapes.title.text = heading[:120]
    body_shape = slide.placeholders[1] if len(slide.placeholders) > 1 else None
    if body_shape is not None:
        body_shape.text = body
    _style_slide(slide)


def _style_slide(slide) -> None:
    background = slide.background.fill
    background.solid()
    background.fore_color.rgb = RGBColor(0xFA, 0xF5, 0xE7)
    for shape in slide.shapes:
        if not getattr(shape, "has_text_frame", False):
            continue
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.name = "Space Grotesk"
                run.font.size = run.font.size or Pt(22)
                run.font.color.rgb = RGBColor(0x1F, 0x1A, 0x17)


def _verify_pptx(path: Path) -> None:
    try:
        with ZipFile(path) as zf:
            names = set(zf.namelist())
    except BadZipFile as exc:
        raise ValueError(f"output is not a valid pptx package: {exc}") from exc
    if "[Content_Types].xml" not in names or "ppt/presentation.xml" not in names:
        raise ValueError("output missing required pptx package parts")
