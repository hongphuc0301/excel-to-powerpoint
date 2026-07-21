from __future__ import annotations

import io
from dataclasses import dataclass

from pptx import Presentation
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.util import Inches, Pt


@dataclass(frozen=True)
class BuiltinTemplate:
    key: str
    name: str
    description: str


BUILTIN_TEMPLATES: tuple[BuiltinTemplate, ...] = (
    BuiltinTemplate("none", "Generator default", "Dung style generator noi bo, khong can template."),
    BuiltinTemplate("modern_blue", "Modern Blue", "Toi gian, corporate, hop bao cao va training."),
    BuiltinTemplate("dark_gradient", "Dark Gradient", "Nen toi hien dai, phu hop pitch deck va san pham."),
    BuiltinTemplate("warm_education", "Warm Education", "Am ap, than thien, phu hop bai hoc va tu vung."),
    BuiltinTemplate("clean_green", "Clean Green", "Sach, nhe, phu hop noi dung wellness va business."),
)


def available_builtin_templates() -> list[str]:
    return [template.name for template in BUILTIN_TEMPLATES]


def get_builtin_template_by_name(name: str) -> BuiltinTemplate:
    for template in BUILTIN_TEMPLATES:
        if template.name == name:
            return template
    return BUILTIN_TEMPLATES[0]


def create_builtin_template_bytes(key: str) -> bytes | None:
    if key == "none":
        return None

    styles = {
        "modern_blue": {
            "bg": (245, 248, 252),
            "title": (15, 40, 77),
            "body": (42, 54, 71),
            "accent": (34, 111, 245),
            "soft": (224, 235, 255),
        },
        "dark_gradient": {
            "bg": (18, 24, 38),
            "title": (248, 250, 252),
            "body": (226, 232, 240),
            "accent": (125, 92, 255),
            "soft": (45, 55, 89),
        },
        "warm_education": {
            "bg": (255, 248, 236),
            "title": (119, 55, 23),
            "body": (70, 48, 33),
            "accent": (239, 132, 64),
            "soft": (255, 230, 198),
        },
        "clean_green": {
            "bg": (244, 250, 247),
            "title": (22, 77, 62),
            "body": (43, 58, 53),
            "accent": (35, 166, 119),
            "soft": (215, 242, 232),
        },
    }
    style = styles.get(key)
    if not style:
        return None

    presentation = Presentation()
    presentation.slide_width = Inches(13.333)
    presentation.slide_height = Inches(7.5)
    blank = presentation.slide_layouts[6]

    cover = presentation.slides.add_slide(blank)
    _apply_background(cover, style["bg"])
    _add_decor(cover, style)
    _add_textbox(cover, "Deck Title", 0.8, 1.3, 8.8, 1.2, style["title"], 44, bold=True)
    _add_textbox(cover, "Generated from your data", 0.85, 2.55, 6.8, 0.5, style["body"], 20)
    _add_pill(cover, "Auto PowerPoint Template", 0.85, 5.85, 3.3, 0.45, style["accent"])

    body = presentation.slides.add_slide(blank)
    _apply_background(body, style["bg"])
    _add_decor(body, style)
    _add_textbox(body, "Slide Title", 0.7, 0.45, 8.9, 0.7, style["title"], 34, bold=True)
    _add_textbox(body, "Subtitle / note", 0.78, 1.22, 6.8, 0.35, style["body"], 15)
    _add_card(body, 0.75, 2.0, 5.75, 3.8, style)
    _add_card(body, 6.85, 2.0, 5.75, 3.8, style)
    _add_textbox(body, "Main point", 1.1, 2.35, 4.9, 0.65, style["title"], 24, bold=True)
    _add_textbox(body, "Supporting detail", 1.1, 3.25, 4.9, 1.7, style["body"], 18)
    _add_textbox(body, "Example", 7.2, 2.35, 4.9, 0.65, style["title"], 24, bold=True)
    _add_textbox(body, "Additional context", 7.2, 3.25, 4.9, 1.7, style["body"], 18)

    buffer = io.BytesIO()
    presentation.save(buffer)
    return buffer.getvalue()


def _rgb(value: tuple[int, int, int]):
    from pptx.dml.color import RGBColor

    return RGBColor(*value)


def _apply_background(slide, color: tuple[int, int, int]) -> None:
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = _rgb(color)


def _add_decor(slide, style: dict[str, tuple[int, int, int]]) -> None:
    accent = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL, Inches(10.4), Inches(-1.0), Inches(3.8), Inches(3.8))
    accent.fill.solid()
    accent.fill.fore_color.rgb = _rgb(style["accent"])
    accent.fill.transparency = 0.18
    accent.line.fill.background()
    soft = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(8.6), Inches(5.95), Inches(4.2), Inches(0.8))
    soft.fill.solid()
    soft.fill.fore_color.rgb = _rgb(style["soft"])
    soft.fill.transparency = 0.15
    soft.line.fill.background()


def _add_textbox(slide, text: str, left: float, top: float, width: float, height: float, color: tuple[int, int, int], size: int, bold: bool = False) -> None:
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    frame = box.text_frame
    frame.clear()
    paragraph = frame.paragraphs[0]
    paragraph.text = text
    paragraph.font.name = "Aptos"
    paragraph.font.size = Pt(size)
    paragraph.font.bold = bold
    paragraph.font.color.rgb = _rgb(color)


def _add_card(slide, left: float, top: float, width: float, height: float, style: dict[str, tuple[int, int, int]]) -> None:
    card = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    card.fill.solid()
    card.fill.fore_color.rgb = _rgb(style["soft"])
    card.fill.transparency = 0.08
    card.line.color.rgb = _rgb(style["accent"])
    card.line.transparency = 0.65


def _add_pill(slide, text: str, left: float, top: float, width: float, height: float, color: tuple[int, int, int]) -> None:
    pill = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    pill.fill.solid()
    pill.fill.fore_color.rgb = _rgb(color)
    pill.line.fill.background()
    _add_textbox(slide, text, left + 0.18, top + 0.08, width - 0.36, height - 0.08, (255, 255, 255), 12, bold=True)
