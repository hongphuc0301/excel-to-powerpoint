from __future__ import annotations

import io
from dataclasses import dataclass

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

try:
    from src.generator import add_click_reveal_groups, add_slide_transition
except ImportError:
    from generator import add_click_reveal_groups, add_slide_transition


@dataclass(frozen=True)
class BuiltinTemplate:
    key: str
    name: str
    description: str
    category: str = "Tổng hợp"
    has_animations: bool = False
    recommended_rows_per_slide: int = 1


BUILTIN_TEMPLATES: tuple[BuiltinTemplate, ...] = (
    BuiltinTemplate("none", "Generator default", "Dùng style generator nội bộ, không cần template.", "Tổng hợp", False, 1),
    BuiltinTemplate(
        "jp_sakura_flashcard",
        "Nhật Ngữ · Thẻ Từ Vựng Sakura",
        "Học từ vựng Nhật (Kanji → bấm hiện Cách đọc → Nghĩa → Câu ví dụ). Có hiệu ứng chuyển slide Fade & mở đáp án theo click.",
        "Giảng dạy · Tiếng Nhật",
        True,
        1,
    ),
    BuiltinTemplate(
        "jp_kanji_study",
        "Nhật Ngữ · Phân Tích Kanji",
        "Ô luyện viết chữ Hán lớn + mã màu Onyomi / Kunyomi / Hán Việt / Từ ghép. Chuyển slide Push & mở từng phần khi click.",
        "Giảng dạy · Tiếng Nhật",
        True,
        1,
    ),
    BuiltinTemplate(
        "en_flashcard_quiz",
        "Tiếng Anh · Flashcard Phản Xạ",
        "Học từ vựng Anh (Từ + phiên âm IPA → bấm mở Nghĩa tiếng Việt → Câu ví dụ & ghi chú). Có hiệu ứng Fade & click-to-reveal.",
        "Giảng dạy · Tiếng Anh",
        True,
        1,
    ),
    BuiltinTemplate(
        "vocab_picture_card",
        "Từ Vựng Kèm Hình Minh Họa",
        "Bố cục 2 bên: bên trái là Từ vựng + Cách đọc/IPA + Nghĩa + Ví dụ (mở theo click), bên phải dành riêng khung lớn chèn hình ảnh minh họa.",
        "Giảng dạy · Hình ảnh",
        True,
        1,
    ),
    BuiltinTemplate(
        "vocab_grid_6",
        "Ôn Tập · Lưới 6 Từ / Slide",
        "6 thẻ từ vựng gọn gàng (3×2) cho ôn tập cả lớp, bấm hiện lần lượt từng thẻ 01→06. Khuyên dùng với Số dòng/slide = 6.",
        "Giảng dạy · Ôn tập",
        True,
        6,
    ),
    BuiltinTemplate(
        "classroom_quiz_4",
        "Trắc Nghiệm · 4 Đáp Án A/B/C/D",
        "Nền tối Quiz Show nổi bật với câu hỏi, 4 thẻ đáp án A/B/C/D và thanh Đáp án đúng ẩn sẵn (bấm click để mở).",
        "Giảng dạy · Trắc nghiệm",
        True,
        1,
    ),
    BuiltinTemplate(
        "modern_blue",
        "Modern Blue",
        "Tối giản, chuyên nghiệp — hợp báo cáo, đào tạo và so sánh 2 cột.",
        "Tổng hợp",
        False,
        1,
    ),
    BuiltinTemplate(
        "dark_gradient",
        "Dark Midnight",
        "Nền tối hiện đại, độ tương phản cao — hợp pitch deck và sản phẩm.",
        "Tổng hợp",
        False,
        1,
    ),
    BuiltinTemplate(
        "warm_education",
        "Warm Education",
        "Ấm áp, dễ đọc — hợp bài giảng, ghi chú và tài liệu học tập.",
        "Giảng dạy · Tổng hợp",
        False,
        1,
    ),
    BuiltinTemplate(
        "clean_green",
        "Clean Green",
        "Sạch, nhẹ nhàng — hợp nội dung giáo dục, y tế và kinh doanh.",
        "Tổng hợp",
        False,
        1,
    ),
)


def available_builtin_templates() -> list[str]:
    return [template.name for template in BUILTIN_TEMPLATES]


def get_builtin_template_by_name(name: str) -> BuiltinTemplate:
    for template in BUILTIN_TEMPLATES:
        if template.name == name:
            return template
    return BUILTIN_TEMPLATES[0]


def get_builtin_template_by_key(key: str) -> BuiltinTemplate | None:
    for template in BUILTIN_TEMPLATES:
        if template.key == key:
            return template
    return None


def _new_widescreen_presentation() -> tuple[Presentation, object]:
    presentation = Presentation()
    presentation.slide_width = Inches(13.333)
    presentation.slide_height = Inches(7.5)
    return presentation, presentation.slide_layouts[6]


def _save_presentation(presentation: Presentation) -> bytes:
    buffer = io.BytesIO()
    presentation.save(buffer)
    return buffer.getvalue()


def _rgb(value: tuple[int, int, int]) -> RGBColor:
    return RGBColor(*value)


def _disable_shadow(shape) -> None:
    shape.shadow.inherit = False
    sp_pr = shape._element.spPr
    existing = sp_pr.find(qn("a:effectLst"))
    if existing is not None:
        sp_pr.remove(existing)
    sp_pr.append(OxmlElement("a:effectLst"))


def _apply_background(slide, color: tuple[int, int, int]) -> None:
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = _rgb(color)


def _add_flat_rect(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    color: tuple[int, int, int],
    border_color: tuple[int, int, int] | None = None,
):
    rect = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.RECTANGLE,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
    )
    rect.fill.solid()
    rect.fill.fore_color.rgb = _rgb(color)
    if border_color:
        rect.line.color.rgb = _rgb(border_color)
        rect.line.width = Pt(1.0)
    else:
        rect.line.fill.background()
    _disable_shadow(rect)
    return rect


def _add_rounded_box(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_color: tuple[int, int, int],
    border_color: tuple[int, int, int] | None = None,
    border_pt: float = 1.0,
    radius: float = 0.04,
):
    shape = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
    )
    if len(shape.adjustments) > 0:
        shape.adjustments[0] = radius
    shape.fill.solid()
    shape.fill.fore_color.rgb = _rgb(fill_color)
    if border_color:
        shape.line.color.rgb = _rgb(border_color)
        shape.line.width = Pt(border_pt)
    else:
        shape.line.fill.background()
    _disable_shadow(shape)
    return shape


def _add_textbox(
    slide,
    text: str,
    left: float,
    top: float,
    width: float,
    height: float,
    color: tuple[int, int, int],
    size: int,
    bold: bool = False,
    line_spacing: float = 1.18,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    v_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    font_name: str = "Aptos",
):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.vertical_anchor = v_anchor
    frame.margin_left = Inches(0.06)
    frame.margin_right = Inches(0.06)
    frame.margin_top = Inches(0.04)
    frame.margin_bottom = Inches(0.04)
    paragraph = frame.paragraphs[0]
    paragraph.text = text
    paragraph.alignment = align
    paragraph.line_spacing = line_spacing
    paragraph.font.name = font_name
    paragraph.font.size = Pt(size)
    paragraph.font.bold = bold
    paragraph.font.color.rgb = _rgb(color)
    return box


def _add_card(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    style: dict[str, tuple[int, int, int]],
    accent_key: str = "accent",
):
    card = _add_rounded_box(
        slide, left, top, width, height, style["surface"], style["border"], border_pt=1.0, radius=0.035
    )
    bar = _add_flat_rect(slide, left + 0.35, top + 0.22, 0.65, 0.06, style[accent_key])
    return card, bar


# --- Specialized Teaching & Vocabulary Templates ---


def _build_jp_sakura_flashcard() -> bytes:
    """Japanese Vocabulary Flashcard with Sakura aesthetic & Click-to-Reveal answers."""
    presentation, blank = _new_widescreen_presentation()
    bg = (255, 249, 247)
    surface = (255, 255, 255)
    soft_pink = (253, 241, 245)
    border = (244, 214, 224)
    crimson = (190, 24, 93)
    sakura = (236, 72, 153)
    ink = (30, 41, 59)
    muted = (100, 116, 139)

    # Cover
    cover = presentation.slides.add_slide(blank)
    _apply_background(cover, bg)
    _add_flat_rect(cover, 0.0, 0.0, 0.28, 7.5, crimson)
    _add_flat_rect(cover, 9.5, 0.0, 3.833, 7.5, soft_pink)
    _add_flat_rect(cover, 9.5, 0.0, 0.03, 7.5, border)
    _add_textbox(cover, "Từ vựng Tiếng Nhật", 0.95, 2.0, 8.1, 1.6, ink, 44, bold=True)
    _add_textbox(cover, "Thẻ học tương tác · Nhấn chuột để mở cách đọc & nghĩa", 0.98, 3.8, 7.8, 0.7, muted, 19)
    _add_flat_rect(cover, 0.98, 4.75, 1.5, 0.07, sakura)
    add_slide_transition(cover, kind="fade", speed="med")

    # Body (Flashcard with 3-step Click-to-Reveal)
    body = presentation.slides.add_slide(blank)
    _apply_background(body, bg)
    _add_flat_rect(body, 0.0, 0.0, 13.333, 0.09, crimson)
    _add_textbox(body, "Từ vựng:", 0.65, 0.30, 2.2, 0.4, crimson, 15, bold=True)

    # Hero Word Card (always visible immediately)
    _add_rounded_box(body, 0.65, 0.80, 10.65, 2.65, surface, border, border_pt=1.25, radius=0.05)
    reading_box = _add_textbox(
        body, "ゆうびんきょく", 1.0, 0.98, 9.95, 0.65, crimson, 24, bold=True, align=PP_ALIGN.CENTER, v_anchor=MSO_ANCHOR.MIDDLE
    )
    _add_textbox(
        body, "郵便局", 1.0, 1.65, 9.95, 1.55, ink, 54, bold=True, align=PP_ALIGN.CENTER, v_anchor=MSO_ANCHOR.MIDDLE
    )

    # Click 2: Meaning card
    meaning_card = _add_rounded_box(body, 0.65, 3.78, 5.85, 3.15, soft_pink, border, border_pt=1.25, radius=0.045)
    meaning_bar = _add_flat_rect(body, 0.98, 4.02, 0.7, 0.06, crimson)
    meaning_lbl = _add_textbox(body, "Nghĩa:", 0.98, 4.18, 2.2, 0.4, crimson, 14, bold=True)
    meaning_box = _add_textbox(
        body, "Bưu điện", 0.98, 4.68, 5.18, 1.95, ink, 30, bold=True, line_spacing=1.25
    )

    # Click 3: Example card
    ex_card = _add_rounded_box(body, 6.83, 3.78, 5.85, 3.15, surface, border, border_pt=1.25, radius=0.045)
    ex_bar = _add_flat_rect(body, 7.16, 4.02, 0.7, 0.06, sakura)
    ex_lbl = _add_textbox(body, "Ví dụ:", 7.16, 4.18, 2.2, 0.4, sakura, 14, bold=True)
    ex_jp_box = _add_textbox(
        body, "郵便局で手紙を出します。", 7.16, 4.65, 5.18, 1.05, ink, 21, bold=True, line_spacing=1.25
    )
    ex_vi_box = _add_textbox(
        body, "Tôi gửi thư ở bưu điện.", 7.16, 5.75, 5.18, 0.95, muted, 17, line_spacing=1.25
    )

    add_slide_transition(body, kind="fade", speed="med")
    add_click_reveal_groups(
        body,
        [
            [int(reading_box.shape_id)],
            [int(meaning_card.shape_id), int(meaning_bar.shape_id), int(meaning_lbl.shape_id), int(meaning_box.shape_id)],
            [int(ex_card.shape_id), int(ex_bar.shape_id), int(ex_lbl.shape_id), int(ex_jp_box.shape_id), int(ex_vi_box.shape_id)],
        ],
    )
    return _save_presentation(presentation)


def _build_jp_kanji_study() -> bytes:
    """Japanese Kanji Anatomy Slide with practice grid & color-coded On/Kun reveal."""
    presentation, blank = _new_widescreen_presentation()
    bg = (247, 249, 245)
    surface = (255, 255, 255)
    border = (214, 224, 212)
    indigo = (43, 76, 126)
    indigo_soft = (237, 243, 252)
    coral = (209, 73, 73)
    coral_soft = (253, 240, 240)
    matcha = (46, 125, 91)
    matcha_soft = (236, 248, 242)
    ink = (26, 38, 48)
    muted = (96, 114, 128)

    # Cover
    cover = presentation.slides.add_slide(blank)
    _apply_background(cover, bg)
    _add_flat_rect(cover, 0.0, 0.0, 0.28, 7.5, matcha)
    _add_flat_rect(cover, 9.5, 0.0, 3.833, 7.5, matcha_soft)
    _add_flat_rect(cover, 9.5, 0.0, 0.03, 7.5, border)
    _add_textbox(cover, "Luyện Chữ Hán · Kanji", 0.95, 2.0, 8.1, 1.6, ink, 44, bold=True)
    _add_textbox(cover, "Hán Việt · Âm On · Âm Kun · Từ ghép ứng dụng", 0.98, 3.8, 7.8, 0.7, muted, 19)
    _add_flat_rect(cover, 0.98, 4.75, 1.5, 0.07, indigo)
    add_slide_transition(cover, kind="push", speed="med")

    # Body
    body = presentation.slides.add_slide(blank)
    _apply_background(body, bg)
    _add_flat_rect(body, 0.0, 0.0, 13.333, 0.09, matcha)
    _add_textbox(body, "Kanji:", 0.65, 0.28, 2.0, 0.4, matcha, 15, bold=True)

    # Left Kanji Square with subtle cross-hair guide lines
    _add_rounded_box(body, 0.65, 0.85, 4.65, 4.65, surface, border, border_pt=1.5, radius=0.04)
    _add_flat_rect(body, 2.97, 1.05, 0.018, 4.25, (232, 238, 232))
    _add_flat_rect(body, 0.85, 3.17, 4.25, 0.018, (232, 238, 232))
    _add_textbox(
        body, "学", 0.85, 1.05, 4.25, 4.25, ink, 96, bold=True, align=PP_ALIGN.CENTER, v_anchor=MSO_ANCHOR.MIDDLE
    )

    # Click 1: Han-Viet badge below Kanji
    hv_card = _add_rounded_box(body, 0.65, 5.75, 4.65, 1.15, matcha_soft, border, border_pt=1.0, radius=0.08)
    hv_lbl = _add_textbox(body, "Hán Việt:", 0.88, 5.84, 1.6, 0.35, matcha, 13, bold=True)
    hv_box = _add_textbox(
        body, "HỌC", 0.88, 6.18, 4.2, 0.62, matcha, 26, bold=True, align=PP_ALIGN.CENTER, v_anchor=MSO_ANCHOR.MIDDLE
    )

    # Click 2: Onyomi card (Indigo)
    on_card = _add_rounded_box(body, 5.65, 0.85, 5.75, 1.78, indigo_soft, (198, 215, 240), border_pt=1.0, radius=0.05)
    on_bar = _add_flat_rect(body, 5.65, 0.85, 0.12, 1.78, indigo)
    on_lbl = _add_textbox(body, "Âm On:", 5.98, 1.00, 1.8, 0.4, indigo, 14, bold=True)
    on_box = _add_textbox(body, "ガク", 5.98, 1.48, 5.2, 0.95, ink, 28, bold=True)

    # Click 3: Kunyomi card (Coral)
    kun_card = _add_rounded_box(body, 5.65, 2.86, 7.02, 1.78, coral_soft, (242, 206, 206), border_pt=1.0, radius=0.05)
    kun_bar = _add_flat_rect(body, 5.65, 2.86, 0.12, 1.78, coral)
    kun_lbl = _add_textbox(body, "Âm Kun:", 5.98, 3.01, 1.8, 0.4, coral, 14, bold=True)
    kun_box = _add_textbox(body, "まな.ぶ", 5.98, 3.49, 6.45, 0.95, ink, 28, bold=True)

    # Click 4: Meaning & Compounds card (Matcha)
    comp_card = _add_rounded_box(body, 5.65, 4.87, 7.02, 2.03, surface, border, border_pt=1.0, radius=0.05)
    comp_bar = _add_flat_rect(body, 5.65, 4.87, 0.12, 2.03, matcha)
    comp_lbl = _add_textbox(body, "Nghĩa:", 5.98, 5.02, 1.8, 0.4, matcha, 14, bold=True)
    comp_box = _add_textbox(
        body, "Học tập · 学生 (học sinh), 学校 (trường học)", 5.98, 5.48, 6.45, 1.25, ink, 21, line_spacing=1.28
    )

    add_slide_transition(body, kind="push", speed="med")
    add_click_reveal_groups(
        body,
        [
            [int(hv_card.shape_id), int(hv_lbl.shape_id), int(hv_box.shape_id)],
            [int(on_card.shape_id), int(on_bar.shape_id), int(on_lbl.shape_id), int(on_box.shape_id)],
            [int(kun_card.shape_id), int(kun_bar.shape_id), int(kun_lbl.shape_id), int(kun_box.shape_id)],
            [int(comp_card.shape_id), int(comp_bar.shape_id), int(comp_lbl.shape_id), int(comp_box.shape_id)],
        ],
    )
    return _save_presentation(presentation)


def _build_en_flashcard_quiz() -> bytes:
    """English Vocabulary Flashcard (Word + IPA -> Click to reveal Meaning -> Example)."""
    presentation, blank = _new_widescreen_presentation()
    bg = (245, 247, 251)
    surface = (255, 255, 255)
    border = (218, 226, 240)
    navy = (27, 54, 93)
    amber = (217, 119, 6)
    emerald = (5, 150, 105)
    emerald_soft = (236, 253, 245)
    emerald_border = (167, 243, 208)
    ink = (15, 23, 42)
    muted = (100, 116, 139)

    # Cover
    cover = presentation.slides.add_slide(blank)
    _apply_background(cover, navy)
    _add_flat_rect(cover, 0.0, 0.0, 13.333, 0.14, amber)
    _add_flat_rect(cover, 0.95, 2.05, 1.2, 0.08, amber)
    _add_textbox(cover, "English Vocabulary Flashcards", 0.95, 2.35, 10.8, 1.5, (255, 255, 255), 46, bold=True)
    _add_textbox(cover, "Interactive Active Recall · Click to reveal meaning & example", 0.98, 4.05, 10.2, 0.7, (203, 213, 225), 20)
    add_slide_transition(cover, kind="fade", speed="med")

    # Body
    body = presentation.slides.add_slide(blank)
    _apply_background(body, bg)
    _add_flat_rect(body, 0.0, 0.0, 13.333, 0.10, navy)
    _add_textbox(body, "English:", 0.65, 0.28, 2.2, 0.4, navy, 15, bold=True)

    # Question Card (always visible)
    _add_rounded_box(body, 0.65, 0.80, 10.65, 2.45, surface, border, border_pt=1.25, radius=0.05)
    _add_textbox(
        body, "accomplish", 1.0, 1.02, 9.95, 1.2, navy, 50, bold=True, align=PP_ALIGN.CENTER, v_anchor=MSO_ANCHOR.MIDDLE
    )
    _add_textbox(
        body, "/əˈkʌm.plɪʃ/  ·  (verb)", 1.0, 2.28, 9.95, 0.7, amber, 22, bold=True, align=PP_ALIGN.CENTER, v_anchor=MSO_ANCHOR.MIDDLE
    )

    # Click 1: Meaning Reveal Card
    ans_card = _add_rounded_box(body, 0.65, 3.55, 12.03, 1.48, emerald_soft, emerald_border, border_pt=1.25, radius=0.06)
    ans_lbl = _add_textbox(body, "Nghĩa:", 0.98, 3.70, 1.8, 0.38, emerald, 14, bold=True)
    ans_box = _add_textbox(
        body, "Hoàn thành, đạt được mục tiêu", 0.98, 4.08, 11.35, 0.8, ink, 30, bold=True, align=PP_ALIGN.CENTER, v_anchor=MSO_ANCHOR.MIDDLE
    )

    # Click 2: Example & Note Card
    ex_card = _add_rounded_box(body, 0.65, 5.26, 12.03, 1.72, surface, border, border_pt=1.0, radius=0.06)
    ex_lbl = _add_textbox(body, "Ví dụ:", 0.98, 5.40, 1.8, 0.38, navy, 14, bold=True)
    ex_box = _add_textbox(
        body, "She accomplished all her goals ahead of schedule.", 0.98, 5.78, 11.35, 0.56, ink, 20, bold=True
    )
    note_box = _add_textbox(
        body, "Cô ấy đã hoàn thành mọi mục tiêu trước thời hạn. (Syn: achieve, complete)", 0.98, 6.34, 11.35, 0.52, muted, 16
    )

    add_slide_transition(body, kind="fade", speed="med")
    add_click_reveal_groups(
        body,
        [
            [int(ans_card.shape_id), int(ans_lbl.shape_id), int(ans_box.shape_id)],
            [int(ex_card.shape_id), int(ex_lbl.shape_id), int(ex_box.shape_id), int(note_box.shape_id)],
        ],
    )
    return _save_presentation(presentation)


def _build_vocab_grid_6() -> bytes:
    """6-Card Review Grid (3x2) with sequential click-to-reveal (ideal for 6 rows/slide)."""
    presentation, blank = _new_widescreen_presentation()
    bg = (244, 247, 252)
    surface = (255, 255, 255)
    border = (218, 227, 241)
    ink = (15, 23, 42)
    muted = (82, 98, 122)
    accents = [
        (37, 99, 235),
        (16, 185, 129),
        (245, 158, 11),
        (236, 72, 153),
        (124, 58, 237),
        (14, 165, 233),
    ]

    # Cover
    cover = presentation.slides.add_slide(blank)
    _apply_background(cover, bg)
    _add_flat_rect(cover, 0.0, 0.0, 13.333, 0.14, accents[0])
    _add_textbox(cover, "Ôn Tập Từ Vựng · 6 Thẻ / Slide", 0.95, 2.25, 11.2, 1.4, ink, 44, bold=True)
    _add_textbox(cover, "Nhấn chuột để mở lần lượt từng từ vựng từ 01 đến 06", 0.98, 3.85, 10.5, 0.7, muted, 20)
    add_slide_transition(cover, kind="fade", speed="med")

    # Body
    body = presentation.slides.add_slide(blank)
    _apply_background(body, bg)
    _add_flat_rect(body, 0.0, 0.0, 13.333, 0.09, accents[0])
    _add_textbox(body, "Ôn tập từ vựng", 0.65, 0.30, 10.4, 0.7, ink, 28, bold=True)

    card_w = 3.82
    card_h = 2.68
    gap_x = 0.28
    gap_y = 0.28
    start_x = 0.65
    start_y = 1.25

    reveal_groups: list[list[int]] = []
    for idx in range(6):
        row = idx // 3
        col = idx % 3
        x = start_x + col * (card_w + gap_x)
        y = start_y + row * (card_h + gap_y)
        accent = accents[idx]

        card = _add_rounded_box(body, x, y, card_w, card_h, surface, border, border_pt=1.0, radius=0.05)
        bar = _add_flat_rect(body, x + 0.24, y + 0.20, 0.6, 0.06, accent)
        num_lbl = _add_textbox(body, f"0{idx + 1}:", x + 3.05, y + 0.12, 0.6, 0.35, accent, 13, bold=True, align=PP_ALIGN.RIGHT)
        word_box = _add_textbox(
            body,
            f"Từ vựng {idx + 1}",
            x + 0.22,
            y + 0.52,
            card_w - 0.44,
            0.92,
            ink,
            24,
            bold=True,
            align=PP_ALIGN.CENTER,
            v_anchor=MSO_ANCHOR.MIDDLE,
        )
        mean_box = _add_textbox(
            body,
            f"Đọc / Nghĩa {idx + 1}",
            x + 0.22,
            y + 1.50,
            card_w - 0.44,
            0.96,
            muted,
            16,
            align=PP_ALIGN.CENTER,
            v_anchor=MSO_ANCHOR.TOP,
            line_spacing=1.22,
        )
        reveal_groups.append([int(card.shape_id), int(bar.shape_id), int(num_lbl.shape_id), int(word_box.shape_id), int(mean_box.shape_id)])

    add_slide_transition(body, kind="fade", speed="med")
    add_click_reveal_groups(body, reveal_groups)
    return _save_presentation(presentation)


def _build_classroom_quiz_4() -> bytes:
    """Dark Quiz Show 4-Option Multiple Choice slide with Click-to-Reveal Correct Answer."""
    presentation, blank = _new_widescreen_presentation()
    bg = (19, 26, 44)
    surface = (30, 41, 64)
    border = (56, 71, 102)
    white = (248, 250, 252)
    muted = (176, 190, 212)
    opt_colors = [
        ("A:", (59, 130, 246)),
        ("B:", (16, 185, 129)),
        ("C:", (245, 158, 11)),
        ("D:", (236, 72, 153)),
    ]
    ans_bg = (16, 62, 48)
    ans_border = (52, 211, 153)

    # Cover
    cover = presentation.slides.add_slide(blank)
    _apply_background(cover, bg)
    _add_flat_rect(cover, 0.0, 0.0, 13.333, 0.12, (99, 102, 241))
    _add_textbox(cover, "Kiểm Tra Trắc Nghiệm", 0.95, 2.2, 11.2, 1.4, white, 46, bold=True)
    _add_textbox(cover, "Chọn đáp án đúng A / B / C / D · Nhấn chuột để mở đáp án", 0.98, 3.85, 10.5, 0.7, muted, 20)
    add_slide_transition(cover, kind="fade", speed="med")

    # Body
    body = presentation.slides.add_slide(blank)
    _apply_background(body, bg)
    _add_flat_rect(body, 0.0, 0.0, 13.333, 0.09, (99, 102, 241))

    # Question card (always visible)
    _add_rounded_box(body, 0.65, 0.45, 10.65, 1.85, surface, border, border_pt=1.25, radius=0.06)
    _add_textbox(
        body,
        "Câu hỏi: Từ nào có nghĩa là 'Bưu điện'?",
        0.95,
        0.60,
        10.05,
        1.55,
        white,
        30,
        bold=True,
        align=PP_ALIGN.CENTER,
        v_anchor=MSO_ANCHOR.MIDDLE,
    )

    # 4 Option cards (always visible)
    opt_w = 5.85
    opt_h = 1.42
    positions = [(0.65, 2.60), (6.83, 2.60), (0.65, 4.25), (6.83, 4.25)]
    sample_opts = ["郵便局", "図書館", "病院", "銀行"]
    for idx, ((x, y), (label, color)) in enumerate(zip(positions, opt_colors)):
        _add_rounded_box(body, x, y, opt_w, opt_h, surface, border, border_pt=1.0, radius=0.08)
        _add_flat_rect(body, x, y, 0.14, opt_h, color)
        _add_textbox(body, label, x + 0.30, y + 0.42, 0.7, 0.6, color, 24, bold=True, v_anchor=MSO_ANCHOR.MIDDLE)
        _add_textbox(
            body,
            sample_opts[idx],
            x + 1.05,
            y + 0.20,
            opt_w - 1.30,
            1.02,
            white,
            24,
            bold=True,
            v_anchor=MSO_ANCHOR.MIDDLE,
        )

    # Click 1: Answer Reveal Banner at bottom
    ans_card = _add_rounded_box(body, 0.65, 5.95, 12.03, 1.08, ans_bg, ans_border, border_pt=1.5, radius=0.10)
    ans_lbl = _add_textbox(body, "Đáp án:", 0.95, 6.18, 1.6, 0.6, ans_border, 18, bold=True, v_anchor=MSO_ANCHOR.MIDDLE)
    ans_box = _add_textbox(
        body,
        "A · 郵便局 (ゆうびんきょく — Bưu điện)",
        2.55,
        6.12,
        9.85,
        0.74,
        white,
        22,
        bold=True,
        v_anchor=MSO_ANCHOR.MIDDLE,
    )

    add_slide_transition(body, kind="fade", speed="med")
    add_click_reveal_groups(
        body,
        [[int(ans_card.shape_id), int(ans_lbl.shape_id), int(ans_box.shape_id)]],
    )
    return _save_presentation(presentation)


def _build_vocab_picture_card() -> bytes:
    """Split Vocabulary Card with dedicated right-hand illustration frame."""
    presentation, blank = _new_widescreen_presentation()
    bg = (248, 250, 252)
    surface = (255, 255, 255)
    soft = (238, 244, 255)
    border = (214, 224, 240)
    primary = (37, 99, 235)
    teal = (13, 148, 136)
    ink = (15, 23, 42)
    muted = (100, 116, 139)

    # Cover
    cover = presentation.slides.add_slide(blank)
    _apply_background(cover, bg)
    _add_flat_rect(cover, 0.0, 0.0, 0.28, 7.5, primary)
    _add_flat_rect(cover, 9.5, 0.0, 3.833, 7.5, soft)
    _add_textbox(cover, "Từ Vựng Kèm Hình Minh Họa", 0.95, 2.05, 8.2, 1.6, ink, 44, bold=True)
    _add_textbox(cover, "Học nhanh qua hình ảnh trực quan · Hỗ trợ cả Tiếng Anh & Tiếng Nhật", 0.98, 3.85, 7.8, 0.7, muted, 19)
    _add_flat_rect(cover, 0.98, 4.78, 1.5, 0.07, teal)
    add_slide_transition(cover, kind="fade", speed="med")

    # Body
    body = presentation.slides.add_slide(blank)
    _apply_background(body, bg)
    _add_flat_rect(body, 0.0, 0.0, 13.333, 0.09, primary)
    _add_textbox(body, "Từ vựng:", 0.65, 0.30, 2.2, 0.4, primary, 15, bold=True)

    # Left side: Word + Reading/IPA (always visible)
    _add_rounded_box(body, 0.65, 0.82, 6.20, 2.15, surface, border, border_pt=1.25, radius=0.05)
    _add_textbox(body, "りんご / Apple", 0.95, 1.00, 5.60, 1.05, ink, 40, bold=True, v_anchor=MSO_ANCHOR.MIDDLE)
    _add_textbox(body, "/ˈæp.əl/ · Danh từ", 0.95, 2.10, 5.60, 0.62, primary, 20, bold=True)

    # Left side Click 1: Meaning card
    mean_card = _add_rounded_box(body, 0.65, 3.22, 6.20, 1.65, soft, border, border_pt=1.25, radius=0.06)
    mean_lbl = _add_textbox(body, "Nghĩa:", 0.95, 3.36, 1.6, 0.36, primary, 14, bold=True)
    mean_box = _add_textbox(body, "Quả táo", 0.95, 3.76, 5.60, 0.95, ink, 28, bold=True, v_anchor=MSO_ANCHOR.MIDDLE)

    # Left side Click 2: Example card
    ex_card = _add_rounded_box(body, 0.65, 5.10, 6.20, 1.85, surface, border, border_pt=1.0, radius=0.06)
    ex_lbl = _add_textbox(body, "Ví dụ:", 0.95, 5.24, 1.6, 0.36, teal, 14, bold=True)
    ex_box = _add_textbox(body, "毎日りんごを食べます。\nI eat an apple every day.", 0.95, 5.64, 5.60, 1.15, ink, 18, line_spacing=1.25)

    # Right side: Dedicated Illustration Frame (aligned cleanly with image_position='right_panel')
    _add_rounded_box(body, 7.15, 1.90, 5.53, 5.05, surface, border, border_pt=1.25, radius=0.04)
    _add_flat_rect(body, 7.45, 2.12, 0.65, 0.06, teal)
    _add_textbox(body, "Hình ảnh:", 7.45, 2.26, 2.2, 0.38, teal, 13, bold=True)

    add_slide_transition(body, kind="fade", speed="med")
    add_click_reveal_groups(
        body,
        [
            [int(mean_card.shape_id), int(mean_lbl.shape_id), int(mean_box.shape_id)],
            [int(ex_card.shape_id), int(ex_lbl.shape_id), int(ex_box.shape_id)],
        ],
    )
    return _save_presentation(presentation)


def _build_general_two_card_template(key: str) -> bytes | None:
    styles = {
        "modern_blue": {
            "bg": (246, 248, 252),
            "surface": (255, 255, 255),
            "border": (220, 229, 242),
            "divider": (223, 231, 242),
            "title": (15, 31, 61),
            "body": (58, 74, 99),
            "muted": (100, 116, 139),
            "accent": (37, 99, 235),
            "accent_2": (14, 165, 233),
            "soft": (235, 242, 254),
        },
        "dark_gradient": {
            "bg": (15, 23, 42),
            "surface": (30, 41, 59),
            "border": (51, 65, 85),
            "divider": (51, 65, 85),
            "title": (248, 250, 252),
            "body": (203, 213, 225),
            "muted": (148, 163, 184),
            "accent": (129, 140, 248),
            "accent_2": (56, 189, 248),
            "soft": (37, 49, 77),
        },
        "warm_education": {
            "bg": (253, 248, 242),
            "surface": (255, 255, 255),
            "border": (241, 223, 201),
            "divider": (239, 222, 202),
            "title": (74, 37, 17),
            "body": (92, 67, 50),
            "muted": (140, 107, 84),
            "accent": (234, 106, 43),
            "accent_2": (245, 158, 11),
            "soft": (252, 236, 220),
        },
        "clean_green": {
            "bg": (244, 250, 247),
            "surface": (255, 255, 255),
            "border": (209, 233, 223),
            "divider": (212, 234, 224),
            "title": (16, 59, 48),
            "body": (53, 83, 75),
            "muted": (92, 123, 114),
            "accent": (16, 185, 129),
            "accent_2": (20, 184, 166),
            "soft": (224, 246, 236),
        },
    }
    style = styles.get(key)
    if not style:
        return None

    presentation, blank = _new_widescreen_presentation()

    # Cover
    cover = presentation.slides.add_slide(blank)
    _apply_background(cover, style["bg"])
    _add_flat_rect(cover, 0.0, 0.0, 0.22, 7.5, style["accent"])
    _add_flat_rect(cover, 9.55, 0.0, 3.783, 7.5, style["soft"])
    _add_flat_rect(cover, 9.55, 0.0, 0.03, 7.5, style["border"])
    _add_textbox(cover, "Deck Title", 0.95, 2.05, 8.1, 1.8, style["title"], 44, bold=True)
    _add_textbox(cover, "Generated from your data", 0.98, 3.95, 7.6, 0.65, style["muted"], 20)
    _add_flat_rect(cover, 0.98, 4.95, 1.4, 0.06, style["accent"])

    # Body
    body = presentation.slides.add_slide(blank)
    _apply_background(body, style["bg"])
    _add_flat_rect(body, 0.0, 0.0, 13.333, 0.09, style["accent"])
    _add_textbox(body, "Slide Title", 0.65, 0.35, 10.6, 0.85, style["title"], 34, bold=True)
    _add_textbox(body, "Subtitle / note", 0.67, 1.18, 10.4, 0.45, style["muted"], 17)
    _add_flat_rect(body, 0.65, 1.74, 12.03, 0.018, style["divider"])

    _add_card(body, 0.65, 2.05, 5.85, 4.85, style, accent_key="accent")
    _add_card(body, 6.83, 2.05, 5.85, 4.85, style, accent_key="accent_2")
    _add_textbox(body, "Main point", 1.0, 2.38, 5.15, 0.9, style["title"], 26, bold=True)
    _add_textbox(body, "Supporting detail", 1.0, 3.38, 5.15, 3.2, style["body"], 20, line_spacing=1.28)
    _add_textbox(body, "Example", 7.18, 2.38, 5.15, 0.9, style["title"], 26, bold=True)
    _add_textbox(body, "Additional context", 7.18, 3.38, 5.15, 3.2, style["body"], 20, line_spacing=1.28)
    return _save_presentation(presentation)


def create_builtin_template_bytes(key: str) -> bytes | None:
    if key == "none":
        return None
    builders = {
        "jp_sakura_flashcard": _build_jp_sakura_flashcard,
        "jp_kanji_study": _build_jp_kanji_study,
        "en_flashcard_quiz": _build_en_flashcard_quiz,
        "vocab_picture_card": _build_vocab_picture_card,
        "vocab_grid_6": _build_vocab_grid_6,
        "classroom_quiz_4": _build_classroom_quiz_4,
    }
    builder = builders.get(key)
    if builder is not None:
        return builder()
    return _build_general_two_card_template(key)
