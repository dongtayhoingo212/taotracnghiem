import base64
import io
import json
import os
import re
import time
import numpy as np
from PIL import Image, ImageEnhance
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import streamlit as st
from google import genai
from google.genai import types
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

st.set_page_config(page_title="Tạo Slide Trắc Nghiệm Toán (.pptx)", layout="wide")
plt.rcParams["mathtext.fontset"] = "cm"
plt.rcParams["font.family"] = "serif"

LETTERS = ["A", "B", "C", "D"]


def get_gemini_client():
    api_key = None
    if "GEMINI_API_KEY" in st.secrets:
        api_key = st.secrets["GEMINI_API_KEY"]
    elif os.getenv("GEMINI_API_KEY"):
        api_key = os.getenv("GEMINI_API_KEY")
    if not api_key:
        return None
    return genai.Client(api_key=api_key)


def crop_and_clean_image(
    pil_img: Image.Image,
    x0_pct: float,
    y0_pct: float,
    x1_pct: float,
    y1_pct: float,
    upscale: int = 3,
) -> bytes:
    """Cắt ảnh gốc theo tỷ lệ % (0..100), làm nền trong suốt và phóng nét."""
    rgb = pil_img.convert("RGB")
    w, h = rgb.size
    left = max(0, min(w - 1, int(w * x0_pct / 100.0)))
    top = max(0, min(h - 1, int(h * y0_pct / 100.0)))
    right = max(left + 1, min(w, int(w * x1_pct / 100.0)))
    bottom = max(top + 1, min(h, int(h * y1_pct / 100.0)))

    cropped = rgb.crop((left, top, right, bottom)).convert("RGBA")
    if upscale > 1:
        cropped = cropped.resize(
            (cropped.width * upscale, cropped.height * upscale),
            Image.Resampling.LANCZOS,
        )
        cropped = ImageEnhance.Sharpness(cropped).enhance(1.3)

    arr = np.array(cropped)
    white_mask = (arr[:, :, 0] > 245) & (arr[:, :, 1] > 245) & (arr[:, :, 2] > 245)
    arr[white_mask, 3] = 0
    out_img = Image.fromarray(arr)

    buf = io.BytesIO()
    out_img.save(buf, format="PNG")
    buf.seek(0)
    return buf.getvalue()


def extract_quiz_with_gemini(file_bytes: bytes, mime_type: str, model_name: str = "gemini-2.5-flash") -> list[dict]:
    """Dùng Gemini API trích xuất toàn bộ câu hỏi trắc nghiệm và tự động cắt vùng hình vẽ (có tự thử lại khi gặp 503/429)."""
    client = get_gemini_client()
    if client is None:
        raise RuntimeError("Chưa cấu hình GEMINI_API_KEY trong Streamlit Secrets hoặc biến môi trường.")

    prompt = """
Bạn là chuyên gia số hóa đề thi Toán THCS/THPT Việt Nam.
Hãy trích xuất TẤT CẢ các câu hỏi trắc nghiệm có trong ảnh hoặc tài liệu PDF đính kèm thành một mảng JSON hợp lệ.

Yêu cầu định dạng nghiêm ngặt:
1. Trả về DUY NHẤT mảng JSON (không bọc trong markdown ```json hay thêm lời dẫn).
2. Mỗi phần tử trong mảng có cấu trúc:
   {
     "question": "Nội dung câu hỏi...",
     "options": ["Đáp án A", "Đáp án B", "Đáp án C", "Đáp án D"],
     "correct_idx": 0,
     "solution": "Lời giải chi tiết từng bước bằng tiếng Việt, mỗi bước xuống dòng bằng \\n.",
     "figure_box": [ymin, xmin, ymax, xmax]
   }
3. Quy tắc `figure_box`:
   - Nếu câu hỏi có hình minh họa (hình học, biểu đồ, bảng số liệu, dãy chữ cái/hình ảnh minh họa nằm giữa câu hỏi và các đáp án A, B, C, D), hãy trả về tọa độ khung bao quanh trọn vẹn hình minh họa đó theo thang 0 đến 1000: `[ymin, xmin, ymax, xmax]` (chừa lề rộng khoảng 10–15 đơn vị để không mất nhãn a), b), c), d) hay đỉnh hình).
   - Nếu câu hỏi không có hình minh họa, đặt `"figure_box": null`.
4. Toàn bộ công thức toán học, biến số ($x$, $y$), tập hợp ($M = \\{x \\in \\mathbb{Z} \\mid -1 \\le x < 3\\}$, $\\{2; 3; 5\\}$), phân số ($\\frac{a}{b}$), số mũ ($x^2$), góc ($\\widehat{ABC}$), song song ($\\parallel$), vuông góc ($\\perp$), tam giác ($\\triangle ABC$) PHẢI đặt trong cặp dấu `$ ... $`.
5. Không đặt chữ tiếng Việt có dấu bên trong cặp dấu `$ ... $`.
6. Trong `options`, KHÔNG ghi lặp lại tiền tố "A.", "B.", "C.", "D." ở đầu chuỗi.
7. `correct_idx` là số nguyên từ 0 đến 3 tương ứng A=0, B=1, C=2, D=3. Hãy tự giải chính xác từng câu để điền `correct_idx` và `solution`.
"""

    fallback_models = [model_name]
    for m in ["gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-2.5-pro"]:
        if m not in fallback_models:
            fallback_models.append(m)

    response = None
    last_err = None
    for m_name in fallback_models:
        for attempt in range(3):
            try:
                response = client.models.generate_content(
                    model=m_name,
                    contents=[
                        types.Part.from_bytes(data=file_bytes, mime_type=mime_type),
                        prompt,
                    ],
                    config=types.GenerateContentConfig(
                        temperature=0.1,
                        response_mime_type="application/json",
                    ),
                )
                break
            except Exception as e:
                last_err = e
                err_str = str(e)
                if "503" in err_str or "429" in err_str or "UNAVAILABLE" in err_str:
                    time.sleep(2 * (attempt + 1))
                else:
                    raise
        if response is not None:
            break

    if response is None:
        raise last_err

    raw_text = (response.text or "").strip()
    raw_text = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw_text, flags=re.IGNORECASE).strip()
    parsed = json.loads(raw_text)
    if not isinstance(parsed, list):
        raise ValueError("Kết quả trả về không phải danh sách câu hỏi JSON.")

    src_pil = None
    if mime_type.startswith("image/"):
        src_pil = Image.open(io.BytesIO(file_bytes))

    results = []
    for item in parsed:
        opts = item.get("options", [])
        if len(opts) != 4:
            continue

        fig_bytes = None
        box = item.get("figure_box")
        if src_pil is not None and isinstance(box, list) and len(box) == 4:
            try:
                ymin, xmin, ymax, xmax = [float(v) for v in box]
                if ymax > ymin and xmax > xmin:
                    y0_pct = max(0.0, ymin / 10.0 - 0.8)
                    x0_pct = max(0.0, xmin / 10.0 - 0.8)
                    y1_pct = min(100.0, ymax / 10.0 + 0.8)
                    x1_pct = min(100.0, xmax / 10.0 + 0.8)
                    fig_bytes = crop_and_clean_image(src_pil, x0_pct, y0_pct, x1_pct, y1_pct, upscale=3)
            except Exception:
                fig_bytes = None

        results.append({
            "question": str(item.get("question", "")).strip(),
            "options": [str(o).strip() for o in opts],
            "correct_idx": max(0, min(3, int(item.get("correct_idx", 0)))),
            "solution": str(item.get("solution", "")).strip(),
            "figure_bytes": fig_bytes,
        })
    return results


def export_questions_json(questions: list[dict]) -> str:
    """Chuyển danh sách câu hỏi (kèm ảnh Base64 nếu có) sang chuỗi JSON."""
    serializable = []
    for q in questions:
        fig_b64 = None
        if q.get("figure_bytes"):
            fig_b64 = base64.b64encode(q["figure_bytes"]).decode("utf-8")
        serializable.append({
            "question": q["question"],
            "options": q["options"],
            "correct_idx": q["correct_idx"],
            "solution": q["solution"],
            "figure_base64": fig_b64,
        })
    return json.dumps(serializable, ensure_ascii=False, indent=2)


def import_questions_json(raw_json: str) -> list[dict]:
    """Đọc chuỗi JSON thành danh sách câu hỏi cho session_state."""
    data = json.loads(raw_json)
    if not isinstance(data, list):
        raise ValueError("File JSON phải chứa danh sách (mảng) các câu hỏi.")
    loaded = []
    for idx, item in enumerate(data, start=1):
        if "question" not in item or "options" not in item or len(item["options"]) != 4:
            raise ValueError(f"Câu hỏi số {idx} thiếu trường 'question' hoặc chưa đủ 4 đáp án.")
        fig_bytes = None
        if item.get("figure_base64"):
            fig_bytes = base64.b64decode(item["figure_base64"])
        loaded.append({
            "question": str(item["question"]),
            "options": [str(x) for x in item["options"]],
            "correct_idx": int(item.get("correct_idx", 0)),
            "solution": str(item.get("solution", "")),
            "figure_bytes": fig_bytes,
        })
    return loaded


def clean_tex_for_matplotlib(tex: str) -> str:
    """Chuyển các lệnh LaTeX mở rộng sang cú pháp mathtext chuẩn của matplotlib."""
    tex = re.sub(r"\\mathbb\{([A-Za-z])\}", r"\\mathbf{\1}", tex)
    tex = tex.replace(r"\dfrac", r"\frac").replace(r"\tfrac", r"\frac")
    tex = tex.replace(r"\mid", "|")
    tex = tex.replace(r"\le ", r"\leq ").replace(r"\ge ", r"\geq ")
    tex = tex.replace(r"\leqslant", r"\leq").replace(r"\geqslant", r"\geq")
    tex = tex.replace(r"\degree", r"^\circ").replace("°", r"^\circ")
    tex = re.sub(r"\\(?:text|mbox)\{([A-Za-z0-9\s.,+-=]+)\}", r"\\mathrm{\1}", tex)
    return tex.strip()


def latex_to_unicode_fallback(tex: str) -> str:
    """Chuyển biểu thức LaTeX sang Unicode dễ đọc khi matplotlib không render được."""
    s = tex
    replacements = [
        (r"\mathbb{Z}", "ℤ"), (r"\mathbb{N}", "ℕ"), (r"\mathbb{R}", "ℝ"), (r"\mathbb{Q}", "ℚ"),
        (r"\notin", " ∉ "), (r"\in", " ∈ "),
        (r"\leqslant", " ≤ "), (r"\geqslant", " ≥ "),
        (r"\leq", " ≤ "), (r"\le", " ≤ "),
        (r"\geq", " ≥ "), (r"\ge", " ≥ "),
        (r"\neq", " ≠ "), (r"\ne", " ≠ "),
        (r"\mid", " | "), (r"\parallel", " // "), (r"\perp", " ⊥ "),
        (r"\triangle", "△"), (r"\circ", "°"),
        (r"\cap", " ∩ "), (r"\cup", " ∪ "), (r"\subset", " ⊂ "),
        (r"\times", " × "), (r"\cdot", " · "), (r"\div", " : "),
        (r"\{", "{"), (r"\}", "}"),
    ]
    for k, v in replacements:
        s = s.replace(k, v)
    s = re.sub(r"\\(?:mathrm|mathbf|text|mbox|widehat|hat|overline)\{([^{}]*)\}", r"\1", s)
    s = re.sub(r"\\[a-zA-Z]+", "", s)
    s = s.replace("{", "").replace("}", "")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def render_latex_png(tex: str, font_pt: int = 32, color: str = "#0F172A"):
    """Render biểu thức LaTeX sang PNG 350 DPI nền trong suốt (có tự động dự phòng nếu lỗi)."""
    dpi = 350
    safe_tex = clean_tex_for_matplotlib(tex)
    fig = plt.figure(figsize=(0.1, 0.1), dpi=dpi)
    fig.patch.set_alpha(0.0)
    try:
        txt = fig.text(0, 0, f"${safe_tex}$", fontsize=font_pt, color=color, ha="left", va="baseline")
        fig.canvas.draw()
        bbox = txt.get_window_extent(renderer=fig.canvas.get_renderer())
        pad = 3
        w_px = max(int(np.ceil(bbox.width)) + 2 * pad, 4)
        h_px = max(int(np.ceil(bbox.height)) + 2 * pad, 4)
        fig.set_size_inches(w_px / dpi, h_px / dpi)
        txt.set_position((pad / w_px, (-bbox.y0 + pad) / h_px))

        buf = io.BytesIO()
        fig.savefig(buf, format="png", dpi=dpi, transparent=True)
        plt.close(fig)
        buf.seek(0)

        im = Image.open(buf).convert("RGBA")
        alpha = np.array(im)[:, :, 3]
        ys, xs = np.where(alpha > 5)
        if len(xs) > 0 and len(ys) > 0:
            im = im.crop((
                max(0, int(xs.min()) - 2),
                max(0, int(ys.min()) - 2),
                min(im.width, int(xs.max()) + 3),
                min(im.height, int(ys.max()) + 3),
            ))

        out_buf = io.BytesIO()
        im.save(out_buf, format="PNG")
        out_buf.seek(0)
        return out_buf, (im.width / dpi) * 1.04, (im.height / dpi) * 1.04
    except Exception:
        plt.close(fig)
        return None, 0.0, 0.0


def parse_rich_text(raw: str):
    """Tách chuỗi chứa $...$ thành danh sách ('txt', str) và ('tex', str)."""
    parts = []
    idx = 0
    n = len(raw)
    while idx < n:
        start = raw.find("$", idx)
        if start == -1:
            tail = raw[idx:]
            if tail:
                parts.append(("txt", tail))
            break
        if start > idx:
            parts.append(("txt", raw[idx:start]))
        end = raw.find("$", start + 1)
        if end == -1:
            parts.append(("txt", raw[start:]))
            break
        tex = raw[start + 1 : end].strip()
        if tex:
            parts.append(("tex", tex))
        idx = end + 1
    return parts


def draw_rich_line(
    slide,
    raw_text: str,
    left: float,
    top: float,
    max_width: float,
    line_height: float,
    font_pt: int,
    color_rgb: RGBColor,
    color_hex: str,
    bold: bool = False,
):
    """Vẽ một dòng gồm chữ thường và công thức $...$ 350 DPI căn giữa chiều cao dòng."""
    items = parse_rich_text(raw_text)
    cur_x = left
    pt_to_in = 1.0 / 72.0
    char_w = font_pt * pt_to_in * (0.50 if bold else 0.47)

    for kind, val in items:
        if kind == "txt":
            est_w = max(0.2, len(val) * char_w + 0.12)
            if cur_x + est_w > left + max_width and cur_x > left:
                cur_x = left
                top += line_height
            tb = slide.shapes.add_textbox(Inches(cur_x), Inches(top), Inches(est_w), Inches(line_height))
            tf = tb.text_frame
            tf.word_wrap = False
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            r = p.add_run()
            r.text = val
            r.font.name = "Calibri"
            r.font.size = Pt(font_pt)
            r.font.bold = bold
            r.font.color.rgb = color_rgb
            cur_x += len(val) * char_w
        elif kind == "tex":
            buf, w_in, h_in = render_latex_png(val, font_pt=font_pt, color=color_hex)
            if buf is None:
                fallback_txt = latex_to_unicode_fallback(val)
                est_w = max(0.2, len(fallback_txt) * char_w + 0.14)
                if cur_x + est_w > left + max_width and cur_x > left:
                    cur_x = left
                    top += line_height
                tb = slide.shapes.add_textbox(Inches(cur_x), Inches(top), Inches(est_w), Inches(line_height))
                tf = tb.text_frame
                tf.word_wrap = False
                tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
                tf.vertical_anchor = MSO_ANCHOR.MIDDLE
                r = tf.paragraphs[0].add_run()
                r.text = fallback_txt
                r.font.name = "Cambria Math"
                r.font.size = Pt(font_pt)
                r.font.bold = bold
                r.font.color.rgb = color_rgb
                cur_x += len(fallback_txt) * char_w
            else:
                if cur_x + w_in > left + max_width and cur_x > left:
                    cur_x = left
                    top += line_height
                pic_y = top + max(0.0, (line_height - h_in) / 2.0)
                slide.shapes.add_picture(buf, Inches(cur_x), Inches(pic_y), width=Inches(w_in), height=Inches(h_in))
                cur_x += w_in + 0.03
    return top + line_height


def add_card(slide, left, top, width, height, fill_rgb, border_rgb, border_pt=1.5):
    shp = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shp.adjustments[0] = 0.06
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill_rgb
    shp.line.color.rgb = border_rgb
    shp.line.width = Pt(border_pt)
    return shp


def build_pptx(questions: list[dict]) -> bytes:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    c_bg = RGBColor(248, 250, 252)
    c_white = RGBColor(255, 255, 255)
    c_navy = RGBColor(30, 58, 138)
    c_blue_bg = RGBColor(239, 246, 255)
    c_blue_bdr = RGBColor(147, 197, 253)
    c_dark = RGBColor(15, 23, 42)
    c_mid = RGBColor(71, 85, 105)
    c_bdr = RGBColor(203, 213, 225)
    c_green_hdr = RGBColor(22, 101, 52)
    c_green_bg = RGBColor(220, 252, 231)
    c_green_bdr = RGBColor(22, 163, 74)
    c_green_txt = RGBColor(20, 83, 45)
    c_dim_bg = RGBColor(241, 245, 249)
    c_dim_txt = RGBColor(148, 163, 184)

    for i, q in enumerate(questions, start=1):
        fig_bytes = q.get("figure_bytes")
        has_fig = fig_bytes is not None

        # --- SLIDE 1: CÂU HỎI ---
        s1 = prs.slides.add_slide(blank)
        s1.background.fill.solid()
        s1.background.fill.fore_color.rgb = c_bg

        hdr = add_card(s1, 0.5, 0.2, 12.333, 0.52, c_navy, c_navy, 0)
        hdr.adjustments[0] = 0.2
        htf = hdr.text_frame
        htf.margin_left = Inches(0.25)
        htf.vertical_anchor = MSO_ANCHOR.MIDDLE
        hp = htf.paragraphs[0]
        hr = hp.add_run()
        hr.text = f"CÂU {i} / {len(questions)}"
        hr.font.name = "Calibri"
        hr.font.size = Pt(18)
        hr.font.bold = True
        hr.font.color.rgb = c_white

        q_end_y = draw_rich_line(
            s1, q["question"], left=0.55, top=0.84, max_width=12.23,
            line_height=0.56, font_pt=32, color_rgb=c_dark, color_hex="#0F172A", bold=True
        )
        content_top = max(1.95, q_end_y + 0.18)
        avail_h = 7.22 - content_top

        if has_fig:
            fig_box_l = 6.95
            fig_box_w = 5.88
            add_card(s1, fig_box_l, content_top, fig_box_w, avail_h, c_white, c_bdr, 1.5)
            im_f = Image.open(io.BytesIO(fig_bytes))
            aspect = im_f.width / im_f.height
            aw, ah = fig_box_w * 0.88, avail_h * 0.88
            if aw / ah > aspect:
                dh, dw = ah, ah * aspect
            else:
                dw, dh = aw, aw / aspect
            s1.shapes.add_picture(
                io.BytesIO(fig_bytes),
                Inches(fig_box_l + (fig_box_w - dw) / 2.0),
                Inches(content_top + (avail_h - dh) / 2.0),
                width=Inches(dw),
                height=Inches(dh),
            )

            opt_w = 6.15
            gap_y = 0.16
            card_h = (avail_h - 3 * gap_y) / 4.0
            for idx in range(4):
                cy = content_top + idx * (card_h + gap_y)
                add_card(s1, 0.55, cy, opt_w, card_h, c_white, c_blue_bdr, 1.75)
                b_sz = min(0.66, card_h * 0.72)
                bdg = add_card(s1, 0.72, cy + (card_h - b_sz) / 2.0, b_sz, b_sz, c_navy, c_navy, 0)
                bdg.adjustments[0] = 0.25
                btf = bdg.text_frame
                btf.margin_left = btf.margin_right = btf.margin_top = btf.margin_bottom = 0
                btf.vertical_anchor = MSO_ANCHOR.MIDDLE
                bp = btf.paragraphs[0]
                bp.alignment = PP_ALIGN.CENTER
                br = bp.add_run()
                br.text = LETTERS[idx]
                br.font.name = "Calibri"
                br.font.size = Pt(26)
                br.font.bold = True
                br.font.color.rgb = c_white

                draw_rich_line(
                    s1, q["options"][idx],
                    left=0.72 + b_sz + 0.22,
                    top=cy + (card_h - 0.55) / 2.0,
                    max_width=opt_w - b_sz - 0.45,
                    line_height=0.55,
                    font_pt=28,
                    color_rgb=c_dark,
                    color_hex="#0F172A",
                    bold=True,
                )
        else:
            gap_x, gap_y = 0.35, 0.26
            card_w = (12.23 - gap_x) / 2.0
            card_h = (avail_h - gap_y) / 2.0
            for idx in range(4):
                r_i, c_i = divmod(idx, 2)
                cx = 0.55 + c_i * (card_w + gap_x)
                cy = content_top + r_i * (card_h + gap_y)
                add_card(s1, cx, cy, card_w, card_h, c_white, c_blue_bdr, 1.75)
                b_sz = min(0.74, card_h * 0.62)
                bdg = add_card(s1, cx + 0.22, cy + (card_h - b_sz) / 2.0, b_sz, b_sz, c_navy, c_navy, 0)
                bdg.adjustments[0] = 0.25
                btf = bdg.text_frame
                btf.margin_left = btf.margin_right = btf.margin_top = btf.margin_bottom = 0
                btf.vertical_anchor = MSO_ANCHOR.MIDDLE
                bp = btf.paragraphs[0]
                bp.alignment = PP_ALIGN.CENTER
                br = bp.add_run()
                br.text = LETTERS[idx]
                br.font.name = "Calibri"
                br.font.size = Pt(28)
                br.font.bold = True
                br.font.color.rgb = c_white

                draw_rich_line(
                    s1, q["options"][idx],
                    left=cx + 0.22 + b_sz + 0.25,
                    top=cy + (card_h - 0.62) / 2.0,
                    max_width=card_w - b_sz - 0.60,
                    line_height=0.62,
                    font_pt=32,
                    color_rgb=c_dark,
                    color_hex="#0F172A",
                    bold=True,
                )

        # --- SLIDE 2: ĐÁP ÁN & LỜI GIẢI ---
        s2 = prs.slides.add_slide(blank)
        s2.background.fill.solid()
        s2.background.fill.fore_color.rgb = c_bg

        ans_letter = LETTERS[q["correct_idx"]]
        hdr2 = add_card(s2, 0.5, 0.2, 12.333, 0.52, c_green_hdr, c_green_hdr, 0)
        hdr2.adjustments[0] = 0.2
        htf2 = hdr2.text_frame
        htf2.margin_left = Inches(0.25)
        htf2.vertical_anchor = MSO_ANCHOR.MIDDLE
        hp2 = htf2.paragraphs[0]
        hr2 = hp2.add_run()
        hr2.text = f"ĐÁP ÁN & LỜI GIẢI — CÂU {i}   |   ĐÁP ÁN ĐÚNG: {ans_letter}"
        hr2.font.name = "Calibri"
        hr2.font.size = Pt(18)
        hr2.font.bold = True
        hr2.font.color.rgb = c_white

        recap_end = draw_rich_line(
            s2, q["question"], left=0.55, top=0.82, max_width=12.23,
            line_height=0.40, font_pt=20, color_rgb=c_mid, color_hex="#475569", bold=False
        )
        row_top = recap_end + 0.12
        row_h = 0.92
        opt_gap = 0.18
        opt_w = (12.23 - 3 * opt_gap) / 4.0

        for idx in range(4):
            is_ok = idx == q["correct_idx"]
            ox = 0.55 + idx * (opt_w + opt_gap)
            add_card(
                s2, ox, row_top, opt_w, row_h,
                c_green_bg if is_ok else c_dim_bg,
                c_green_bdr if is_ok else c_bdr,
                2.5 if is_ok else 1.0,
            )
            b_sz = 0.48
            bdg = add_card(
                s2, ox + 0.14, row_top + (row_h - b_sz) / 2.0, b_sz, b_sz,
                c_green_bdr if is_ok else c_dim_txt,
                c_green_bdr if is_ok else c_dim_txt,
                0,
            )
            bdg.adjustments[0] = 0.25
            btf = bdg.text_frame
            btf.margin_left = btf.margin_right = btf.margin_top = btf.margin_bottom = 0
            btf.vertical_anchor = MSO_ANCHOR.MIDDLE
            bp = btf.paragraphs[0]
            bp.alignment = PP_ALIGN.CENTER
            br = bp.add_run()
            br.text = LETTERS[idx]
            br.font.name = "Calibri"
            br.font.size = Pt(21)
            br.font.bold = True
            br.font.color.rgb = c_white

            draw_rich_line(
                s2, q["options"][idx],
                left=ox + 0.14 + b_sz + 0.14,
                top=row_top + (row_h - 0.46) / 2.0,
                max_width=opt_w - b_sz - 0.32,
                line_height=0.46,
                font_pt=22,
                color_rgb=c_green_txt if is_ok else c_dim_txt,
                color_hex="#14532D" if is_ok else "#94A3B8",
                bold=is_ok,
            )

        sol_top = row_top + row_h + 0.18
        sol_h = 7.22 - sol_top

        if has_fig:
            sol_w = 7.75
            add_card(s2, 0.55, sol_top, sol_w, sol_h, c_blue_bg, c_blue_bdr, 1.75)
            lbl = s2.shapes.add_textbox(Inches(0.8), Inches(sol_top + 0.14), Inches(4.0), Inches(0.4))
            lr = lbl.text_frame.paragraphs[0].add_run()
            lr.text = "HƯỚNG DẪN GIẢI:"
            lr.font.name = "Calibri"
            lr.font.size = Pt(21)
            lr.font.bold = True
            lr.font.color.rgb = c_navy

            cur_sol_y = sol_top + 0.58
            for line in q["solution"].splitlines():
                if line.strip():
                    cur_sol_y = draw_rich_line(
                        s2, line.strip(), left=0.80, top=cur_sol_y,
                        max_width=sol_w - 0.50, line_height=0.48,
                        font_pt=24, color_rgb=c_dark, color_hex="#0F172A", bold=False
                    )

            fig_l = 0.55 + sol_w + 0.22
            fig_w = 12.23 - sol_w - 0.22
            add_card(s2, fig_l, sol_top, fig_w, sol_h, c_white, c_bdr, 1.5)
            im_f = Image.open(io.BytesIO(fig_bytes))
            aspect = im_f.width / im_f.height
            aw, ah = fig_w * 0.88, sol_h * 0.88
            if aw / ah > aspect:
                dh, dw = ah, ah * aspect
            else:
                dw, dh = aw, aw / aspect
            s2.shapes.add_picture(
                io.BytesIO(fig_bytes),
                Inches(fig_l + (fig_w - dw) / 2.0),
                Inches(sol_top + (sol_h - dh) / 2.0),
                width=Inches(dw),
                height=Inches(dh),
            )
        else:
            add_card(s2, 0.55, sol_top, 12.23, sol_h, c_blue_bg, c_blue_bdr, 1.75)
            lbl = s2.shapes.add_textbox(Inches(0.82), Inches(sol_top + 0.16), Inches(4.5), Inches(0.42))
            lr = lbl.text_frame.paragraphs[0].add_run()
            lr.text = "HƯỚNG DẪN GIẢI:"
            lr.font.name = "Calibri"
            lr.font.size = Pt(22)
            lr.font.bold = True
            lr.font.color.rgb = c_navy

            cur_sol_y = sol_top + 0.64
            for line in q["solution"].splitlines():
                if line.strip():
                    cur_sol_y = draw_rich_line(
                        s2, line.strip(), left=0.82, top=cur_sol_y,
                        max_width=11.70, line_height=0.52,
                        font_pt=26, color_rgb=c_dark, color_hex="#0F172A", bold=False
                    )

    out = io.BytesIO()
    prs.save(out)
    out.seek(0)
    return out.getvalue()


# --- KHỞI TẠO DỮ LIỆU MẶC ĐỊNH ---
if "questions" not in st.session_state:
    st.session_state.questions = [
        {
            "question": "Phân tích đa thức $4x^2 - 1$ thành nhân tử ta được kết quả là:",
            "options": ["$(2x - 1)(2x + 1)$", "$(4x - 1)^2$", "$(2x - 1)^2$", "$(4x - 1)(4x + 1)$"],
            "correct_idx": 0,
            "solution": "Áp dụng hằng đẳng thức $A^2 - B^2 = (A - B)(A + B)$:\n$4x^2 - 1 = (2x)^2 - 1^2 = (2x - 1)(2x + 1)$.\nVậy đáp án đúng là A.",
            "figure_bytes": None,
        }
    ]

# --- THANH BÊN (SIDEBAR): NHẬP / XUẤT BỘ ĐỀ JSON ---
with st.sidebar:
    st.header("Lưu & Tái sử dụng Bộ đề (JSON)")
    st.caption("File JSON lưu trọn vẹn công thức và ảnh đã cắt để đẩy lên GitHub hoặc mở lại sau.")

    json_str = export_questions_json(st.session_state.questions)
    st.download_button(
        label="Tải về bộ đề (.json)",
        data=json_str.encode("utf-8"),
        file_name="bo_de_trac_nghiem.json",
        mime="application/json",
        use_container_width=True,
    )

    st.divider()
    json_file = st.file_uploader("Nạp bộ đề từ file .json", type=["json"])
    import_mode = st.radio("Chế độ nạp:", ["Thay thế danh sách hiện tại", "Nối thêm vào cuối"], horizontal=True)
    if json_file is not None:
        if st.button("Áp dụng file JSON", use_container_width=True):
            try:
                raw_text = json_file.getvalue().decode("utf-8")
                imported = import_questions_json(raw_text)
                if import_mode == "Thay thế danh sách hiện tại":
                    st.session_state.questions = imported
                else:
                    st.session_state.questions.extend(imported)
                st.success(f"Đã nạp thành công {len(imported)} câu hỏi!")
                st.rerun()
            except Exception as exc:
                st.error(f"Lỗi đọc JSON: {exc}")

    st.divider()
    if st.button("Xóa toàn bộ câu hỏi", use_container_width=True):
        st.session_state.questions = []
        st.rerun()

# --- GIAO DIỆN CHÍNH ---
st.title("Trình tạo Slide Trắc Nghiệm Toán 16:9 (.pptx)")
st.caption("Đọc đề tự động từ Ảnh/PDF bằng Gemini • Tự động cắt hình gốc • Xuất PowerPoint 350 DPI")

tab_ai, tab_manual, tab_crop = st.tabs([
    "1. Đọc đề từ Ảnh / PDF (Gemini AI)",
    "2. Nhập / Sửa thủ công",
    "3. Tinh chỉnh hình cắt gốc",
])

with tab_ai:
    ai_file = st.file_uploader(
        "Tải lên ảnh đề thi (.png, .jpg) hoặc file đề PDF (.pdf)",
        type=["png", "jpg", "jpeg", "pdf"],
        key="ai_ocr_uploader",
    )
    col_m1, col_m2 = st.columns([2, 2])
    with col_m1:
        model_choice = st.selectbox("Mô hình Gemini:", ["gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-2.5-pro"])
    with col_m2:
        ocr_mode = st.radio("Khi bóc tách xong:", ["Thay thế danh sách hiện tại", "Nối thêm vào cuối"], horizontal=True)

    if ai_file is not None and st.button("Bóc tách câu hỏi & hình vẽ bằng AI", type="primary"):
        with st.spinner("Đang đọc đề, chuyển công thức LaTeX, cắt hình gốc và giải chi tiết..."):
            try:
                extracted = extract_quiz_with_gemini(ai_file.getvalue(), ai_file.type, model_name=model_choice)
                if ocr_mode == "Thay thế danh sách hiện tại":
                    st.session_state.questions = extracted
                else:
                    st.session_state.questions.extend(extracted)
                st.success(f"Đã bóc tách thành công {len(extracted)} câu hỏi!")
                st.rerun()
            except Exception as exc:
                st.error(f"Lỗi khi gọi Gemini API: {exc}")

with tab_manual:
    q_txt = st.text_input("Nội dung câu hỏi (dùng $...$ cho công thức)")
    c1, c2 = st.columns(2)
    with c1:
        oa = st.text_input("Đáp án A")
        oc = st.text_input("Đáp án C")
    with c2:
        ob = st.text_input("Đáp án B")
        od = st.text_input("Đáp án D")
    ans = st.selectbox("Đáp án đúng", LETTERS)
    sol = st.text_area("Lời giải chi tiết (mỗi dòng một ý, dùng $...$ cho công thức)")

    if st.button("Thêm câu hỏi này", type="primary") and q_txt:
        st.session_state.questions.append({
            "question": q_txt,
            "options": [oa, ob, oc, od],
            "correct_idx": LETTERS.index(ans),
            "solution": sol,
            "figure_bytes": None,
        })
        st.rerun()

with tab_crop:
    if not st.session_state.questions:
        st.info("Danh sách đang trống. Hãy bóc tách hoặc thêm câu hỏi trước.")
    else:
        target_idx = st.selectbox(
            "Chọn câu hỏi cần gắn hoặc cắt lại hình gốc:",
            options=list(range(len(st.session_state.questions))),
            format_func=lambda idx: f"Câu {idx + 1}: {st.session_state.questions[idx]['question'][:80]}...",
        )
        uploaded_src = st.file_uploader("Tải ảnh trang đề chứa hình vẽ", type=["png", "jpg", "jpeg"], key="crop_src")
        if uploaded_src is not None:
            src_img = Image.open(uploaded_src)
            col_s1, col_s2, col_s3, col_s4 = st.columns(4)
            x0 = col_s1.slider("Trái (%)", 0.0, 95.0, 10.0, 0.5)
            y0 = col_s2.slider("Trên (%)", 0.0, 95.0, 30.0, 0.5)
            x1 = col_s3.slider("Phải (%)", 5.0, 100.0, 90.0, 0.5)
            y1 = col_s4.slider("Dưới (%)", 5.0, 100.0, 60.0, 0.5)
            if x1 > x0 and y1 > y0:
                cropped_bytes = crop_and_clean_image(src_img, x0, y0, x1, y1, upscale=3)
                st.image(cropped_bytes, caption="Xem trước hình gốc đã cắt & làm trong nền", width=420)
                if st.button("Gắn hình này vào câu đã chọn", type="primary"):
                    st.session_state.questions[target_idx]["figure_bytes"] = cropped_bytes
                    st.success(f"Đã gắn hình vào Câu {target_idx + 1}!")
                    st.rerun()

st.divider()
st.subheader(f"Danh sách câu hỏi ({len(st.session_state.questions)} câu — {len(st.session_state.questions) * 2} slide)")

for idx_q, item in enumerate(st.session_state.questions):
    col_info, col_del = st.columns([10, 1])
    with col_info:
        badge_fig = " *(đã có hình cắt gốc)*" if item.get("figure_bytes") else ""
        st.markdown(
            f"**Câu {idx_q + 1}:** {item['question']} — *Đáp án: {LETTERS[item['correct_idx']]}*{badge_fig}"
        )
    with col_del:
        if st.button("Xóa", key=f"del_{idx_q}"):
            st.session_state.questions.pop(idx_q)
            st.rerun()

if st.session_state.questions:
    if st.button("Xuất file PowerPoint (.pptx)", type="primary"):
        pptx_bytes = build_pptx(st.session_state.questions)
        st.download_button(
            label="Tải xuống file Trac_Nghiem_16_9.pptx",
            data=pptx_bytes,
            file_name="Trac_Nghiem_16_9.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        )