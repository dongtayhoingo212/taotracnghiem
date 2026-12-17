import base64
import io
import json
import re
import numpy as np
from PIL import Image
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

plt.rcParams["mathtext.fontset"] = "cm"
plt.rcParams["font.family"] = "serif"

LETTERS = ["A", "B", "C", "D"]
SUB_LETTERS = ["a)", "b)", "c)", "d)", "e)", "f)"]
TYPE_LABELS = {
    "mcq": "Trắc nghiệm (A/B/C/D)",
    "true_false": "Đúng / Sai",
    "fill_blank": "Điền vào chỗ trống (...)",
    "essay": "Tự luận",
}


def import_questions_json(raw_json: str) -> list[dict]:
    """Đọc chuỗi JSON (tương thích cả định dạng cũ và 4 dạng bài mới kèm hình vẽ lời giải)."""
    data = json.loads(raw_json)
    if not isinstance(data, list):
        raise ValueError("File JSON phải chứa danh sách (mảng) các câu hỏi.")
    loaded = []
    for item in data:
        q_type = str(item.get("type", "mcq")).strip().lower()
        if q_type not in TYPE_LABELS:
            q_type = "mcq"
        fig_bytes = base64.b64decode(item["figure_base64"]) if item.get("figure_base64") else None
        sol_fig_bytes = base64.b64decode(item["sol_figure_base64"]) if item.get("sol_figure_base64") else None
        opts = [str(x) for x in (item.get("options") or ["", "", "", ""])]
        if len(opts) < 4:
            opts += [""] * (4 - len(opts))
        loaded.append({
            "type": q_type,
            "question": str(item.get("question", "")),
            "options": opts[:4],
            "correct_idx": max(0, min(3, int(item.get("correct_idx", 0) or 0))),
            "statements": item.get("statements") or [],
            "answer": str(item.get("answer", "") or ""),
            "solution": str(item.get("solution", "") or ""),
            "figure_bytes": fig_bytes,
            "sol_figure_bytes": sol_fig_bytes,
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
    return re.sub(r"\s+", " ", s).strip()


def render_latex_png(tex: str, font_pt: int = 32, color: str = "#000000"):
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


def normalize_plain_text_and_math(raw: str) -> str:
    """Tự động sửa lỗi thiếu dấu $, thiếu } của tập hợp và bọc $...$ cho công thức."""
    raw = raw.strip()
    raw = re.sub(r"\\\{([^}]*?)\\(?=\s*\$|\s*$)", r"\\{\1\\}", raw)
    if raw.count("$") % 2 == 1:
        if raw.endswith("."):
            raw = raw[:-1] + "$."
        else:
            raw = raw + "$"

    segments = re.split(r"(\$[^$]+\$)", raw)
    out = []
    for seg in segments:
        if seg.startswith("$") and seg.endswith("$"):
            inner = seg[1:-1]
            if inner.count(r"\{") > inner.count(r"\}"):
                inner += r"\}" * (inner.count(r"\{") - inner.count(r"\}"))
            out.append(f"${inner}$")
        else:
            seg = re.sub(r"(\\\{[^}]+\\\})", r"$\1$", seg)
            seg = re.sub(r"\b(\d+)\s*(mm|cm|dm|m|km)\^(\d+)\b", r"$\1\\mathrm{\2}^{\3}$", seg)
            seg = re.sub(r"\b([a-zA-Z])\^(\d+)\b", r"$\1^{\2}$", seg)
            seg = seg.replace(r"\{", "{").replace(r"\}", "}")
            out.append(seg)
    return "".join(out)


def parse_rich_text(raw: str):
    raw = normalize_plain_text_and_math(raw)
    parts = []
    idx = 0
    n = len(raw)
    while idx < n:
        start = raw.find("$", idx)
        if start == -1:
            if raw[idx:]:
                parts.append(("txt", raw[idx:]))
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


def _estimate_text_width(text: str, font_pt: int, bold: bool = False) -> float:
    """Ước lượng độ rộng chuỗi chữ Calibri tiếng Việt sát thực tế để tránh đè công thức."""
    pt_to_in = 1.0 / 72.0
    scale = 1.08 if bold else 1.0
    narrow = set("iltjfr1.,;:!'\"|()[] ")
    wide = set("mwMWĐÔƠƯÂÊĂ")
    total = 0.0
    for ch in text:
        if ch in narrow:
            total += 0.30
        elif ch in wide:
            total += 0.76
        elif ch.isupper():
            total += 0.63
        else:
            total += 0.52
    return total * font_pt * pt_to_in * scale


def draw_rich_line(slide, raw_text, left, top, max_width, line_height, font_pt, color_rgb, color_hex, bold=False):
    items = parse_rich_text(raw_text)
    cur_x = left

    def _add_txt_box(txt_str, x_pos, y_pos, width_in, font_name="Calibri"):
        tb = slide.shapes.add_textbox(Inches(x_pos), Inches(y_pos), Inches(max(0.15, width_in + 0.08)), Inches(line_height))
        tf = tb.text_frame
        tf.word_wrap = False
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        r = tf.paragraphs[0].add_run()
        r.text = txt_str
        r.font.name = font_name
        r.font.size = Pt(font_pt)
        r.font.bold = bold
        r.font.color.rgb = color_rgb

    for kind, val in items:
        if kind == "txt":
            tokens = re.findall(r"\S+\s*|\s+", val)
            chunk = ""
            chunk_w = 0.0
            for tok in tokens:
                tok_w = _estimate_text_width(tok, font_pt, bold)
                is_punct = tok.strip() in {".", ",", ";", ":", ")"}
                if not is_punct and cur_x + chunk_w + tok_w > left + max_width and (cur_x > left or chunk):
                    if chunk:
                        _add_txt_box(chunk, cur_x, top, chunk_w)
                        chunk = ""
                        chunk_w = 0.0
                    cur_x = left
                    top += line_height
                    tok = tok.lstrip()
                    tok_w = _estimate_text_width(tok, font_pt, bold)
                chunk += tok
                chunk_w += tok_w
            if chunk:
                _add_txt_box(chunk, cur_x, top, chunk_w)
                cur_x += chunk_w

        elif kind == "tex":
            buf, w_in, h_in = render_latex_png(val, font_pt=font_pt, color=color_hex)
            if buf is None:
                fallback_txt = latex_to_unicode_fallback(val)
                est_w = _estimate_text_width(fallback_txt, font_pt, bold)
                if cur_x + est_w > left + max_width and cur_x > left:
                    cur_x = left
                    top += line_height
                _add_txt_box(fallback_txt, cur_x, top, est_w, font_name="Cambria Math")
                cur_x += est_w
            else:
                if cur_x > left:
                    cur_x += 0.06
                if w_in > max_width:
                    scale = max_width / w_in
                    w_in = max_width
                    h_in = h_in * scale
                if cur_x + w_in > left + max_width and cur_x > left:
                    cur_x = left
                    top += line_height
                pic_y = top + max(0.0, (line_height - h_in) / 2.0)
                slide.shapes.add_picture(buf, Inches(cur_x), Inches(pic_y), width=Inches(w_in), height=Inches(h_in))
                cur_x += w_in + 0.05

    return top + line_height


def draw_multiline_rich(slide, text, left, top, max_width, line_height, font_pt, color_rgb, color_hex, bold=False, max_y=7.0):
    cur_y = top
    for line in text.splitlines():
        if line.strip():
            if cur_y + line_height > max_y:
                break
            cur_y = draw_rich_line(
                slide, line.strip(), left, cur_y, max_width, line_height, font_pt, color_rgb, color_hex, bold=bold
            )
    return cur_y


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


def place_figure_in_box(slide, fig_bytes, left, top, width, height, c_white, c_bdr):
    add_card(slide, left, top, width, height, c_white, c_bdr, 1.5)
    im_f = Image.open(io.BytesIO(fig_bytes))
    aspect = im_f.width / im_f.height
    aw, ah = width * 0.88, height * 0.88
    dh, dw = (ah, ah * aspect) if (aw / ah > aspect) else (aw / aspect, aw)
    slide.shapes.add_picture(
        io.BytesIO(fig_bytes),
        Inches(left + (width - dw) / 2.0),
        Inches(top + (height - dh) / 2.0),
        width=Inches(dw),
        height=Inches(dh),
    )


def build_pptx(questions: list[dict]) -> bytes:
    """Dựng file PowerPoint 16:9 (tự ngắt dòng, tự tách nhiều slide & chèn hình vẽ lời giải)."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    c_bg = RGBColor(248, 250, 252)
    c_white = RGBColor(255, 255, 255)
    c_navy = RGBColor(30, 58, 138)
    c_blue_bg = RGBColor(239, 246, 255)
    c_blue_bdr = RGBColor(147, 197, 253)
    c_black = RGBColor(0, 0, 0)
    c_bdr = RGBColor(203, 213, 225)
    c_green_hdr = RGBColor(22, 101, 52)
    c_green_bg = RGBColor(220, 252, 231)
    c_green_bdr = RGBColor(22, 163, 74)
    c_green_txt = RGBColor(20, 83, 45)
    c_red_bg = RGBColor(254, 226, 226)
    c_red_bdr = RGBColor(220, 38, 38)
    c_amber_bg = RGBColor(254, 243, 199)
    c_amber_bdr = RGBColor(217, 119, 6)
    c_dim_bg = RGBColor(241, 245, 249)
    c_dim_txt = RGBColor(148, 163, 184)

    for i, q in enumerate(questions, start=1):
        q_type = q.get("type", "mcq")
        fig_bytes = q.get("figure_bytes")
        has_fig = fig_bytes is not None
        type_title = TYPE_LABELS.get(q_type, "Trắc nghiệm").upper()

        # =====================================================================
        # SLIDE 1: ĐỀ BÀI
        # =====================================================================
        s1 = prs.slides.add_slide(blank)
        s1.background.fill.solid()
        s1.background.fill.fore_color.rgb = c_bg

        hdr = add_card(s1, 0.5, 0.2, 12.333, 0.52, c_navy, c_navy, 0)
        hdr.adjustments[0] = 0.2
        htf = hdr.text_frame
        htf.margin_left = Inches(0.25)
        htf.vertical_anchor = MSO_ANCHOR.MIDDLE
        hr = htf.paragraphs[0].add_run()
        hr.text = f"CÂU {i} / {len(questions)}   •   {type_title}"
        hr.font.name = "Calibri"
        hr.font.size = Pt(18)
        hr.font.bold = True
        hr.font.color.rgb = c_white

        if q_type == "mcq":
            q_end_y = draw_multiline_rich(
                s1, q["question"], 0.55, 0.84, 12.23, 0.54, 30, c_black, "#000000", bold=True, max_y=3.2
            )
            content_top = max(1.95, q_end_y + 0.18)
            avail_h = 7.22 - content_top

            if has_fig:
                place_figure_in_box(s1, fig_bytes, 6.95, content_top, 5.88, avail_h, c_white, c_bdr)
                opt_w, gap_y = 6.15, 0.16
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
                    btf.paragraphs[0].alignment = PP_ALIGN.CENTER
                    br = btf.paragraphs[0].add_run()
                    br.text = LETTERS[idx]
                    br.font.name = "Calibri"
                    br.font.size = Pt(26)
                    br.font.bold = True
                    br.font.color.rgb = c_white
                    draw_rich_line(
                        s1, q["options"][idx], 0.72 + b_sz + 0.22, cy + (card_h - 0.55) / 2.0,
                        opt_w - b_sz - 0.45, 0.55, 28, c_black, "#000000", bold=True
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
                    btf.paragraphs[0].alignment = PP_ALIGN.CENTER
                    br = btf.paragraphs[0].add_run()
                    br.text = LETTERS[idx]
                    br.font.name = "Calibri"
                    br.font.size = Pt(28)
                    br.font.bold = True
                    br.font.color.rgb = c_white
                    draw_rich_line(
                        s1, q["options"][idx], cx + 0.22 + b_sz + 0.25, cy + (card_h - 0.62) / 2.0,
                        card_w - b_sz - 0.60, 0.62, 32, c_black, "#000000", bold=True
                    )

        elif q_type == "true_false":
            q_end_y = draw_multiline_rich(
                s1, q["question"], 0.55, 0.84, 12.23, 0.50, 28, c_black, "#000000", bold=True, max_y=2.6
            )
            content_top = max(1.85, q_end_y + 0.16)
            avail_h = 7.22 - content_top
            stmts = q.get("statements") or []
            row_w = 7.65 if has_fig else 12.23
            if has_fig:
                place_figure_in_box(s1, fig_bytes, 0.55 + row_w + 0.22, content_top, 12.23 - row_w - 0.22, avail_h, c_white, c_bdr)

            n_st = max(1, len(stmts))
            gap_y = 0.16
            row_h = min(1.25, (avail_h - (n_st - 1) * gap_y) / n_st)
            for idx, st_item in enumerate(stmts):
                ry = content_top + idx * (row_h + gap_y)
                add_card(s1, 0.55, ry, row_w, row_h, c_white, c_blue_bdr, 1.5)
                prefix = SUB_LETTERS[idx] if idx < len(SUB_LETTERS) else f"{idx+1})"
                draw_rich_line(
                    s1, f"{prefix} {st_item['text']}", 0.78, ry + (row_h - 0.50) / 2.0,
                    row_w - 2.15, 0.50, 24, c_black, "#000000", bold=False
                )
                box_tf = add_card(s1, 0.55 + row_w - 1.70, ry + (row_h - 0.54) / 2.0, 1.50, 0.54, c_dim_bg, c_bdr, 1.2)
                btf = box_tf.text_frame
                btf.vertical_anchor = MSO_ANCHOR.MIDDLE
                btf.paragraphs[0].alignment = PP_ALIGN.CENTER
                br = btf.paragraphs[0].add_run()
                br.text = "Đ / S ?"
                br.font.name = "Calibri"
                br.font.size = Pt(20)
                br.font.bold = True
                br.font.color.rgb = c_black

        elif q_type == "fill_blank":
            text_w = 7.4 if has_fig else 12.23
            q_end_y = draw_multiline_rich(
                s1, q["question"], 0.55, 0.95, text_w, 0.62, 32, c_black, "#000000", bold=True, max_y=5.2
            )
            if has_fig:
                place_figure_in_box(s1, fig_bytes, 0.55 + text_w + 0.25, 0.95, 12.23 - text_w - 0.25, 6.20, c_white, c_bdr)
            ans_top = max(4.6, q_end_y + 0.45)
            ans_card = add_card(s1, 0.55, ans_top, text_w, 1.55, c_amber_bg, c_amber_bdr, 2.0)
            atf = ans_card.text_frame
            atf.margin_left = Inches(0.35)
            atf.vertical_anchor = MSO_ANCHOR.MIDDLE
            ar = atf.paragraphs[0].add_run()
            ar.text = "Đáp án cần điền:  ................................................"
            ar.font.name = "Calibri"
            ar.font.size = Pt(28)
            ar.font.bold = True
            ar.font.color.rgb = c_black

        else:
            text_w = 7.55 if has_fig else 12.23
            add_card(s1, 0.55, 0.88, text_w, 6.32, c_white, c_blue_bdr, 1.75)
            draw_multiline_rich(
                s1, q["question"], 0.85, 1.15, text_w - 0.60, 0.58, 28, c_black, "#000000", bold=True, max_y=6.95
            )
            if has_fig:
                place_figure_in_box(s1, fig_bytes, 0.55 + text_w + 0.22, 0.88, 12.23 - text_w - 0.22, 6.32, c_white, c_bdr)

        # =====================================================================
        # SLIDE 2: ĐÁP ÁN & LỜI GIẢI CHI TIẾT (Kèm hình tự vẽ nếu là bài hình học)
        # =====================================================================
        sol_fig = q.get("sol_figure_bytes") or fig_bytes
        has_sol_fig = sol_fig is not None

        s2 = prs.slides.add_slide(blank)
        s2.background.fill.solid()
        s2.background.fill.fore_color.rgb = c_bg

        if q_type == "mcq":
            hdr2_text = f"ĐÁP ÁN & LỜI GIẢI — CÂU {i}   |   ĐÁP ÁN ĐÚNG: {LETTERS[q['correct_idx']]}"
        elif q_type == "true_false":
            hdr2_text = f"ĐÁP ÁN ĐÚNG / SAI — CÂU {i}"
        elif q_type == "fill_blank":
            hdr2_text = f"ĐÁP ÁN ĐIỀN KHUYẾT & LỜI GIẢI — CÂU {i}"
        else:
            hdr2_text = f"HƯỚNG DẪN GIẢI TỰ LUẬN — CÂU {i}"

        hdr2 = add_card(s2, 0.5, 0.2, 12.333, 0.52, c_green_hdr, c_green_hdr, 0)
        hdr2.adjustments[0] = 0.2
        htf2 = hdr2.text_frame
        htf2.margin_left = Inches(0.25)
        htf2.vertical_anchor = MSO_ANCHOR.MIDDLE
        hr2 = htf2.paragraphs[0].add_run()
        hr2.text = hdr2_text
        hr2.font.name = "Calibri"
        hr2.font.size = Pt(18)
        hr2.font.bold = True
        hr2.font.color.rgb = c_white

        recap_txt = q["question"].splitlines()[0] if q["question"] else ""
        recap_end = draw_rich_line(s2, recap_txt, 0.55, 0.82, 12.23, 0.40, 20, c_black, "#000000", bold=False)

        if q_type == "mcq":
            row_top, row_h, opt_gap = recap_end + 0.12, 0.92, 0.18
            opt_w = (12.23 - 3 * opt_gap) / 4.0
            for idx in range(4):
                is_ok = idx == q["correct_idx"]
                ox = 0.55 + idx * (opt_w + opt_gap)
                add_card(s2, ox, row_top, opt_w, row_h, c_green_bg if is_ok else c_dim_bg, c_green_bdr if is_ok else c_bdr, 2.5 if is_ok else 1.0)
                b_sz = 0.48
                bdg = add_card(s2, ox + 0.14, row_top + (row_h - b_sz) / 2.0, b_sz, b_sz, c_green_bdr if is_ok else c_dim_txt, c_green_bdr if is_ok else c_dim_txt, 0)
                bdg.adjustments[0] = 0.25
                btf = bdg.text_frame
                btf.margin_left = btf.margin_right = btf.margin_top = btf.margin_bottom = 0
                btf.vertical_anchor = MSO_ANCHOR.MIDDLE
                btf.paragraphs[0].alignment = PP_ALIGN.CENTER
                br = btf.paragraphs[0].add_run()
                br.text = LETTERS[idx]
                br.font.name = "Calibri"
                br.font.size = Pt(21)
                br.font.bold = True
                br.font.color.rgb = c_white
                draw_rich_line(
                    s2, q["options"][idx], ox + 0.14 + b_sz + 0.14, row_top + (row_h - 0.46) / 2.0,
                    opt_w - b_sz - 0.32, 0.46, 22, c_green_txt if is_ok else c_dim_txt,
                    "#14532D" if is_ok else "#94A3B8", bold=is_ok
                )
            sol_top = row_top + row_h + 0.18

        elif q_type == "true_false":
            stmts = q.get("statements") or []
            cur_y = recap_end + 0.12
            for idx, st_item in enumerate(stmts):
                is_t = bool(st_item.get("is_true", True))
                rh = 0.68
                add_card(s2, 0.55, cur_y, 12.23, rh, c_green_bg if is_t else c_red_bg, c_green_bdr if is_t else c_red_bdr, 1.5)
                prefix = SUB_LETTERS[idx] if idx < len(SUB_LETTERS) else f"{idx+1})"
                draw_rich_line(
                    s2, f"{prefix} {st_item['text']}", 0.78, cur_y + (rh - 0.42) / 2.0,
                    10.2, 0.42, 21, c_black, "#000000", bold=False
                )
                bdg = add_card(s2, 11.20, cur_y + (rh - 0.46) / 2.0, 1.38, 0.46, c_green_bdr if is_t else c_red_bdr, c_green_bdr if is_t else c_red_bdr, 0)
                btf = bdg.text_frame
                btf.vertical_anchor = MSO_ANCHOR.MIDDLE
                btf.paragraphs[0].alignment = PP_ALIGN.CENTER
                br = btf.paragraphs[0].add_run()
                br.text = "ĐÚNG" if is_t else "SAI"
                br.font.name = "Calibri"
                br.font.size = Pt(19)
                br.font.bold = True
                br.font.color.rgb = c_white
                cur_y += rh + 0.10
            sol_top = cur_y + 0.10

        elif q_type == "fill_blank":
            ans_top = recap_end + 0.14
            add_card(s2, 0.55, ans_top, 12.23, 0.96, c_green_bg, c_green_bdr, 2.5)
            draw_rich_line(
                s2, f"Đáp án đúng:  {q.get('answer', '')}", 0.85, ans_top + 0.22,
                11.6, 0.52, 28, c_green_txt, "#14532D", bold=True
            )
            sol_top = ans_top + 1.12

        else:
            sol_top = recap_end + 0.16

        # Chia trang tự động cho lời giải
        sol_lines = [ln.strip() for ln in q.get("solution", "").splitlines() if ln.strip()]
        sol_h = max(1.6, 7.22 - sol_top)
        line_h_1 = 0.46 if has_sol_fig else 0.50
        max_lines_page1 = max(2, int((sol_h - 0.65) / line_h_1))
        max_lines_next = 11

        pages = []
        if sol_lines:
            pages.append(sol_lines[:max_lines_page1])
            rem = sol_lines[max_lines_page1:]
            while rem:
                pages.append(rem[:max_lines_next])
                rem = rem[max_lines_next:]
        else:
            pages.append([])

        first_sol_text = "\n".join(pages[0])
        if has_sol_fig:
            sol_w = 7.75
            add_card(s2, 0.55, sol_top, sol_w, sol_h, c_blue_bg, c_blue_bdr, 1.75)
            lbl = s2.shapes.add_textbox(Inches(0.8), Inches(sol_top + 0.12), Inches(5.0), Inches(0.38))
            lr = lbl.text_frame.paragraphs[0].add_run()
            lr.text = "HƯỚNG DẪN GIẢI:" if len(pages) == 1 else f"HƯỚNG DẪN GIẢI (Trang 1/{len(pages)}):"
            lr.font.name = "Calibri"
            lr.font.size = Pt(20)
            lr.font.bold = True
            lr.font.color.rgb = c_black
            draw_multiline_rich(
                s2, first_sol_text, 0.80, sol_top + 0.54, sol_w - 0.50, line_h_1, 22, c_black, "#000000", bold=False, max_y=7.12
            )
            place_figure_in_box(s2, sol_fig, 0.55 + sol_w + 0.22, sol_top, 12.23 - sol_w - 0.22, sol_h, c_white, c_bdr)
        else:
            add_card(s2, 0.55, sol_top, 12.23, sol_h, c_blue_bg, c_blue_bdr, 1.75)
            lbl = s2.shapes.add_textbox(Inches(0.82), Inches(sol_top + 0.14), Inches(5.5), Inches(0.40))
            lr = lbl.text_frame.paragraphs[0].add_run()
            lr.text = "HƯỚNG DẪN GIẢI:" if len(pages) == 1 else f"HƯỚNG DẪN GIẢI (Trang 1/{len(pages)}):"
            lr.font.name = "Calibri"
            lr.font.size = Pt(21)
            lr.font.bold = True
            lr.font.color.rgb = c_black
            draw_multiline_rich(
                s2, first_sol_text, 0.82, sol_top + 0.58, 11.70, line_h_1, 24, c_black, "#000000", bold=False, max_y=7.12
            )

        # Tạo thêm slide tiếp theo nếu lời giải nhiều hơn 1 trang
        for p_idx, p_lines in enumerate(pages[1:], start=2):
            s_ext = prs.slides.add_slide(blank)
            s_ext.background.fill.solid()
            s_ext.background.fill.fore_color.rgb = c_bg

            hdr_e = add_card(s_ext, 0.5, 0.2, 12.333, 0.52, c_green_hdr, c_green_hdr, 0)
            hdr_e.adjustments[0] = 0.2
            htfe = hdr_e.text_frame
            htfe.margin_left = Inches(0.25)
            htfe.vertical_anchor = MSO_ANCHOR.MIDDLE
            hre = htfe.paragraphs[0].add_run()
            hre.text = f"HƯỚNG DẪN GIẢI — CÂU {i} (TIẾP THEO — TRANG {p_idx}/{len(pages)})"
            hre.font.name = "Calibri"
            hre.font.size = Pt(18)
            hre.font.bold = True
            hre.font.color.rgb = c_white

            if has_sol_fig:
                sol_w = 7.75
                add_card(s_ext, 0.55, 0.88, sol_w, 6.34, c_blue_bg, c_blue_bdr, 1.75)
                draw_multiline_rich(
                    s_ext, "\n".join(p_lines), 0.80, 1.08, sol_w - 0.50, 0.48, 22, c_black, "#000000", bold=False, max_y=7.12
                )
                place_figure_in_box(s_ext, sol_fig, 0.55 + sol_w + 0.22, 0.88, 12.23 - sol_w - 0.22, 6.34, c_white, c_bdr)
            else:
                add_card(s_ext, 0.55, 0.88, 12.23, 6.34, c_blue_bg, c_blue_bdr, 1.75)
                draw_multiline_rich(
                    s_ext, "\n".join(p_lines), 0.82, 1.08, 11.70, 0.52, 24, c_black, "#000000", bold=False, max_y=7.12
                )

    out = io.BytesIO()
    prs.save(out)
    out.seek(0)
    return out.getvalue()
