import base64
import io
import json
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


def import_questions_json(raw_json: str) -> list[dict]:
    data = json.loads(raw_json)
    if not isinstance(data, list):
        raise ValueError("File JSON phải chứa danh sách (mảng) các câu hỏi.")
    loaded = []
    for idx, item in enumerate(data, start=1):
        if "question" not in item or "options" not in item or len(item["options"]) != 4:
            raise ValueError(f"Câu hỏi số {idx} thiếu trường 'question' hoặc chưa đủ 4 đáp án.")
        fig_bytes = base64.b64decode(item["figure_base64"]) if item.get("figure_base64") else None
        loaded.append({
            "question": str(item["question"]),
            "options": [str(x) for x in item["options"]],
            "correct_idx": int(item.get("correct_idx", 0)),
            "solution": str(item.get("solution", "")),
            "figure_bytes": fig_bytes,
        })
    return loaded


def render_latex_png(tex: str, font_pt: int = 32, color: str = "#0F172A"):
    dpi = 350
    fig = plt.figure(figsize=(0.1, 0.1), dpi=dpi)
    fig.patch.set_alpha(0.0)
    txt = fig.text(0, 0, f"${tex}$", fontsize=font_pt, color=color, ha="left", va="baseline")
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


def parse_rich_text(raw: str):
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


def draw_rich_line(slide, raw_text, left, top, max_width, line_height, font_pt, color_rgb, color_hex, bold=False):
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
            r = tf.paragraphs[0].add_run()
            r.text = val
            r.font.name = "Calibri"
            r.font.size = Pt(font_pt)
            r.font.bold = bold
            r.font.color.rgb = color_rgb
            cur_x += len(val) * char_w
        elif kind == "tex":
            buf, w_in, h_in = render_latex_png(val, font_pt=font_pt, color=color_hex)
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

        # Slide 1: Câu hỏi
        s1 = prs.slides.add_slide(blank)
        s1.background.fill.solid()
        s1.background.fill.fore_color.rgb = c_bg

        hdr = add_card(s1, 0.5, 0.2, 12.333, 0.52, c_navy, c_navy, 0)
        hdr.adjustments[0] = 0.2
        htf = hdr.text_frame
        htf.margin_left = Inches(0.25)
        htf.vertical_anchor = MSO_ANCHOR.MIDDLE
        hr = htf.paragraphs[0].add_run()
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
            fig_box_l, fig_box_w = 6.95, 5.88
            add_card(s1, fig_box_l, content_top, fig_box_w, avail_h, c_white, c_bdr, 1.5)
            im_f = Image.open(io.BytesIO(fig_bytes))
            aspect = im_f.width / im_f.height
            aw, ah = fig_box_w * 0.88, avail_h * 0.88
            dh, dw = (ah, ah * aspect) if (aw / ah > aspect) else (aw / aspect, aw)
            s1.shapes.add_picture(
                io.BytesIO(fig_bytes),
                Inches(fig_box_l + (fig_box_w - dw) / 2.0),
                Inches(content_top + (avail_h - dh) / 2.0),
                width=Inches(dw), height=Inches(dh),
            )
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
                    s1, q["options"][idx], left=0.72 + b_sz + 0.22, top=cy + (card_h - 0.55) / 2.0,
                    max_width=opt_w - b_sz - 0.45, line_height=0.55, font_pt=28,
                    color_rgb=c_dark, color_hex="#0F172A", bold=True,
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
                    s1, q["options"][idx], left=cx + 0.22 + b_sz + 0.25, top=cy + (card_h - 0.62) / 2.0,
                    max_width=card_w - b_sz - 0.60, line_height=0.62, font_pt=32,
                    color_rgb=c_dark, color_hex="#0F172A", bold=True,
                )

        # Slide 2: Đáp án & Lời giải
        s2 = prs.slides.add_slide(blank)
        s2.background.fill.solid()
        s2.background.fill.fore_color.rgb = c_bg

        ans_letter = LETTERS[q["correct_idx"]]
        hdr2 = add_card(s2, 0.5, 0.2, 12.333, 0.52, c_green_hdr, c_green_hdr, 0)
        hdr2.adjustments[0] = 0.2
        htf2 = hdr2.text_frame
        htf2.margin_left = Inches(0.25)
        htf2.vertical_anchor = MSO_ANCHOR.MIDDLE
        hr2 = htf2.paragraphs[0].add_run()
        hr2.text = f"ĐÁP ÁN & LỜI GIẢI — CÂU {i}   |   ĐÁP ÁN ĐÚNG: {ans_letter}"
        hr2.font.name = "Calibri"
        hr2.font.size = Pt(18)
        hr2.font.bold = True
        hr2.font.color.rgb = c_white

        recap_end = draw_rich_line(
            s2, q["question"], left=0.55, top=0.82, max_width=12.23,
            line_height=0.40, font_pt=20, color_rgb=c_mid, color_hex="#475569", bold=False
        )
        row_top, row_h, opt_gap = recap_end + 0.12, 0.92, 0.18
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
            btf.paragraphs[0].alignment = PP_ALIGN.CENTER
            br = btf.paragraphs[0].add_run()
            br.text = LETTERS[idx]
            br.font.name = "Calibri"
            br.font.size = Pt(21)
            br.font.bold = True
            br.font.color.rgb = c_white

            draw_rich_line(
                s2, q["options"][idx], left=ox + 0.14 + b_sz + 0.14, top=row_top + (row_h - 0.46) / 2.0,
                max_width=opt_w - b_sz - 0.32, line_height=0.46, font_pt=22,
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
            dh, dw = (ah, ah * aspect) if (aw / ah > aspect) else (aw / aspect, aw)
            s2.shapes.add_picture(
                io.BytesIO(fig_bytes),
                Inches(fig_l + (fig_w - dw) / 2.0),
                Inches(sol_top + (sol_h - dh) / 2.0),
                width=Inches(dw), height=Inches(dh),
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