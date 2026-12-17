import base64
import io
import json
import math
import os
import re
import time
import numpy as np
from PIL import Image, ImageEnhance
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import patches
import streamlit as st
from streamlit_paste_button import paste_image_button
from google import genai
from google.genai import types
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from docx import Document
from docx.shared import Inches as DocxInches, Pt as DocxPt, Cm as DocxCm, RGBColor as DocxRGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

st.set_page_config(page_title="Tạo Slide & Đề Word Bài Tập Toán", layout="wide")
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


def render_geometry_code(code_str: str) -> bytes | None:
    """Chạy mã matplotlib do AI sinh ra để tạo ảnh hình học PNG 300 DPI sắc nét."""
    if not code_str or not code_str.strip():
        return None

    cleaned_lines = []
    for ln in code_str.splitlines():
        s = ln.strip()
        if (
            s.startswith("import ")
            or s.startswith("from ")
            or "plt.show(" in s
            or "plt.subplots(" in s
            or "plt.figure(" in s
        ):
            continue
        cleaned_lines.append(ln)
    clean_code = "\n".join(cleaned_lines)

    fig, ax = plt.subplots(figsize=(5.5, 5.5), dpi=300)
    fig.patch.set_alpha(0.0)
    ax.set_aspect("equal")
    ax.axis("off")

    safe_globals = {
        "__builtins__": {
            "range": range, "len": len, "min": min, "max": max, "abs": abs,
            "float": float, "int": int, "round": round, "zip": zip,
            "enumerate": enumerate, "sum": sum, "sorted": sorted,
            "list": list, "tuple": tuple, "dict": dict, "set": set,
            "str": str, "bool": bool, "pow": pow, "any": any, "all": all,
            "map": map, "filter": filter, "isinstance": isinstance, "print": lambda *a, **k: None,
        },
        "np": np,
        "math": math,
        "plt": plt,
        "patches": patches,
        "Circle": patches.Circle,
        "Arc": patches.Arc,
        "Polygon": patches.Polygon,
        "FancyArrowPatch": patches.FancyArrowPatch,
    }
    safe_locals = {"fig": fig, "ax": ax}
    try:
        exec(clean_code, safe_globals, safe_locals)
        ax.set_aspect("equal")
        ax.axis("off")
        buf = io.BytesIO()
        fig.savefig(buf, format="png", dpi=300, bbox_inches="tight", pad_inches=0.15, transparent=True)
        plt.close(fig)
        buf.seek(0)
        return buf.getvalue()
    except Exception as exc:
        plt.close(fig)
        st.warning(f"Mã vẽ hình AI sinh ra có lỗi nhỏ: {exc}")
        return None


def regenerate_geometry_with_gemini(
    question_text: str,
    solution_text: str = "",
    user_note: str = "",
    model_name: str = "gemini-3.8-flash",
) -> dict[str, bytes]:
    """Gọi Gemini API viết lại mã matplotlib vẽ hình học lũy tiến theo từng ý a, b, c..."""
    client = get_gemini_client()
    if client is None:
        raise RuntimeError("Chưa cấu hình GEMINI_API_KEY trong Streamlit Secrets hoặc biến môi trường.")

    note_part = f"\nYêu cầu chỉnh sửa thêm từ giáo viên: {user_note}" if user_note.strip() else ""
    prompt = f"""
Bạn là chuyên gia vẽ hình Toán học THCS/THPT bằng Python matplotlib.
Hãy viết mã Python vẽ hình minh họa chính xác cho bài toán sau trên đối tượng `ax` đã tạo sẵn.
Trả về DUY NHẤT một đối tượng JSON hợp lệ có dạng từ điển theo từng ý:
{{
  "a": "Mã Python matplotlib vẽ hình CHỈ đến hết ý a...",
  "b": "Mã Python matplotlib vẽ hình đến hết ý b (GIỮ NGUYÊN tọa độ ý a, vẽ thêm nét/điểm ý b)...",
  "c": "Mã Python matplotlib vẽ hình đầy đủ đến hết ý c (GIỮ NGUYÊN tọa độ ý a, b, vẽ thêm nét/điểm ý c)..."
}}
(Nếu bài toán chỉ có 1 ý duy nhất, chỉ dùng 1 khóa duy nhất là `"all"`).

Đề bài:
{question_text}

Lời giải tham khảo:
{solution_text}
{note_part}

Quy tắc bắt buộc:
1. Chỉ trả về DUY NHẤT JSON hợp lệ (không bọc ```json, không giải thích).
2. Vẽ LŨY TIẾN: Ý nào chỉ vẽ giả thiết ban đầu và các điểm/đường của ý đó; TUYỆT ĐỐI KHÔNG vẽ trước đường/điểm của ý sau. Các điểm chung giữa các ý phải dùng CÙNG TỌA ĐỘ và CÙNG GIỚI HẠN TRỤC (`ax.set_xlim`, `ax.set_ylim`) để hình không bị nhảy khi chuyển slide.
3. Trong mỗi đoạn mã Python, chỉ sử dụng các biến có sẵn: `ax`, `np`, `math`, `patches`, `Circle`, `Arc`, `Polygon`, `FancyArrowPatch`. KHÔNG viết `import`, KHÔNG gọi `plt.show()` hay `plt.subplots()`.
4. Vẽ nét đậm rõ ràng (`linewidth=1.8`), chấm tròn các điểm (`ax.plot(..., 'ko', markersize=4)`), ghi tên điểm rõ không đè lên nét vẽ (`ax.text(..., fontsize=14, fontweight='bold')`), và vẽ ký hiệu góc vuông nếu có.
"""

    fallback_models = [model_name]
    for m in ["gemini-3.8-flash", "gemini-2.5-flash", "gemini-3.5-flash-lite"]:
        if m not in fallback_models:
            fallback_models.append(m)

    response = None
    last_err = None
    for m_name in fallback_models:
        for attempt in range(2):
            try:
                response = client.models.generate_content(
                    model=m_name,
                    contents=[prompt],
                    config=types.GenerateContentConfig(
                        temperature=0.2,
                        response_mime_type="application/json",
                    ),
                )
                break
            except Exception as e:
                last_err = e
                err_str = str(e)
                if "404" in err_str or "NOT_FOUND" in err_str:
                    break
                elif "503" in err_str or "429" in err_str or "UNAVAILABLE" in err_str:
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
    rendered_map = {}
    if isinstance(parsed, dict):
        for k, code_str in parsed.items():
            if isinstance(code_str, str) and code_str.strip():
                img_b = render_geometry_code(code_str)
                if img_b is not None:
                    rendered_map[str(k).strip().lower()] = img_b
    return rendered_map


def extract_quiz_with_gemini(file_bytes: bytes, mime_type: str, model_name: str = "gemini-3.8-flash") -> list[dict]:
    """Dùng Gemini API trích xuất đa dạng bài tập kèm tự cắt/vẽ hình lũy tiến theo từng ý."""
    client = get_gemini_client()
    if client is None:
        raise RuntimeError("Chưa cấu hình GEMINI_API_KEY trong Streamlit Secrets hoặc biến môi trường.")

    prompt = """
Bạn là chuyên gia số hóa đề thi Toán THCS/THPT Việt Nam.
Hãy trích xuất TẤT CẢ các bài tập có trong ảnh hoặc file PDF đính kèm thành một mảng JSON hợp lệ, phân loại đúng 1 trong 4 dạng:
- "mcq": Trắc nghiệm 4 lựa chọn A, B, C, D.
- "true_false": Câu hỏi Đúng / Sai (có 1 hoặc nhiều mệnh đề con a, b, c, d).
- "fill_blank": Câu hỏi điền vào chỗ trống (...) hoặc trả lời ngắn.
- "essay": Bài tập tự luận (tính toán, tìm x, chứng minh hình học, giải bài toán có lời văn).

Yêu cầu cấu trúc JSON cho từng phần tử:
{
  "type": "mcq" | "true_false" | "fill_blank" | "essay",
  "question": "Nội dung đề bài (nếu có nhiều ý nhỏ trong tự luận thì xuống dòng bằng \\n)...",
  "options": ["Đáp án A", "Đáp án B", "Đáp án C", "Đáp án D"],
  "correct_idx": 0,
  "statements": [
    {"text": "Nội dung mệnh đề a", "is_true": true},
    {"text": "Nội dung mệnh đề b", "is_true": false}
  ],
  "answer": "Đáp án cần điền vào chỗ trống (chỉ dùng cho fill_blank)",
  "solution": "Lời giải chi tiết từng bước bằng tiếng Việt, mỗi bước xuống dòng bằng \\n. Nếu bài có các ý a), b), c) thì bắt đầu mỗi ý trên 1 dòng mới bằng đúng ký hiệu a), b), c).",
  "figure_box": [ymin, xmin, ymax, xmax],
  "geometry_steps": {
    "a": "Mã Python matplotlib vẽ hình CHỈ đến hết ý a (dùng biến ax, np, math, patches, Circle, Arc, Polygon, FancyArrowPatch; KHÔNG import, KHÔNG plt.show())",
    "b": "Mã Python matplotlib vẽ hình đến hết ý b (GIỮ NGUYÊN tọa độ các điểm đã vẽ ở ý a, chỉ vẽ thêm nét/điểm của ý b)",
    "c": "Mã Python matplotlib vẽ hình đầy đủ đến hết ý c (GIỮ NGUYÊN tọa độ ý a, b, vẽ thêm nét/điểm của ý c)"
  }
}

Quy tắc bắt buộc:
1. Trả về DUY NHẤT mảng JSON hợp lệ (không bọc trong ```json hay thêm lời dẫn).
2. Với `mcq`: điền đủ 4 phần tử trong `options` (KHÔNG ghi lặp "A.", "B.", "C.", "D.") và `correct_idx` (0..3).
3. Với `true_false`: điền danh sách mệnh đề vào `statements` (KHÔNG ghi lặp "a)", "b)" ở đầu `text`).
4. Với `fill_blank`: giữ dấu `...` trong `question` và điền kết quả chính xác vào `answer`.
5. Với `essay`: trình bày đề bài rõ ràng trong `question`, giải chi tiết từng bước trong `solution`.
6. Quy tắc `figure_box`: Nếu câu có hình minh họa (hình học, biểu đồ, bảng số liệu, dãy chữ cái minh họa), trả về tọa độ khung bao quanh trọn vẹn hình theo thang 0–1000 `[ymin, xmin, ymax, xmax]`. Nếu không có hình, đặt `null`.
7. Toàn bộ công thức toán học, tập hợp ($\\{1; 3\\}$), số mũ ($20\\mathrm{cm}^2$) PHẢI đặt trong cặp dấu `$ ... $`. KHÔNG đặt chữ tiếng Việt có dấu bên trong `$ ... $`.
8. Quy tắc `geometry_steps`: Nếu là bài toán hình học (tam giác, đường tròn, tiếp tuyến, tứ giác...) mà đề gốc KHÔNG có sẵn hình vẽ (`figure_box` là `null`), BẮT BUỘC viết mã Python `matplotlib` vào `geometry_steps`.
   - Nếu bài có nhiều ý (`a`, `b`, `c`...), tách riêng từng khóa `"a"`, `"b"`, `"c"` theo nguyên tắc **vẽ lũy tiến** (ý nào chỉ vẽ giả thiết ban đầu và đối tượng của ý đó, TUYỆT ĐỐI KHÔNG vẽ trước đường/điểm của ý sau; các điểm chung giữa các ý phải dùng cùng tọa độ chính xác và cùng `ax.set_xlim`, `ax.set_ylim`).
   - Nếu bài hình chỉ có 1 ý duy nhất, dùng 1 khóa `"all"`.
   - Nếu không phải bài hình học hoặc đã có `figure_box`, đặt `null`.
9. QUY TẮC SƯ PHẠM BẮT BUỘC (CT GDPT 2018): Khi giải các bài toán hình học, TUYỆT ĐỐI KHÔNG ĐƯỢC SỬ DỤNG "Hệ quả của định lí Thales" (vì kiến thức này đã được tinh giản). Nếu cần lập tỉ số các cạnh song song, BẮT BUỘC phải chứng minh thông qua "hai tam giác đồng dạng" (g.g hoặc c.g.c) hoặc chỉ sử dụng "Định lí Thales thuận / đảo".
"""

    fallback_models = [model_name]
    for m in ["gemini-3.8-flash", "gemini-2.5-flash", "gemini-3.5-flash-lite"]:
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
                if "404" in err_str or "NOT_FOUND" in err_str:
                    break
                elif "503" in err_str or "429" in err_str or "UNAVAILABLE" in err_str:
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

    src_pil = Image.open(io.BytesIO(file_bytes)) if mime_type.startswith("image/") else None

    results = []
    for item in parsed:
        q_type = str(item.get("type", "mcq")).strip().lower()
        if q_type not in TYPE_LABELS:
            q_type = "mcq"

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

        sol_figures_by_part = {}
        sol_fig_bytes = None
        geo_steps = item.get("geometry_steps")
        if fig_bytes is None and isinstance(geo_steps, dict):
            for k, code_str in geo_steps.items():
                if isinstance(code_str, str) and code_str.strip():
                    rendered = render_geometry_code(code_str)
                    if rendered is not None:
                        sol_figures_by_part[str(k).strip().lower()] = rendered
            if sol_figures_by_part:
                sol_fig_bytes = list(sol_figures_by_part.values())[-1]
        elif fig_bytes is None and isinstance(item.get("geometry_code"), str) and item["geometry_code"].strip():
            sol_fig_bytes = render_geometry_code(item["geometry_code"])
            if sol_fig_bytes is not None:
                sol_figures_by_part["all"] = sol_fig_bytes

        opts = [str(o).strip() for o in (item.get("options") or [])]
        if q_type == "mcq" and len(opts) < 4:
            opts += [""] * (4 - len(opts))

        stmts = []
        for s in (item.get("statements") or []):
            if isinstance(s, dict) and s.get("text"):
                stmts.append({"text": str(s["text"]).strip(), "is_true": bool(s.get("is_true", True))})

        results.append({
            "type": q_type,
            "question": str(item.get("question", "")).strip(),
            "options": opts[:4],
            "correct_idx": max(0, min(3, int(item.get("correct_idx", 0) or 0))),
            "statements": stmts,
            "answer": str(item.get("answer", "") or "").strip(),
            "solution": str(item.get("solution", "") or "").strip(),
            "figure_bytes": fig_bytes,
            "sol_figure_bytes": sol_fig_bytes,
            "sol_figures_by_part": sol_figures_by_part,
        })
    return results


def export_questions_json(questions: list[dict]) -> str:
    serializable = []
    for q in questions:
        fig_b64 = base64.b64encode(q["figure_bytes"]).decode("utf-8") if q.get("figure_bytes") else None
        sol_fig_b64 = base64.b64encode(q["sol_figure_bytes"]).decode("utf-8") if q.get("sol_figure_bytes") else None
        sol_parts_b64 = {
            k: base64.b64encode(v).decode("utf-8")
            for k, v in (q.get("sol_figures_by_part") or {}).items()
            if v
        }
        serializable.append({
            "type": q.get("type", "mcq"),
            "question": q["question"],
            "options": q.get("options", ["", "", "", ""]),
            "correct_idx": q.get("correct_idx", 0),
            "statements": q.get("statements", []),
            "answer": q.get("answer", ""),
            "solution": q.get("solution", ""),
            "figure_base64": fig_b64,
            "sol_figure_base64": sol_fig_b64,
            "sol_figures_by_part_base64": sol_parts_b64,
        })
    return json.dumps(serializable, ensure_ascii=False, indent=2)


def import_questions_json(raw_json: str) -> list[dict]:
    data = json.loads(raw_json)
    if not isinstance(data, list):
        raise ValueError("File JSON phải chứa danh sách (mảng) các câu hỏi.")
    loaded = []
    for item in data:
        q_type = item.get("type", "mcq")
        if q_type not in TYPE_LABELS:
            q_type = "mcq"
        fig_bytes = base64.b64decode(item["figure_base64"]) if item.get("figure_base64") else None
        sol_fig_bytes = base64.b64decode(item["sol_figure_base64"]) if item.get("sol_figure_base64") else None
        sol_parts = {}
        for k, v in (item.get("sol_figures_by_part_base64") or {}).items():
            if v:
                sol_parts[str(k).strip().lower()] = base64.b64decode(v)
        if not sol_fig_bytes and sol_parts:
            sol_fig_bytes = list(sol_parts.values())[-1]
        loaded.append({
            "type": q_type,
            "question": str(item.get("question", "")),
            "options": [str(x) for x in (item.get("options") or ["", "", "", ""])][:4],
            "correct_idx": int(item.get("correct_idx", 0) or 0),
            "statements": item.get("statements") or [],
            "answer": str(item.get("answer", "") or ""),
            "solution": str(item.get("solution", "") or ""),
            "figure_bytes": fig_bytes,
            "sol_figure_bytes": sol_fig_bytes,
            "sol_figures_by_part": sol_parts,
        })
    return loaded


def clean_tex_for_matplotlib(tex: str) -> str:
    tex = re.sub(r"\\mathbb\{([A-Za-z])\}", r"\\mathbf{\1}", tex)
    tex = tex.replace(r"\dfrac", r"\frac").replace(r"\tfrac", r"\frac")
    tex = tex.replace(r"\mid", "|")
    tex = tex.replace(r"\le ", r"\leq ").replace(r"\ge ", r"\geq ")
    tex = tex.replace(r"\leqslant", r"\leq").replace(r"\geqslant", r"\geq")
    tex = tex.replace(r"\degree", r"^\circ").replace("°", r"^\circ")
    tex = re.sub(r"\\(?:text|mbox)\{([A-Za-z0-9\s.,+-=]+)\}", r"\\mathrm{\1}", tex)
    return tex.strip()


def latex_to_unicode_fallback(tex: str) -> str:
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


def split_solution_by_parts(sol_lines: list[str]) -> list[tuple[str, list[str]]]:
    """Tách danh sách dòng lời giải thành từng nhóm theo ý a), b), c)..."""
    groups = []
    cur_key = "all"
    cur_lines = []
    for ln in sol_lines:
        m = re.match(r"^(?:Ý\s+|Câu\s+)?([a-f])[\)\.:]\s*", ln, flags=re.IGNORECASE)
        if m:
            if cur_lines:
                groups.append((cur_key, cur_lines))
            cur_key = m.group(1).lower()
            cur_lines = [ln]
        else:
            cur_lines.append(ln)
    if cur_lines:
        groups.append((cur_key, cur_lines))
    return groups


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

        # --- SLIDE 1: ĐỀ BÀI ---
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

        # --- SLIDE 2+: ĐÁP ÁN & LỜI GIẢI CHI TIẾT (Vẽ hình lũy tiến theo từng ý a, b, c) ---
        sol_figs_map = q.get("sol_figures_by_part") or {}
        default_sol_fig = q.get("sol_figure_bytes") or fig_bytes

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

        # Chia trang lời giải theo từng ý (nếu có nhiều hình lũy tiến) hoặc chia trang thông thường
        sol_lines = [ln.strip() for ln in q.get("solution", "").splitlines() if ln.strip()]
        sol_h = max(1.6, 7.22 - sol_top)
        has_any_sol_fig = bool(sol_figs_map) or (default_sol_fig is not None)
        line_h_1 = 0.46 if has_any_sol_fig else 0.50
        max_lines_page1 = max(2, int((sol_h - 0.65) / line_h_1))
        max_lines_next = 11

        slide_specs = []  # list of (part_key, lines, fig_bytes)
        if len(sol_figs_map) > 1 and sol_lines:
            part_groups = split_solution_by_parts(sol_lines)
            for idx_g, (p_key, g_lines) in enumerate(part_groups):
                p_fig = sol_figs_map.get(p_key) or default_sol_fig
                limit = max_lines_page1 if idx_g == 0 else max_lines_next
                slide_specs.append((p_key, g_lines[:limit], p_fig))
                rem = g_lines[limit:]
                while rem:
                    slide_specs.append((p_key, rem[:max_lines_next], p_fig))
                    rem = rem[max_lines_next:]
        else:
            if sol_lines:
                slide_specs.append(("all", sol_lines[:max_lines_page1], default_sol_fig))
                rem = sol_lines[max_lines_page1:]
                while rem:
                    slide_specs.append(("all", rem[:max_lines_next], default_sol_fig))
                    rem = rem[max_lines_next:]
            else:
                slide_specs.append(("all", [], default_sol_fig))

        total_pages = len(slide_specs)
        first_key, first_lines, first_fig = slide_specs[0]
        first_sol_text = "\n".join(first_lines)
        part_tag = f" — Ý {first_key.upper()}" if first_key != "all" else ""

        if first_fig is not None:
            sol_w = 7.75
            add_card(s2, 0.55, sol_top, sol_w, sol_h, c_blue_bg, c_blue_bdr, 1.75)
            lbl = s2.shapes.add_textbox(Inches(0.8), Inches(sol_top + 0.12), Inches(6.2), Inches(0.38))
            lr = lbl.text_frame.paragraphs[0].add_run()
            lr.text = f"HƯỚNG DẪN GIẢI{part_tag}:" if total_pages == 1 else f"HƯỚNG DẪN GIẢI{part_tag} (Trang 1/{total_pages}):"
            lr.font.name = "Calibri"
            lr.font.size = Pt(20)
            lr.font.bold = True
            lr.font.color.rgb = c_black
            draw_multiline_rich(
                s2, first_sol_text, 0.80, sol_top + 0.54, sol_w - 0.50, line_h_1, 22, c_black, "#000000", bold=False, max_y=7.12
            )
            place_figure_in_box(s2, first_fig, 0.55 + sol_w + 0.22, sol_top, 12.23 - sol_w - 0.22, sol_h, c_white, c_bdr)
        else:
            add_card(s2, 0.55, sol_top, 12.23, sol_h, c_blue_bg, c_blue_bdr, 1.75)
            lbl = s2.shapes.add_textbox(Inches(0.82), Inches(sol_top + 0.14), Inches(6.5), Inches(0.40))
            lr = lbl.text_frame.paragraphs[0].add_run()
            lr.text = f"HƯỚNG DẪN GIẢI{part_tag}:" if total_pages == 1 else f"HƯỚNG DẪN GIẢI{part_tag} (Trang 1/{total_pages}):"
            lr.font.name = "Calibri"
            lr.font.size = Pt(21)
            lr.font.bold = True
            lr.font.color.rgb = c_black
            draw_multiline_rich(
                s2, first_sol_text, 0.82, sol_top + 0.58, 11.70, line_h_1, 24, c_black, "#000000", bold=False, max_y=7.12
            )

        # Tạo thêm slide tiếp theo cho từng ý / từng trang
        for p_idx, (p_key, p_lines, p_fig) in enumerate(slide_specs[1:], start=2):
            s_ext = prs.slides.add_slide(blank)
            s_ext.background.fill.solid()
            s_ext.background.fill.fore_color.rgb = c_bg

            p_tag = f" — Ý {p_key.upper()}" if p_key != "all" else ""
            hdr_e = add_card(s_ext, 0.5, 0.2, 12.333, 0.52, c_green_hdr, c_green_hdr, 0)
            hdr_e.adjustments[0] = 0.2
            htfe = hdr_e.text_frame
            htfe.margin_left = Inches(0.25)
            htfe.vertical_anchor = MSO_ANCHOR.MIDDLE
            hre = htfe.paragraphs[0].add_run()
            hre.text = f"HƯỚNG DẪN GIẢI — CÂU {i}{p_tag} (TRANG {p_idx}/{total_pages})"
            hre.font.name = "Calibri"
            hre.font.size = Pt(18)
            hre.font.bold = True
            hre.font.color.rgb = c_white

            if p_fig is not None:
                sol_w = 7.75
                add_card(s_ext, 0.55, 0.88, sol_w, 6.34, c_blue_bg, c_blue_bdr, 1.75)
                draw_multiline_rich(
                    s_ext, "\n".join(p_lines), 0.80, 1.08, sol_w - 0.50, 0.48, 22, c_black, "#000000", bold=False, max_y=7.12
                )
                place_figure_in_box(s_ext, p_fig, 0.55 + sol_w + 0.22, 0.88, 12.23 - sol_w - 0.22, 6.34, c_white, c_bdr)
            else:
                add_card(s_ext, 0.55, 0.88, 12.23, 6.34, c_blue_bg, c_blue_bdr, 1.75)
                draw_multiline_rich(
                    s_ext, "\n".join(p_lines), 0.82, 1.08, 11.70, 0.52, 24, c_black, "#000000", bold=False, max_y=7.12
                )

    out = io.BytesIO()
    prs.save(out)
    out.seek(0)
    return out.getvalue()


def _set_table_no_borders(table):
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "none")
        borders.append(el)
    tblPr.append(borders)


def build_docx(questions: list[dict], include_solutions: bool = True, exam_title: str = "ĐỀ BÀI TẬP TOÁN") -> bytes:
    """Xuất file Word (.docx) chuẩn đề thi Toán (Times New Roman 13pt, giữ $...$ tương thích MathType)."""
    doc = Document()

    for sec in doc.sections:
        sec.page_width = DocxCm(21.0)
        sec.page_height = DocxCm(29.7)
        sec.top_margin = DocxCm(1.8)
        sec.bottom_margin = DocxCm(1.8)
        sec.left_margin = DocxCm(2.0)
        sec.right_margin = DocxCm(1.8)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = DocxPt(13)
    normal.font.color.rgb = DocxRGBColor(0, 0, 0)

    def add_run_tnr(p, text, bold=False, italic=False, size=13):
        r = p.add_run(text)
        r.font.name = "Times New Roman"
        r.font.size = DocxPt(size)
        r.bold = bold
        r.italic = italic
        r.font.color.rgb = DocxRGBColor(0, 0, 0)
        return r

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_after = DocxPt(4)
    add_run_tnr(p_title, exam_title.upper(), bold=True, size=15)

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = DocxPt(12)
    add_run_tnr(p_sub, f"(Tổng số: {len(questions)} câu — Công thức dạng $...$ hỗ trợ chuyển đổi MathType Toggle TeX)", italic=True, size=11)

    for i, q in enumerate(questions, start=1):
        q_type = q.get("type", "mcq")
        q_text = normalize_plain_text_and_math(q.get("question", ""))
        lines = [ln.strip() for ln in q_text.splitlines() if ln.strip()]

        p_q = doc.add_paragraph()
        p_q.paragraph_format.space_before = DocxPt(6)
        p_q.paragraph_format.space_after = DocxPt(4)
        add_run_tnr(p_q, f"Câu {i}. ", bold=True)
        if lines:
            add_run_tnr(p_q, lines[0])
            for extra_ln in lines[1:]:
                p_ex = doc.add_paragraph()
                p_ex.paragraph_format.space_after = DocxPt(3)
                p_ex.paragraph_format.left_indent = DocxCm(0.5)
                add_run_tnr(p_ex, extra_ln)

        if q.get("figure_bytes"):
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = DocxPt(2)
            p_img.paragraph_format.space_after = DocxPt(4)
            run_img = p_img.add_run()
            run_img.add_picture(io.BytesIO(q["figure_bytes"]), width=DocxInches(3.2))

        if q_type == "mcq":
            opts = [normalize_plain_text_and_math(o) for o in q.get("options", ["", "", "", ""])]
            tbl = doc.add_table(rows=2, cols=2)
            _set_table_no_borders(tbl)
            for idx in range(4):
                r_i, c_i = divmod(idx, 2)
                cell = tbl.cell(r_i, c_i)
                cp = cell.paragraphs[0]
                cp.paragraph_format.space_before = DocxPt(2)
                cp.paragraph_format.space_after = DocxPt(2)
                add_run_tnr(cp, f"{LETTERS[idx]}. ", bold=True)
                add_run_tnr(cp, opts[idx])

        elif q_type == "true_false":
            for idx, st_item in enumerate(q.get("statements") or []):
                p_st = doc.add_paragraph()
                p_st.paragraph_format.left_indent = DocxCm(0.6)
                p_st.paragraph_format.space_after = DocxPt(2)
                prefix = SUB_LETTERS[idx] if idx < len(SUB_LETTERS) else f"{idx+1})"
                add_run_tnr(p_st, f"{prefix} ", bold=True)
                add_run_tnr(p_st, f"{normalize_plain_text_and_math(st_item['text'])}   [ Đ / S ]")

        elif q_type == "fill_blank":
            p_fb = doc.add_paragraph()
            p_fb.paragraph_format.left_indent = DocxCm(0.6)
            p_fb.paragraph_format.space_after = DocxPt(4)
            add_run_tnr(p_fb, "Đáp án: ........................................................................", italic=True)

    if include_solutions:
        doc.add_page_break()
        p_sol_hdr = doc.add_paragraph()
        p_sol_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_sol_hdr.paragraph_format.space_after = DocxPt(10)
        add_run_tnr(p_sol_hdr, "ĐÁP ÁN & HƯỚNG DẪN GIẢI CHI TIẾT", bold=True, size=14)

        for i, q in enumerate(questions, start=1):
            q_type = q.get("type", "mcq")
            p_s = doc.add_paragraph()
            p_s.paragraph_format.space_before = DocxPt(6)
            p_s.paragraph_format.space_after = DocxPt(2)
            add_run_tnr(p_s, f"Câu {i}: ", bold=True)

            if q_type == "mcq":
                add_run_tnr(p_s, f"Chọn {LETTERS[q.get('correct_idx', 0)]}.", bold=True)
            elif q_type == "true_false":
                ans_str = "; ".join(
                    [f"{SUB_LETTERS[j]} {'Đúng' if s['is_true'] else 'Sai'}" for j, s in enumerate(q.get("statements") or [])]
                )
                add_run_tnr(p_s, ans_str, bold=True)
            elif q_type == "fill_blank":
                add_run_tnr(p_s, f"Đáp án: {normalize_plain_text_and_math(q.get('answer', ''))}", bold=True)
            else:
                add_run_tnr(p_s, "(Tự luận)", bold=True)

            sol_parts = q.get("sol_figures_by_part") or {}
            sol_text = normalize_plain_text_and_math(q.get("solution", ""))
            sol_lines = [ln.strip() for ln in sol_text.splitlines() if ln.strip()]

            if len(sol_parts) > 1 and sol_lines:
                for p_key, g_lines in split_solution_by_parts(sol_lines):
                    p_fig = sol_parts.get(p_key)
                    if p_fig:
                        p_simg = doc.add_paragraph()
                        p_simg.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        p_simg.paragraph_format.space_before = DocxPt(2)
                        p_simg.paragraph_format.space_after = DocxPt(4)
                        p_simg.add_run().add_picture(io.BytesIO(p_fig), width=DocxInches(2.8))
                    for ln in g_lines:
                        p_ln = doc.add_paragraph()
                        p_ln.paragraph_format.left_indent = DocxCm(0.5)
                        p_ln.paragraph_format.space_after = DocxPt(2)
                        add_run_tnr(p_ln, ln)
            else:
                if q.get("sol_figure_bytes"):
                    p_simg = doc.add_paragraph()
                    p_simg.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_simg.paragraph_format.space_before = DocxPt(2)
                    p_simg.paragraph_format.space_after = DocxPt(4)
                    p_simg.add_run().add_picture(io.BytesIO(q["sol_figure_bytes"]), width=DocxInches(3.0))
                for ln in sol_lines:
                    p_ln = doc.add_paragraph()
                    p_ln.paragraph_format.left_indent = DocxCm(0.5)
                    p_ln.paragraph_format.space_after = DocxPt(2)
                    add_run_tnr(p_ln, ln)

    out = io.BytesIO()
    doc.save(out)
    out.seek(0)
    return out.getvalue()


# --- KHỞI TẠO DỮ LIỆU MẶC ĐỊNH ---
if "questions" not in st.session_state:
    st.session_state.questions = [
        {
            "type": "mcq",
            "question": "Phân tích đa thức $4x^2 - 1$ thành nhân tử ta được kết quả là:",
            "options": ["$(2x - 1)(2x + 1)$", "$(4x - 1)^2$", "$(2x - 1)^2$", "$(4x - 1)(4x + 1)$"],
            "correct_idx": 0,
            "statements": [],
            "answer": "",
            "solution": "Áp dụng hằng đẳng thức $A^2 - B^2 = (A - B)(A + B)$:\n$4x^2 - 1 = (2x)^2 - 1^2 = (2x - 1)(2x + 1)$.\nVậy đáp án đúng là A.",
            "figure_bytes": None,
            "sol_figure_bytes": None,
            "sol_figures_by_part": {},
        }
    ]

# --- THANH BÊN (SIDEBAR): NHẬP / XUẤT BỘ ĐỀ JSON ---
with st.sidebar:
    st.header("Lưu & Tái sử dụng Bộ đề (JSON)")
    st.caption("Lưu trọn vẹn cả 4 dạng bài, công thức, ảnh cắt gốc và bộ hình vẽ lũy tiến.")

    json_str = export_questions_json(st.session_state.questions)
    st.download_button(
        label="Tải về bộ đề (.json)",
        data=json_str.encode("utf-8"),
        file_name="bo_de_toan_da_dang.json",
        mime="application/json",
        use_container_width=True,
    )

    st.divider()
    json_file = st.file_uploader("Nạp bộ đề từ file .json", type=["json"])
    import_mode = st.radio("Chế độ nạp:", ["Thay thế danh sách hiện tại", "Nối thêm vào cuối"], horizontal=True)
    if json_file is not None and st.button("Áp dụng file JSON", use_container_width=True):
        try:
            imported = import_questions_json(json_file.getvalue().decode("utf-8"))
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
st.title("Trình tạo Slide (.pptx) & Đề Word (.docx) Bài Tập Toán")
st.caption("Hỗ trợ: Trắc nghiệm • Đúng/Sai • Điền vào chỗ trống (...) • Tự luận | Vẽ hình lũy tiến theo từng ý a, b, c")

tab_ai, tab_manual, tab_crop = st.tabs([
    "1. Đọc đề từ Ảnh / PDF (Gemini AI)",
    "2. Nhập thủ công (4 dạng bài)",
    "3. Tinh chỉnh hình cắt gốc",
])

with tab_ai:
    ai_file = st.file_uploader(
        "Tải lên ảnh đề thi (.png, .jpg) hoặc file đề PDF (.pdf)",
        type=["png", "jpg", "jpeg", "pdf"],
        key="ai_ocr_uploader",
    )

    paste_result = paste_image_button(
        label="📋 Hoặc bấm vào đây để dán ảnh từ Clipboard (Ctrl + V)",
        background_color="#1E3A8A",
        hover_background_color="#1D4ED8",
        text_color="#FFFFFF",
        key="paste_ai_img",
    )

    img_bytes_to_process = None
    mime_to_process = None

    if ai_file is not None:
        img_bytes_to_process = ai_file.getvalue()
        mime_to_process = ai_file.type
    elif paste_result is not None and paste_result.image_data is not None:
        buf = io.BytesIO()
        paste_result.image_data.save(buf, format="PNG")
        img_bytes_to_process = buf.getvalue()
        mime_to_process = "image/png"
        st.image(paste_result.image_data, caption="Ảnh vừa dán từ Clipboard", width=380)

    col_m1, col_m2 = st.columns([2, 2])
    with col_m1:
        model_choice = st.selectbox("Mô hình Gemini:", ["gemini-3.8-flash", "gemini-2.5-flash", "gemini-3.5-flash-lite"])
    with col_m2:
        ocr_mode = st.radio("Khi bóc tách xong:", ["Thay thế danh sách hiện tại", "Nối thêm vào cuối"], horizontal=True)

    if img_bytes_to_process is not None and st.button("Bóc tách toàn bộ bài tập & hình vẽ bằng AI", type="primary"):
        with st.spinner("Đang nhận diện dạng bài, chuyển công thức LaTeX, vẽ hình lũy tiến theo từng ý và giải chi tiết..."):
            try:
                extracted = extract_quiz_with_gemini(img_bytes_to_process, mime_to_process, model_name=model_choice)
                if ocr_mode == "Thay thế danh sách hiện tại":
                    st.session_state.questions = extracted
                else:
                    st.session_state.questions.extend(extracted)
                st.success(f"Đã bóc tách thành công {len(extracted)} bài tập!")
                st.rerun()
            except Exception as exc:
                st.error(f"Lỗi khi gọi Gemini API: {exc}")

with tab_manual:
    q_type_choice = st.selectbox(
        "Chọn dạng bài tập:",
        options=list(TYPE_LABELS.keys()),
        format_func=lambda k: TYPE_LABELS[k],
    )
    q_txt = st.text_area("Nội dung đề bài (dùng $...$ cho công thức, dùng ... nếu là điền khuyết)", height=90)

    oa = ob = oc = od = ""
    ans_idx = 0
    tf_stmts = []
    fill_ans = ""

    if q_type_choice == "mcq":
        c1, c2 = st.columns(2)
        with c1:
            oa = st.text_input("Đáp án A")
            oc = st.text_input("Đáp án C")
        with c2:
            ob = st.text_input("Đáp án B")
            od = st.text_input("Đáp án D")
        ans_letter = st.selectbox("Đáp án đúng", LETTERS)
        ans_idx = LETTERS.index(ans_letter)
    elif q_type_choice == "true_false":
        num_st = st.number_input("Số mệnh đề (a, b, c, d):", min_value=1, max_value=6, value=4, step=1)
        for s_i in range(int(num_st)):
            cs1, cs2 = st.columns([4, 1])
            st_text = cs1.text_input(f"Mệnh đề {SUB_LETTERS[s_i]}", key=f"tf_txt_{s_i}")
            st_val = cs2.selectbox("Kết quả", ["Đúng", "Sai"], key=f"tf_val_{s_i}")
            if st_text.strip():
                tf_stmts.append({"text": st_text.strip(), "is_true": st_val == "Đúng"})
    elif q_type_choice == "fill_blank":
        fill_ans = st.text_input("Đáp án cần điền vào chỗ trống (dùng $...$ nếu có công thức)")

    sol = st.text_area("Lời giải chi tiết (mỗi bước một dòng, dùng $...$ cho công thức)", height=110)

    if st.button("Thêm bài tập này", type="primary") and q_txt.strip():
        st.session_state.questions.append({
            "type": q_type_choice,
            "question": q_txt.strip(),
            "options": [oa, ob, oc, od],
            "correct_idx": ans_idx,
            "statements": tf_stmts,
            "answer": fill_ans.strip(),
            "solution": sol.strip(),
            "figure_bytes": None,
            "sol_figure_bytes": None,
            "sol_figures_by_part": {},
        })
        st.rerun()

with tab_crop:
    if not st.session_state.questions:
        st.info("Danh sách đang trống. Hãy bóc tách hoặc thêm bài tập trước.")
    else:
        target_idx = st.selectbox(
            "Chọn bài tập cần gắn hoặc cắt lại hình gốc:",
            options=list(range(len(st.session_state.questions))),
            format_func=lambda idx: f"Câu {idx + 1} [{TYPE_LABELS.get(st.session_state.questions[idx].get('type', 'mcq'))}]: {st.session_state.questions[idx]['question'][:70]}...",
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
                if st.button("Gắn hình này vào bài đã chọn", type="primary"):
                    st.session_state.questions[target_idx]["figure_bytes"] = cropped_bytes
                    st.success(f"Đã gắn hình vào Câu {target_idx + 1}!")
                    st.rerun()

st.divider()
st.subheader(f"Danh sách bài tập ({len(st.session_state.questions)} câu — tối thiểu {len(st.session_state.questions) * 2} slide)")
st.caption("Bấm vào từng câu hỏi bên dưới để sửa nhanh đề bài, đáp án, lời giải, vẽ lại hình lũy tiến hoặc dùng nút ⬆️ / ⬇️ để đổi thứ tự.")

for idx_q, item in enumerate(st.session_state.questions):
    q_t = item.get("type", "mcq")
    sol_parts_map = item.get("sol_figures_by_part") or {}
    badge_fig = ""
    if item.get("figure_bytes"):
        badge_fig += " • 🖼 Có hình đề"
    if len(sol_parts_map) > 1:
        badge_fig += f" • 📐 {len(sol_parts_map)} hình theo ý"
    elif item.get("sol_figure_bytes"):
        badge_fig += " • 📐 Có hình giải"

    if q_t == "mcq":
        summary = f"Đáp án: {LETTERS[item.get('correct_idx', 0)]}"
    elif q_t == "true_false":
        summary = "Đ/S: " + ", ".join(
            [f"{SUB_LETTERS[j]}{'Đ' if s['is_true'] else 'S'}" for j, s in enumerate(item.get("statements", []))]
        )
    elif q_t == "fill_blank":
        summary = f"Điền: {item.get('answer', '')}"
    else:
        summary = "Tự luận"

    short_q = item["question"].replace("\n", " ")[:70]
    header_label = f"Câu {idx_q + 1} [{TYPE_LABELS.get(q_t)}] — {short_q}... ({summary}{badge_fig})"

    col_exp, col_up, col_dn = st.columns([12, 0.8, 0.8])

    with col_up:
        if st.button("⬆️", key=f"up_{idx_q}", disabled=(idx_q == 0), help="Di chuyển câu này lên trên"):
            qs = st.session_state.questions
            qs[idx_q - 1], qs[idx_q] = qs[idx_q], qs[idx_q - 1]
            st.rerun()

    with col_dn:
        if st.button(
            "⬇️",
            key=f"dn_{idx_q}",
            disabled=(idx_q == len(st.session_state.questions) - 1),
            help="Di chuyển câu này xuống dưới",
        ):
            qs = st.session_state.questions
            qs[idx_q + 1], qs[idx_q] = qs[idx_q], qs[idx_q + 1]
            st.rerun()

    with col_exp:
        with st.expander(header_label, expanded=False):
            with st.form(key=f"edit_form_{idx_q}"):
                new_type = st.selectbox(
                    "Dạng bài:",
                    options=list(TYPE_LABELS.keys()),
                    index=list(TYPE_LABELS.keys()).index(q_t),
                    format_func=lambda k: TYPE_LABELS[k],
                    key=f"ed_type_{idx_q}",
                )
                new_q = st.text_area(
                    "Nội dung đề bài (dùng $...$ cho công thức):",
                    value=item.get("question", ""),
                    height=90,
                    key=f"ed_q_{idx_q}",
                )

                new_opts = list(item.get("options", ["", "", "", ""]))
                if len(new_opts) < 4:
                    new_opts += [""] * (4 - len(new_opts))
                new_correct = item.get("correct_idx", 0)
                new_stmts = list(item.get("statements", []))
                new_answer = item.get("answer", "")

                if new_type == "mcq":
                    c1, c2 = st.columns(2)
                    with c1:
                        new_opts[0] = st.text_input("Đáp án A", value=new_opts[0], key=f"ed_a_{idx_q}")
                        new_opts[2] = st.text_input("Đáp án C", value=new_opts[2], key=f"ed_c_{idx_q}")
                    with c2:
                        new_opts[1] = st.text_input("Đáp án B", value=new_opts[1], key=f"ed_b_{idx_q}")
                        new_opts[3] = st.text_input("Đáp án D", value=new_opts[3], key=f"ed_d_{idx_q}")
                    ans_l = st.selectbox(
                        "Đáp án đúng:",
                        LETTERS,
                        index=max(0, min(3, new_correct)),
                        key=f"ed_ans_{idx_q}",
                    )
                    new_correct = LETTERS.index(ans_l)

                elif new_type == "true_false":
                    st.markdown("**Các mệnh đề Đúng / Sai:**")
                    edited_stmts = []
                    n_rows = max(len(new_stmts), 4)
                    for s_i in range(n_rows):
                        cur_s = new_stmts[s_i] if s_i < len(new_stmts) else {"text": "", "is_true": True}
                        cs1, cs2 = st.columns([4, 1])
                        s_txt = cs1.text_input(
                            f"Mệnh đề {SUB_LETTERS[s_i] if s_i < len(SUB_LETTERS) else f'{s_i+1})'}",
                            value=cur_s.get("text", ""),
                            key=f"ed_tf_t_{idx_q}_{s_i}",
                        )
                        s_val = cs2.selectbox(
                            "Kết quả",
                            ["Đúng", "Sai"],
                            index=0 if cur_s.get("is_true", True) else 1,
                            key=f"ed_tf_v_{idx_q}_{s_i}",
                        )
                        if s_txt.strip():
                            edited_stmts.append({"text": s_txt.strip(), "is_true": s_val == "Đúng"})
                    new_stmts = edited_stmts

                elif new_type == "fill_blank":
                    new_answer = st.text_input(
                        "Đáp án cần điền:",
                        value=new_answer,
                        key=f"ed_fill_{idx_q}",
                    )

                new_sol = st.text_area(
                    "Lời giải chi tiết (mỗi bước một dòng, tách ý bằng a), b), c)...):",
                    value=item.get("solution", ""),
                    height=110,
                    key=f"ed_sol_{idx_q}",
                )

                save_btn = st.form_submit_button("Lưu thay đổi", type="primary")
                if save_btn:
                    st.session_state.questions[idx_q].update({
                        "type": new_type,
                        "question": new_q.strip(),
                        "options": new_opts[:4],
                        "correct_idx": new_correct,
                        "statements": new_stmts,
                        "answer": new_answer.strip(),
                        "solution": new_sol.strip(),
                    })
                    st.success(f"Đã cập nhật Câu {idx_q + 1}!")
                    st.rerun()

            if item.get("figure_bytes"):
                st.image(item["figure_bytes"], caption="Hình gốc của đề bài", width=300)
                st.download_button(
                    label=f"⬇️ Tải ảnh đề Câu {idx_q + 1} (.png)",
                    data=item["figure_bytes"],
                    file_name=f"hinh_de_cau_{idx_q + 1}.png",
                    mime="image/png",
                    key=f"dl_fig_{idx_q}",
                )

            if len(sol_parts_map) > 1:
                st.markdown("**Bộ hình học vẽ lũy tiến theo từng ý:**")
                cols_p = st.columns(len(sol_parts_map))
                for c_idx, (p_k, p_bytes) in enumerate(sol_parts_map.items()):
                    with cols_p[c_idx]:
                        st.image(p_bytes, caption=f"Hình đến ý {p_k.upper()}", use_container_width=True)
                        st.download_button(
                            label=f"⬇️ Tải hình ý {p_k.upper()} (.png)",
                            data=p_bytes,
                            file_name=f"hinh_giai_cau_{idx_q + 1}_y_{p_k}.png",
                            mime="image/png",
                            key=f"dl_sfig_{idx_q}_{p_k}",
                            use_container_width=True,
                        )
            elif item.get("sol_figure_bytes"):
                st.image(item["sol_figure_bytes"], caption="Hình học tự vẽ cho phần Hướng dẫn giải", width=300)
                st.download_button(
                    label=f"⬇️ Tải ảnh hình học Câu {idx_q + 1} (.png)",
                    data=item["sol_figure_bytes"],
                    file_name=f"hinh_giai_cau_{idx_q + 1}.png",
                    mime="image/png",
                    key=f"dl_sfig_{idx_q}",
                )

            st.markdown("---")
            col_g1, col_g2 = st.columns([4, 2])
            with col_g1:
                geo_note = st.text_input(
                    "Ghi chú chỉnh sửa hình học (tùy chọn):",
                    placeholder="VD: Đẩy tên điểm A lên trên, vẽ thêm tiếp tuyến MB ở ý b...",
                    key=f"geo_note_{idx_q}",
                )
            with col_g2:
                st.write("")
                st.write("")
                if st.button("📐 Vẽ / Vẽ lại hình giải theo từng ý", key=f"regen_geo_{idx_q}", use_container_width=True):
                    with st.spinner("Đang yêu cầu AI vẽ lại hình học lũy tiến theo từng ý..."):
                        try:
                            new_figs_map = regenerate_geometry_with_gemini(
                                item.get("question", ""),
                                item.get("solution", ""),
                                user_note=geo_note,
                                model_name=model_choice,
                            )
                            if new_figs_map:
                                st.session_state.questions[idx_q]["sol_figures_by_part"] = new_figs_map
                                st.session_state.questions[idx_q]["sol_figure_bytes"] = list(new_figs_map.values())[-1]
                                st.success(f"Đã cập nhật {len(new_figs_map)} hình vẽ theo từng ý!")
                                st.rerun()
                            else:
                                st.warning("AI sinh mã vẽ hình bị lỗi cú pháp, hãy bấm thử lại hoặc ghi chú rõ hơn.")
                        except Exception as exc:
                            st.error(f"Lỗi khi vẽ hình: {exc}")

            col_act1, col_act2, col_act3 = st.columns([2, 2, 2])
            with col_act1:
                if item.get("figure_bytes") and st.button("Gỡ hình đề", key=f"rm_fig_{idx_q}"):
                    st.session_state.questions[idx_q]["figure_bytes"] = None
                    st.rerun()
            with col_act2:
                if (item.get("sol_figure_bytes") or sol_parts_map) and st.button("Gỡ hình giải", key=f"rm_sfig_{idx_q}"):
                    st.session_state.questions[idx_q]["sol_figure_bytes"] = None
                    st.session_state.questions[idx_q]["sol_figures_by_part"] = {}
                    st.rerun()
            with col_act3:
                if st.button("Xóa câu hỏi này", key=f"del_{idx_q}"):
                    st.session_state.questions.pop(idx_q)
                    st.rerun()

# --- KHU VỰC XUẤT FILE (.PPTX VÀ .DOCX) ---
if st.session_state.questions:
    st.divider()
    st.subheader("Xuất tài liệu")
    col_opt1, col_opt2 = st.columns([3, 2])
    with col_opt1:
        docx_title = st.text_input("Tiêu đề đề Word (.docx):", value="ĐỀ BÀI TẬP TOÁN")
    with col_opt2:
        st.write("")
        st.write("")
        inc_sol = st.checkbox("Kèm trang Đáp án & Hướng dẫn giải trong Word", value=True)

    col_btn1, col_btn2 = st.columns(2)
    with col_btn1:
        if st.button("Xuất file PowerPoint (.pptx)", type="primary", use_container_width=True):
            pptx_bytes = build_pptx(st.session_state.questions)
            st.download_button(
                label="Tải xuống Bai_Tap_Toan_16_9.pptx",
                data=pptx_bytes,
                file_name="Bai_Tap_Toan_16_9.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                use_container_width=True,
            )

    with col_btn2:
        if st.button("Xuất file Word (.docx)", type="primary", use_container_width=True):
            docx_bytes = build_docx(
                st.session_state.questions,
                include_solutions=inc_sol,
                exam_title=docx_title.strip() or "ĐỀ BÀI TẬP TOÁN",
            )
            st.download_button(
                label="Tải xuống De_Bai_Tap_Toan.docx",
                data=docx_bytes,
                file_name="De_Bai_Tap_Toan.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )
