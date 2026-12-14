import glob
import os
from pathlib import Path
from pptx_core import import_questions_json, build_pptx


def main():
    input_dir = Path("de_mau")
    output_dir = Path("output_pptx")
    output_dir.mkdir(parents=True, exist_ok=True)

    json_files = sorted(glob.glob(str(input_dir / "*.json")))
    if not json_files:
        print("Không tìm thấy file .json nào trong thư mục de_mau/.")
        return

    for jf in json_files:
        p = Path(jf)
        raw_text = p.read_text(encoding="utf-8")
        questions = import_questions_json(raw_text)
        pptx_bytes = build_pptx(questions)
        out_path = output_dir / f"{p.stem}.pptx"
        out_path.write_bytes(pptx_bytes)
        print(f"Đã xuất: {out_path} ({len(questions)} câu — {len(questions) * 2} slide)")


if __name__ == "__main__":
    main()