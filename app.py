st.divider()
st.subheader(f"Danh sách bài tập ({len(st.session_state.questions)} câu — {len(st.session_state.questions) * 2} slide)")
st.caption("Bấm vào từng câu hỏi bên dưới để sửa nhanh đề bài, đáp án, lời giải hoặc xóa hình.")

for idx_q, item in enumerate(st.session_state.questions):
    q_t = item.get("type", "mcq")
    badge_fig = " • 🖼 Có hình" if item.get("figure_bytes") else ""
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

    short_q = item["question"].replace("\n", " ")[:75]
    header_label = f"Câu {idx_q + 1} [{TYPE_LABELS.get(q_t)}] — {short_q}... ({summary}{badge_fig})"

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
                "Lời giải chi tiết (mỗi bước một dòng):",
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
            st.image(item["figure_bytes"], caption="Hình minh họa đang gắn", width=300)

        col_act1, col_act2, _ = st.columns([2, 2, 6])
        with col_act1:
            if item.get("figure_bytes") and st.button("Gỡ hình ảnh", key=f"rm_fig_{idx_q}"):
                st.session_state.questions[idx_q]["figure_bytes"] = None
                st.rerun()
        with col_act2:
            if st.button("Xóa câu hỏi này", key=f"del_{idx_q}"):
                st.session_state.questions.pop(idx_q)
                st.rerun()

if st.session_state.questions:
    if st.button("Xuất file PowerPoint (.pptx)", type="primary"):
        pptx_bytes = build_pptx(st.session_state.questions)
        st.download_button(
            label="Tải xuống file Bai_Tap_Toan_16_9.pptx",
            data=pptx_bytes,
            file_name="Bai_Tap_Toan_16_9.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        )