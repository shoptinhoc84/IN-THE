def build_cards_docx(cards_data: list, course_override: str = "") -> io.BytesIO:
    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(0.55)
    sec.bottom_margin = Cm(0.55)
    sec.left_margin = Cm(0.30)
    sec.right_margin = Cm(0.30)

    img_cell_w = 3.20
    txt_cell_w = 6.80
    card_w = img_cell_w + txt_cell_w  # 10.0 cm = 100 mm
    gap_w = 0.40
    head_h = 1.05
    body_h = 4.65  # +2mm (+0.2cm) so với 4.45

    pic_w = 3.06
    pic_h = 4.52  # +2mm (+0.2cm) so với 4.32

    b_solid = {"sz": 8, "val": "single", "color": "000000", "space": 0}
    b_none = {"sz": 0, "val": "none", "color": "auto", "space": 0}

    normal_style = doc.styles["Normal"]
    normal_style.paragraph_format.space_before = Pt(0)
    normal_style.paragraph_format.space_after = Pt(0)

    for i in range(0, len(cards_data), 2):
        table = doc.add_table(rows=2, cols=5)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        set_fixed_table_layout(table, [img_cell_w, txt_cell_w, gap_w, img_cell_w, txt_cell_w])

        r_head = table.rows[0]
        r_body = table.rows[1]
        prevent_row_split(r_head)
        prevent_row_split(r_body)
        set_exact_row_height(r_head, head_h)
        set_exact_row_height(r_body, body_h)

        for cell_mid in (r_head.cells[2], r_body.cells[2]):
            set_cell_width_dxa(cell_mid, gap_w)
            set_cell_border(cell_mid, top=b_none, bottom=b_none, left=b_none, right=b_none)

        for pair_idx, start_col in enumerate([0, 3]):
            item_idx = i + pair_idx
            c_h_left = r_head.cells[start_col]
            c_h_right = r_head.cells[start_col + 1]
            c_img = r_body.cells[start_col]
            c_txt = r_body.cells[start_col + 1]

            if item_idx >= len(cards_data):
                set_cell_width_dxa(c_h_left, img_cell_w)
                set_cell_width_dxa(c_h_right, txt_cell_w)
                set_cell_width_dxa(c_img, img_cell_w)
                set_cell_width_dxa(c_txt, txt_cell_w)
                for c_empty in (c_h_left, c_h_right, c_img, c_txt):
                    set_cell_border(c_empty, top=b_none, bottom=b_none, left=b_none, right=b_none)
                continue

            c_head = c_h_left.merge(c_h_right)
            set_cell_width_dxa(c_head, card_w)
            set_cell_width_dxa(c_img, img_cell_w)
            set_cell_width_dxa(c_txt, txt_cell_w)

            student = cards_data[item_idx]
            full_name = student["name"]
            hang_text = (
                clean_course_label(course_override)
                if course_override.strip()
                else clean_course_label(student["course"])
            )

            set_cell_border(c_head, top=b_solid, left=b_solid, right=b_solid, bottom=b_solid)
            set_cell_margins(c_head, top=15, bottom=15, left=35, right=35)
            c_head.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            p1 = c_head.paragraphs[0]
            p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p1.paragraph_format.space_before = Pt(0)
            p1.paragraph_format.space_after = Pt(0)
            p1.paragraph_format.line_spacing = 1.0
            set_paragraph_keep_with_next(p1, keep_next=True, keep_together=True)
            r1 = p1.add_run("TRUNG TÂM GDNN VÀ SHLX")
            r1.font.name = "Times New Roman"
            r1.font.size = Pt(10)
            r1.bold = False

            p2 = c_head.add_paragraph()
            p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p2.paragraph_format.space_before = Pt(0)
            p2.paragraph_format.space_after = Pt(0)
            p2.paragraph_format.line_spacing = 1.0
            set_paragraph_keep_with_next(p2, keep_next=True, keep_together=True)
            r2 = p2.add_run("NGUYỄN TRÌNH")
            r2.font.name = "Times New Roman"
            r2.font.size = Pt(10)
            r2.bold = False

            set_cell_border(c_img, top=b_solid, left=b_solid, bottom=b_solid, right=b_solid)
            set_cell_margins(c_img, top=20, bottom=20, left=20, right=20)
            c_img.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            p_img = c_img.paragraphs[0]
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(0)
            p_img.paragraph_format.space_after = Pt(0)
            p_img.paragraph_format.line_spacing = 1.0
            set_paragraph_keep_with_next(p_img, keep_next=False, keep_together=True)
            if student["image"] is not None:
                img_buf = io.BytesIO()
                student["image"].save(img_buf, format="PNG")
                img_buf.seek(0)
                p_img.add_run().add_picture(img_buf, width=Cm(pic_w), height=Cm(pic_h))
            else:
                r_noimg = p_img.add_run("(Chưa có ảnh)")
                r_noimg.font.size = Pt(9)
                r_noimg.italic = True

            set_cell_border(c_txt, top=b_solid, left=b_solid, bottom=b_solid, right=b_solid)
            set_cell_margins(c_txt, top=30, bottom=30, left=45, right=45)
            c_txt.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            p_t1 = c_txt.paragraphs[0]
            p_t1.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_t1.paragraph_format.space_before = Pt(0)
            p_t1.paragraph_format.space_after = Pt(6)
            set_paragraph_keep_with_next(p_t1, keep_next=True, keep_together=True)
            rt1 = p_t1.add_run("HỌC VIÊN TẬP LÁI XE")
            rt1.font.name = "Times New Roman"
            rt1.font.size = Pt(13)
            rt1.bold = True

            name_font_pt = 15.0 if len(full_name) <= 17 else (13.0 if len(full_name) <= 22 else 11.5)
            p_t2 = c_txt.add_paragraph()
            p_t2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_t2.paragraph_format.space_before = Pt(0)
            p_t2.paragraph_format.space_after = Pt(6)
            set_paragraph_keep_with_next(p_t2, keep_next=True, keep_together=True)
            rt2 = p_t2.add_run(full_name)
            rt2.font.name = "Times New Roman"
            rt2.font.size = Pt(name_font_pt)
            rt2.bold = True
            rt2.font.color.rgb = RGBColor(0, 0, 0)

            hang_full = f"TẬP LÁI XE HẠNG: {hang_text}"
            hang_font_pt = 12.5 if len(hang_full) <= 23 else 11.0
            p_t3 = c_txt.add_paragraph()
            p_t3.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_t3.paragraph_format.space_before = Pt(0)
            p_t3.paragraph_format.space_after = Pt(0)
            set_paragraph_keep_with_next(p_t3, keep_next=False, keep_together=True)
            rt3 = p_t3.add_run(hang_full)
            rt3.font.name = "Times New Roman"
            rt3.font.size = Pt(hang_font_pt)
            rt3.bold = True

        p_spacer = doc.add_paragraph()
        p_spacer.paragraph_format.space_before = Pt(0)
        p_spacer.paragraph_format.space_after = Pt(4)
        p_spacer.paragraph_format.line_spacing = 1.0
        r_sp = p_spacer.add_run()
        r_sp.font.size = Pt(2)

    out = io.BytesIO()
    doc.save(out)
    out.seek(0)
    return out
