# -*- coding: utf-8 -*-
"""
Script tạo tài liệu Word hoàn chỉnh và chuyên nghiệp: Nhóm_11.docx
Nội dung báo cáo chuyên đề Môn Trí tuệ Nhân tạo:
1. Khái niệm học máy, cho ví dụ, phân tích rõ các thành phần
2. Phân biệt học máy và lập trình thông thường
3. Phân loại các mô hình học máy cơ bản
4. Đánh giá một mô hình học máy
5. Quy trình phát triển một mô hình học máy
"""

import os
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

def set_cell_background(cell, color_hex):
    """Đặt màu nền cho ô trong bảng."""
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=100, bottom=100, left=140, right=140):
    """Đặt padding cho ô."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(f'<w:tcMar {nsdecls("w")}><w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/><w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tcMar>')
    tcPr.append(tcMar)

def set_table_borders(table, color_hex="cbd5e1", sz="4"):
    """Đặt viền thanh lịch cho bảng."""
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:insideV w:val="none"/>'
        f'<w:left w:val="none"/>'
        f'<w:right w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

def build_document():
    doc = docx.Document()

    # Thiết lập căn lề A4 chuẩn (1 inch = 2.54 cm)
    for s in doc.sections:
        s.top_margin = Inches(1.0)
        s.bottom_margin = Inches(1.0)
        s.left_margin = Inches(1.0)
        s.right_margin = Inches(1.0)

    # Đặt style Normal mặc định
    style_normal = doc.styles['Normal']
    style_normal.font.name = 'Times New Roman'
    style_normal.font.size = Pt(12)
    style_normal.font.color.rgb = RGBColor(30, 41, 59) # Slate 800

    # Header & Footer
    section = doc.sections[0]
    header = section.header
    p_hdr = header.paragraphs[0]
    p_hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_hdr = p_hdr.add_run("BÀI TẬP LỚN MÔN TRÍ TUỆ NHÂN TẠO - NHÓM 11")
    r_hdr.font.name = 'Times New Roman'
    r_hdr.font.size = Pt(9)
    r_hdr.font.color.rgb = RGBColor(148, 163, 184)

    footer = section.footer
    p_ftr = footer.paragraphs[0]
    p_ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_ftr = p_ftr.add_run("Báo cáo chuyên đề: Tổng quan Lý thuyết & Quy trình Học máy (Machine Learning)")
    r_ftr.font.name = 'Times New Roman'
    r_ftr.font.size = Pt(9)
    r_ftr.font.italic = True
    r_ftr.font.color.rgb = RGBColor(148, 163, 184)

    # --- Helper functions cho định dạng văn bản ---
    def add_title(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(text)
        run.bold = True
        run.font.size = Pt(17)
        run.font.color.rgb = RGBColor(15, 23, 42) # Slate 900
        return p

    def add_subtitle(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(14)
        run = p.add_run(text)
        run.bold = True
        run.font.size = Pt(13)
        run.font.color.rgb = RGBColor(37, 99, 235) # Blue 600
        return p

    def add_h1(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(16)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(text)
        run.bold = True
        run.font.size = Pt(14)
        run.font.color.rgb = RGBColor(30, 58, 138) # Deep Navy 900
        return p

    def add_h2(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(11)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(text)
        run.bold = True
        run.font.size = Pt(12.5)
        run.font.color.rgb = RGBColor(37, 99, 235) # Blue 600
        return p

    def add_h3(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(text)
        run.bold = True
        run.italic = True
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(51, 65, 85) # Slate 700
        return p

    def add_p(text, bold=False, italic=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
        p = doc.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.line_spacing = 1.2
        run = p.add_run(text)
        run.bold = bold
        run.italic = italic
        run.font.size = Pt(12)
        return p

    def add_bullet(text, bold_prefix=""):
        p = doc.add_paragraph(style='List Bullet')
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.15
        if bold_prefix:
            r1 = p.add_run(bold_prefix + " ")
            r1.bold = True
            r1.font.color.rgb = RGBColor(30, 41, 59)
        r2 = p.add_run(text)
        r2.font.size = Pt(12)
        return p

    def add_callout(title, lines, border_hex="2563eb", bg_hex="f0f7ff"):
        """Tạo khung nổi bật (Callout Box) với thanh viền trái màu sắc."""
        tbl = doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        cell = tbl.cell(0, 0)
        set_cell_background(cell, bg_hex)
        set_cell_margins(cell, top=120, bottom=120, left=160, right=160)

        tcPr = cell._tc.get_or_add_tcPr()
        borders = parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            f'<w:top w:val="none"/>'
            f'<w:left w:val="single" w:sz="36" w:space="0" w:color="{border_hex}"/>'
            f'<w:bottom w:val="none"/>'
            f'<w:right w:val="none"/>'
            f'</w:tcBorders>'
        )
        tcPr.append(borders)

        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.15
        r_title = p.add_run(f"📌 {title}\n")
        r_title.bold = True
        r_title.font.size = Pt(11.5)
        r_title.font.color.rgb = RGBColor(30, 58, 138)

        for i, line in enumerate(lines):
            r = p.add_run(line + ("\n" if i < len(lines) - 1 else ""))
            r.font.size = Pt(11)
            r.font.color.rgb = RGBColor(30, 41, 59)

        p_after = doc.add_paragraph()
        p_after.paragraph_format.space_before = Pt(0)
        p_after.paragraph_format.space_after = Pt(3)

    def add_math_box(formula_name, formula_text, explanation_lines):
        """Tạo hộp công thức toán học chuyên nghiệp."""
        tbl = doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        cell = tbl.cell(0, 0)
        set_cell_background(cell, "f8fafc") # Slate 50
        set_cell_margins(cell, top=110, bottom=110, left=160, right=160)

        tcPr = cell._tc.get_or_add_tcPr()
        borders = parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            f'<w:top w:val="single" w:sz="6" w:space="0" w:color="94a3b8"/>'
            f'<w:left w:val="single" w:sz="24" w:space="0" w:color="3b82f6"/>'
            f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="94a3b8"/>'
            f'<w:right w:val="single" w:sz="6" w:space="0" w:color="94a3b8"/>'
            f'</w:tcBorders>'
        )
        tcPr.append(borders)

        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3)
        r_fn = p.add_run(f"📐 {formula_name}:\n")
        r_fn.bold = True
        r_fn.font.size = Pt(11)
        r_fn.font.color.rgb = RGBColor(30, 58, 138)

        r_f = p.add_run(f"    {formula_text}\n")
        r_f.bold = True
        r_f.font.size = Pt(12)
        r_f.font.color.rgb = RGBColor(15, 23, 42)

        for i, exp in enumerate(explanation_lines):
            r_exp = p.add_run(f"    • {exp}" + ("\n" if i < len(explanation_lines) - 1 else ""))
            r_exp.font.size = Pt(10.5)
            r_exp.font.italic = True
            r_exp.font.color.rgb = RGBColor(71, 85, 105)

        p_after = doc.add_paragraph()
        p_after.paragraph_format.space_before = Pt(0)
        p_after.paragraph_format.space_after = Pt(3)

    # =========================================================================
    # PHẦN BÌA VÀ THÔNG TIN NHÓM
    # =========================================================================
    p_org = doc.add_paragraph()
    p_org.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_org.paragraph_format.space_before = Pt(0)
    p_org.paragraph_format.space_after = Pt(2)
    r_org = p_org.add_run("BÀI TẬP LỚN MÔN TRÍ TUỆ NHÂN TẠO (AI)")
    r_org.bold = True
    r_org.font.size = Pt(12)
    r_org.font.color.rgb = RGBColor(71, 85, 105)

    add_title("BÁO CÁO CHUYÊN ĐỀ LÝ THUYẾT & THỰC HÀNH")
    add_subtitle("TỔNG QUAN VỀ HỌC MÁY (MACHINE LEARNING):\nKHÁI NIỆM, PHÂN LOẠI, ĐÁNH GIÁ VÀ QUY TRÌNH PHÁT TRIỂN")

    # Bảng thông tin Nhóm 11
    tbl_group = doc.add_table(rows=4, cols=2)
    tbl_group.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl_group, color_hex="93c5fd", sz="6")

    group_data = [
        ("Nhóm thực hiện", "NHÓM 11"),
        ("Thành viên 1", "Nguyễn Mạnh Quyết  –  MSSV: 20231053"),
        ("Thành viên 2", "Hà Thái Bảo  –  MSSV: 20231045"),
        ("Đề tài liên hệ thực tế", "Hệ thống Phân loại Thư rác (Spam Filtering) bằng Multinomial Naïve Bayes")
    ]
    for row_idx, (k, v) in enumerate(group_data):
        c1 = tbl_group.cell(row_idx, 0)
        c2 = tbl_group.cell(row_idx, 1)
        c1.text = k
        c2.text = v
        set_cell_background(c1, "eff6ff" if row_idx % 2 == 0 else "f8fafc")
        set_cell_background(c2, "eff6ff" if row_idx % 2 == 0 else "f8fafc")
        set_cell_margins(c1, 70, 70, 110, 110)
        set_cell_margins(c2, 70, 70, 110, 110)
        p1 = c1.paragraphs[0]
        p2 = c2.paragraphs[0]
        p1.runs[0].font.bold = True
        p1.runs[0].font.size = Pt(11)
        p1.runs[0].font.color.rgb = RGBColor(30, 58, 138)
        p2.runs[0].font.size = Pt(11)
        if row_idx == 0:
            p2.runs[0].font.bold = True
            p2.runs[0].font.color.rgb = RGBColor(185, 28, 28)

    p_div = doc.add_paragraph()
    p_div.paragraph_format.space_before = Pt(10)
    p_div.paragraph_format.space_after = Pt(10)

    # Khung mục lục tóm tắt
    add_callout(
        "CẤU TRÚC NỘI DUNG BÁO CÁO",
        [
            "1. Khái niệm học máy, ví dụ trực quan và phân tích rõ các thành phần cốt lõi.",
            "2. Phân biệt học máy và lập trình thông thường (Bản chất, cơ chế, bảng so sánh đa chiều).",
            "3. Phân loại các mô hình học máy cơ bản (Supervised, Unsupervised, Semi-supervised, RL).",
            "4. Phương pháp đánh giá mô hình học máy (Confusion Matrix, Precision/Recall/F1, ROC-AUC, MAE/MSE/R2).",
            "5. Quy trình phát triển một mô hình học máy chuẩn công nghiệp (CRISP-DM & MLOps Pipeline 8 bước)."
        ],
        border_hex="3b82f6",
        bg_hex="f0f9ff"
    )

    # =========================================================================
    # PHẦN 1: KHÁI NIỆM HỌC MÁY, VÍ DỤ VÀ PHÂN TÍCH RÕ CÁC THÀNH PHẦN
    # =========================================================================
    add_h1("1. Khái niệm học máy, ví dụ và phân tích rõ các thành phần")

    add_h2("1.1. Khái niệm và Định nghĩa học máy (Machine Learning)")
    add_p(
        "Học máy (Machine Learning - ML) là một nhánh then chốt của Trí tuệ Nhân tạo (Artificial Intelligence - AI) "
        "và Khoa học Dữ liệu (Data Science), tập trung vào việc nghiên cứu, phát triển các thuật toán và mô hình thống kê "
        "cho phép hệ thống máy tính có khả năng tự động học hỏi, rút trích quy luật và cải thiện hiệu năng giải quyết "
        "vấn đề từ dữ liệu thực tế mà không cần phải được lập trình tường minh (explicitly programmed) từng câu lệnh quy tắc."
    )

    add_p("Trong lịch sử phát triển khoa học máy tính, có hai định nghĩa kinh điển được thừa nhận rộng rãi nhất:")

    add_bullet(
        "Theo Arthur Samuel (1959 - người tiên phong đặt nền móng cho học máy với chương trình cờ đam tự học): "
        "\"Học máy là một lĩnh vực nghiên cứu cung cấp cho máy tính khả năng tự học tập mà không cần phải được lập trình một cách tường minh.\"",
        "Định nghĩa trực quan (Arthur Samuel):"
    )

    add_bullet(
        "Theo Giáo sư Tom Mitchell (1997 - tác giả cuốn sách giáo trình Machine Learning chuẩn mực tại Đại học Carnegie Mellon): "
        "\"Một chương trình máy tính được xem là học từ kinh nghiệm E đối với một lớp tác vụ T và thước đo hiệu năng P, "
        "nếu hiệu năng của nó khi thực hiện các tác vụ trong T, được đo lường bằng P, tự động cải thiện nhờ kinh nghiệm E.\"",
        "Định nghĩa hình thức toán học (Tom Mitchell):"
    )

    add_p(
        "Bản chất của học máy là chuyển dịch từ phương pháp lập trình định hướng theo quy tắc (Rule-based) "
        "sang phương pháp định hướng theo dữ liệu (Data-driven). Thay vì con người phải ngồi phân tích và viết mã "
        "hàng triệu trường hợp ngoại lệ, mô hình học máy tự động đóng vai trò như một cỗ máy suy diễn quy nạp "
        "(Inductive Inference Engine), tìm kiếm ánh xạ toán học tối ưu y ≈ f(x) từ không gian đầu vào đến không gian đầu ra."
    )

    add_h2("1.2. Ví dụ thực tế minh họa chi tiết")
    add_p(
        "Để làm rõ định nghĩa hình thức (E, T, P) của Tom Mitchell, chúng ta xem xét 3 ví dụ tiêu biểu trong thực tế:"
    )

    add_bullet(
        "Hệ thống tự động phát hiện và lọc thư rác (Spam Email Classifier) – đây cũng chính là đề tài nghiên cứu "
        "thực nghiệm trong Bài tập lớn của Nhóm 11:\n"
        "  • Tác vụ T (Task): Phân loại từng bức thư điện tử mới đến vào một trong hai nhóm: 'Ham' (Thư hợp lệ) hoặc 'Spam' (Thư rác/Lừa đảo).\n"
        "  • Kinh nghiệm E (Experience): Cơ sở dữ liệu gồm hàng chục nghìn email trong quá khứ đã được người dùng hoặc chuyên gia gắn nhãn thủ công (nhãn Ham/Spam) kèm nội dung văn bản.\n"
        "  • Thước đo hiệu năng P (Performance): Tỷ lệ phân loại chính xác tổng thể (Accuracy), điểm F1-Score, và đặc biệt là độ chuẩn xác (Precision) nhằm hạn chế tối đa việc phân loại nhầm thư công việc quan trọng thành thư rác.",
        "Ví dụ 1 (Bài toán phân loại văn bản nhị phân):"
    )

    add_bullet(
        "Hệ thống định giá bất động sản tự động (House Price Estimation):\n"
        "  • Tác vụ T: Dự đoán giá bán chính xác (đơn vị: tỷ VNĐ) của một ngôi nhà dựa trên các thuộc tính mô tả.\n"
        "  • Kinh nghiệm E: Tập dữ liệu lịch sử giao dịch mua bán nhà đất gồm các trường thông tin: diện tích, vị trí địa lý, số phòng ngủ, khoảng cách đến trường học/bệnh viện và giá bán thực tế.\n"
        "  • Thước đo hiệu năng P: Sai số phần trăm tuyệt đối trung bình (MAPE) hoặc Căn bậc hai sai số bình phương trung bình (RMSE) giữa giá dự đoán và giá thị trường thực tế.",
        "Ví dụ 2 (Bài toán hồi quy định lượng):"
    )

    add_bullet(
        "Hệ thống chẩn đoán bệnh lý viêm phổi qua ảnh chụp X-quang y tế:\n"
        "  • Tác vụ T: Nhận diện và khoanh vùng tổn thương dạng mờ trên ảnh X-quang lồng ngực để kết luận bệnh nhân có bị viêm phổi hay không.\n"
        "  • Kinh nghiệm E: Tập ảnh X-quang hàng nghìn bệnh nhân đã được hội đồng bác sĩ chuyên khoa chẩn đoán xác nhận.\n"
        "  • Thước đo hiệu năng P: Độ nhạy (Sensitivity/Recall) – bảo đảm tỷ lệ bỏ sót ca mắc bệnh là thấp nhất có thể.",
        "Ví dụ 3 (Bài toán thị giác máy tính trong y tế):"
    )

    add_h2("1.3. Phân tích chi tiết các thành phần cốt lõi của một hệ thống Học máy")
    add_p(
        "Một bài toán học máy hoàn chỉnh về mặt khoa học được tạo thành từ 6 thành phần cốt lõi gắn kết chặt chẽ với nhau:"
    )

    add_bullet(
        "Dữ liệu là nhiên liệu đầu vào sống còn của học máy. Dữ liệu thường được chia thành 3 tập độc lập: Tập huấn luyện (Training Set) "
        "dùng để học tham số; Tập kiểm định (Validation Set) dùng để tinh chỉnh siêu tham số và ngăn ngừa quá khớp; Tập kiểm tra (Test Set) "
        "dùng để đánh giá độc lập năng lực thực tế. Trong đó:\n"
        "  - Vector đặc trưng (Feature Vector) x ∈ X: Tập hợp các thuộc tính đại diện đo lường được của đối tượng (ví dụ: tần suất xuất hiện từ trong email, diện tích nhà, giá trị pixel ảnh).\n"
        "  - Nhãn mục tiêu (Target Label) y ∈ Y: Giá trị đầu ra mà mô hình cần học cách dự đoán (nhãn rời rạc trong phân loại hoặc giá trị liên tục trong hồi quy).",
        "1. Dữ liệu (Data - D):"
    )

    add_bullet(
        "Mục tiêu cụ thể mà thuật toán máy tính phải thực hiện. Tác vụ quyết định hình thái toán học của mô hình: Phân loại (Classification), "
        "Hồi quy (Regression), Gom cụm (Clustering), Giảm số chiều (Dimensionality Reduction), Phát hiện bất thường (Anomaly Detection) "
        "hoặc Sinh dữ liệu mới (Generative AI).",
        "2. Tác vụ (Task - T):"
    )

    add_bullet(
        "Tập hợp các tương tác hoặc chuỗi dữ liệu lịch sử mà thuật toán tích lũy được qua thời gian. Kinh nghiệm càng phong phú, "
        "chất lượng cao và có tính đại diện (representative) thì thuật toán học càng chính xác và ổn định.",
        "3. Kinh nghiệm (Experience - E):"
    )

    add_bullet(
        "Chỉ số định lượng mức độ thành công của mô hình đối với tác vụ T. Để tối ưu hóa trong quá trình huấn luyện, P được cụ thể hóa "
        "thành Hàm mất mát (Loss Function L(y, f(x))) hoặc Hàm mục tiêu (Objective Function). Ví dụ: Cross-Entropy Loss cho phân loại, "
        "Mean Squared Error (MSE) cho hồi quy. Mục tiêu của việc học là làm cực tiểu hóa tổng tổn thất trên toàn bộ tập dữ liệu.",
        "4. Thước đo hiệu năng (Performance - P) & Hàm mất mát (Loss Function):"
    )

    add_bullet(
        "Tập hợp tất cả các hàm số toán học giả thuyết f(x; θ) mà thuật toán có thể lựa chọn để mô hình hóa mối quan hệ giữa x và y. "
        "Không gian này bị giới hạn bởi cấu trúc mô hình (ví dụ: đường thẳng trong Linear Regression, cây phân cấp trong Decision Tree, "
        "hoặc mạng nơ-ron đa tầng sâu). Bộ tham số θ (trọng số weights, bias, xác suất tiên nghiệm/likelihood) là đối tượng cần được học.",
        "5. Không gian giả thuyết & Mô hình (Hypothesis Space H & Model):"
    )

    add_bullet(
        "Phương pháp toán học dẫn đường cho việc cập nhật và tìm kiếm bộ tham số tối ưu θ* sao cho hàm mất mát đạt cực tiểu toàn cục "
        "hoặc xấp xỉ tối ưu cục bộ. Các thuật toán tối ưu hóa tiêu biểu gồm: Gradient Descent, Adam, Backpropagation, Maximum Likelihood Estimation (MLE).",
        "6. Thuật toán tối ưu hóa / Thuật toán học (Optimization Algorithm):"
    )

    # Bảng tổng hợp các thành phần
    tbl_comp = doc.add_table(rows=7, cols=4)
    tbl_comp.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl_comp, color_hex="94a3b8", sz="4")

    headers_comp = ["Thành phần", "Ký hiệu toán", "Bản chất khoa học", "Ví dụ trong Hệ thống lọc Spam"]
    for j, h in enumerate(headers_comp):
        cell = tbl_comp.cell(0, j)
        cell.text = h
        set_cell_background(cell, "1e3a8a")
        set_cell_margins(cell, 110, 110, 130, 130)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.runs[0].font.bold = True
        p.runs[0].font.color.rgb = RGBColor(255, 255, 255)
        p.runs[0].font.size = Pt(10.5)

    rows_comp = [
        ["Dữ liệu (Data)", "D = {(x_i, y_i)}", "Quan sát đầu vào và nhãn", "5.572 email chứa từ vựng và nhãn {Ham, Spam}"],
        ["Tác vụ (Task)", "T: X -> Y", "Ánh xạ từ đặc trưng sang quyết định", "Phân loại nhị phân (Binary Text Classification)"],
        ["Kinh nghiệm (Exp)", "E", "Dữ liệu huấn luyện lịch sử", "Tập dữ liệu Train 80% (4.457 mẫu email)"],
        ["Hiệu năng (Perf)", "P & L(y, f(x))", "Hàm đo chất lượng & tổn thất", "F1-Score, Precision, Log-Loss"],
        ["Mô hình (Model)", "f(x; theta) in H", "Hàm toán học giả thuyết", "Multinomial Naïve Bayes: argmax P(C_k) * Pi P(w_i|C_k)"],
        ["Thuật toán học", "theta* = argmin L", "Cơ chế cập nhật tham số", "Tính tần suất đếm có làm mịn Laplace (alpha=1.0)"]
    ]
    for i, row in enumerate(rows_comp, start=1):
        for j, val in enumerate(row):
            cell = tbl_comp.cell(i, j)
            cell.text = val
            set_cell_margins(cell, 70, 70, 100, 100)
            if i % 2 == 0:
                set_cell_background(cell, "f8fafc")
            p = cell.paragraphs[0]
            p.runs[0].font.size = Pt(10)
            if j == 0:
                p.runs[0].font.bold = True
                p.runs[0].font.color.rgb = RGBColor(30, 58, 138)
            if j == 1:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    add_p("")

    # =========================================================================
    # PHẦN 2: PHÂN BIỆT HỌC MÁY VÀ LẬP TRÌNH THÔNG THƯỜNG
    # =========================================================================
    add_h1("2. Phân biệt học máy và lập trình thông thường")

    add_h2("2.1. Bản chất và Cơ chế vận hành")
    add_p(
        "Sự khác biệt căn bản nhất giữa Lập trình thông thường (Traditional / Rule-based Programming) "
        "và Học máy (Machine Learning) nằm ở quy trình sinh ra logic xử lý và hướng đi của dòng dữ liệu:"
    )

    add_bullet(
        "Cơ chế vận hành: [DỮ LIỆU ĐẦU VÀO] + [QUY TẮC DO CON NGƯỜI VIẾT]  ==>  [KẾT QUẢ ĐẦU RA]\n"
        "Ở phương thức này, kỹ sư phần mềm phải hiểu biết tường tận và hoàn hảo bản chất bài toán. "
        "Họ chủ động thiết kế tất cả các quy tắc nghiệp vụ, cấu trúc rẽ nhánh (if/else), thuật toán giải tích "
        "và vòng lặp bằng tay. Máy tính chỉ thuần túy đóng vai trò là cỗ máy thừa hành tính toán một cách thụ động. "
        "Nếu gặp một tình huống ngoại lệ chưa được lập trình viên dự liệu và viết mã, hệ thống sẽ xử lý sai hoặc sụp đổ.",
        "A. Lập trình thông thường (Rule-based):"
    )

    add_bullet(
        "Cơ chế vận hành: [DỮ LIỆU ĐẦU VÀO] + [KẾT QUẢ MONG MUỐN MẪU]  ==>  [QUY TẮC / MÔ HÌNH HỌC MÁY]\n"
        "Sau đó: [DỮ LIỆU MỚI] + [MÔ HÌNH ĐÃ HỌC]  ==>  [KẾT QUẢ DỰ ĐOÁN]\n"
        "Ở phương thức này, con người không cần trực tiếp viết ra từng quy tắc xử lý cụ thể. Thay vào đó, "
        "chúng ta cung cấp dữ liệu lớn gồm các mẫu đầu vào cùng kết quả tương ứng. Thuật toán học máy sẽ tự động "
        "khám phá, phân tích tương quan thống kê, phát hiện mẫu ẩn và suy diễn ra bộ quy tắc toán học (Mô hình). "
        "Khi môi trường thay đổi, chỉ cần nạp dữ liệu mới để tái huấn luyện mà không phải đập bỏ mã nguồn cũ.",
        "B. Học máy (Machine Learning):"
    )

    add_h2("2.2. Bảng so sánh đối chiếu toàn diện đa chiều")
    add_p("Dưới đây là bảng phân tích đối chiếu chuyên sâu theo 8 tiêu chí cốt lõi trong kỹ thuật phần mềm và AI:")

    tbl_diff = doc.add_table(rows=9, cols=3)
    tbl_diff.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl_diff, color_hex="94a3b8", sz="4")

    headers_diff = ["Tiêu chí so sánh", "Lập trình thông thường (Traditional)", "Học máy (Machine Learning)"]
    for j, h in enumerate(headers_diff):
        cell = tbl_diff.cell(0, j)
        cell.text = h
        set_cell_background(cell, "1e3a8a")
        set_cell_margins(cell, 110, 110, 130, 130)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.runs[0].font.bold = True
        p.runs[0].font.color.rgb = RGBColor(255, 255, 255)
        p.runs[0].font.size = Pt(10.5)

    diff_data = [
        ["1. Phương thức tư duy", "Suy luận diễn dịch (Deductive): Từ quy tắc tổng quát áp đặt vào dữ liệu cụ thể.", "Suy luận quy nạp (Inductive): Từ dữ liệu quan sát cụ thể suy ra quy luật tổng quát."],
        ["2. Sản phẩm tạo ra", "Phần mềm thực thi (Executable Program) chứa các hàm logic cố định.", "Mô hình toán học (Trained Model) chứa các trọng số (Weights/Biases) tối ưu."],
        ["3. Vai trò của kỹ sư", "Viết mã logic chi tiết, bắt mọi ngoại lệ, lập trình thuật toán giải tích.", "Thu thập, làm sạch dữ liệu, chọn kiến trúc mô hình, kỹ nghệ đặc trưng, đánh giá."],
        ["4. Dữ liệu phi cấu trúc (Ảnh, Tiếng nói, Văn bản)", "Vô cùng khó khăn, gần như bất khả thi khi phải viết luật mô tả chi tiết khuôn mặt hay giọng nói.", "Thế mạnh vượt trội; tự động trích xuất đặc trưng đa tầng và nhận diện mẫu phức tạp."],
        ["5. Khả năng thích ứng (Adaptability)", "Cứng nhắc, tĩnh; muốn cập nhật phải sửa đổi mã nguồn và triển khai lại từ đầu.", "Linh hoạt, động; có thể tự cập nhật và cải thiện khi được nạp thêm dữ liệu mới."],
        ["6. Tính tường minh & Giải thích (Interpretability)", "Rất cao (Hộp trắng - White Box); dễ dàng lần vết (debug) từng dòng code if-else.", "Từ trung bình đến thấp (Hộp đen - Black Box); cần kỹ thuật XAI (SHAP, LIME) để giải thích."],
        ["7. Nguồn lực yêu cầu", "Đòi hỏi nhiều thời gian tư duy của lập trình viên; tiêu tốn ít tài nguyên tính toán.", "Đòi hỏi lượng dữ liệu lớn và năng lực tính toán phần cứng mạnh mẽ (GPU, TPU, RAM lớn)."],
        ["8. Xử lý trường hợp biên (Edge Cases)", "Dễ bị bỏ sót nếu lập trình viên không lường trước hết các tình huống.", "Xử lý xác suất tốt nhờ khả năng nội suy và khái quát hóa trên không gian đặc trưng."]
    ]

    for i, row in enumerate(diff_data, start=1):
        for j, val in enumerate(row):
            cell = tbl_diff.cell(i, j)
            cell.text = val
            set_cell_margins(cell, 70, 70, 110, 110)
            if i % 2 == 0:
                set_cell_background(cell, "f8fafc")
            p = cell.paragraphs[0]
            p.runs[0].font.size = Pt(10)
            if j == 0:
                p.runs[0].font.bold = True
                p.runs[0].font.color.rgb = RGBColor(30, 58, 138)

    add_p("")

    add_h2("2.3. Phân tích trường hợp điển hình (Case Studies)")
    add_bullet(
        "Nếu dùng lập trình truyền thống: Kỹ sư phải viết hàng nghìn luật kiểm tra: 'Nếu chứa từ \"trúng thưởng\", "
        "\"chuyển tiền\", \"click vào đây\" thì coi là spam'. Tuy nhiên, kẻ phát tán thư rác sẽ nhanh chóng lách luật "
        "bằng cách viết chệch chính tả (\"tr.úng th.ưởng\", \"c-l-i-c-k\"). Bộ quy tắc phình to hàng trăm nghìn dòng, "
        "gây xung đột và tắc nghẽn hệ thống.\n"
        "Nếu dùng Học máy: Mô hình Naïve Bayes học phân phối xác suất P(Từ | Spam) và P(Từ | Ham) từ hàng chục nghìn email mẫu. "
        "Nó đánh giá bức thư dựa trên xác suất tích lũy của toàn bộ các từ. Khi kẻ lừa đảo thay đổi thủ đoạn, chỉ cần nạp dữ liệu "
        "mới và huấn luyện lại trong vài giây, hệ thống tự động thích ứng hoàn toàn.",
        "Trường hợp 1 (Bài toán Phân loại Thư rác Spam):"
    )

    add_bullet(
        "Một bài toán tính số thuế thu nhập theo biểu phí lũy tiến bậc thang của Bộ Tài chính: Bài toán này có quy tắc luật pháp "
        "hoàn toàn rõ ràng, xác định 100% bằng công thức toán học và không có tính ngẫu nhiên hay mẫu ẩn. "
        "Trong trường hợp này, áp dụng Lập trình thông thường là tối ưu nhất vì đảm bảo tính chính xác tuyệt đối 100%, "
        "tiết kiệm chi phí phần cứng và dễ dàng kiểm toán pháp lý. Việc dùng Học máy ở đây sẽ là sai lầm vì ML mang tính chất xấp xỉ xác suất.",
        "Trường hợp 2 (Bài toán Tính thuế Thu nhập Cá nhân):"
    )

    add_callout(
        "KHI NÀO NÊN DÙNG HỌC MÁY THAY VÌ LẬP TRÌNH THÔNG THƯỜNG?",
        [
            "1. Khi bài toán quá phức tạp, không thể định nghĩa bằng tập quy tắc thủ công (Ví dụ: Nhận diện giọng nói, xe tự lái, dịch máy).",
            "2. Khi quy tắc thay đổi liên tục theo thời gian (Ví dụ: Dự báo xu hướng chứng khoán, phát hiện giao dịch gian lận thẻ).",
            "3. Khi cần cá nhân hóa quy mô lớn cho hàng triệu người dùng (Ví dụ: Hệ thống gợi ý phim Netflix, gợi ý sản phẩm TikTok/Shopee).",
            "4. Khi đã có sẵn nguồn dữ liệu lịch sử phong phú nhưng thiếu chuyên gia con người để phân tích và viết quy tắc."
        ],
        border_hex="10b981",
        bg_hex="ecfdf5"
    )

    # =========================================================================
    # PHẦN 3: PHÂN LOẠI CÁC MÔ HÌNH HỌC MÁY CƠ BẢN
    # =========================================================================
    add_h1("3. Phân loại các mô hình học máy cơ bản")
    add_p(
        "Học máy là một lĩnh vực rộng lớn được phân chia theo nhiều góc nhìn khoa học khác nhau. "
        "Cách phân loại phổ biến và chuẩn mực nhất dựa trên Phương thức giám sát và Bản chất của dữ liệu đầu vào (Learning Paradigms)."
    )

    add_h2("3.1. Bốn phương thức học cốt lõi (Core Learning Paradigms)")

    # 3.1.1 Học có giám sát
    add_h3("3.1.1. Học có giám sát (Supervised Learning)")
    add_p(
        "Trong học có giám sát, tập dữ liệu huấn luyện D = {(x_1, y_1), (x_2, y_2), ..., (x_N, y_N)} "
        "chứa cả vector đặc trưng đầu vào x_i và nhãn mục tiêu tương ứng y_i được con người 'giám sát' gán nhãn sẵn. "
        "Mục tiêu là tìm hàm ánh xạ y ≈ f(x) sao cho có thể dự đoán chính xác nhãn của các mẫu mới chưa từng thấy trong tương lai."
    )
    add_p("Học có giám sát chia thành hai bài toán trung tâm:")
    add_bullet(
        "Nhãn đầu ra y là các giá trị rời rạc (rơi vào một tập hữu hạn các lớp C_1, C_2, ..., C_K). "
        "Bao gồm: Phân loại nhị phân (Binary Classification - 2 lớp như Ham/Spam, Âm tính/Dương tính), "
        "Phân loại đa lớp (Multi-class Classification - nhiều hơn 2 lớp nhưng mỗi mẫu chỉ có 1 nhãn như nhận diện chữ số 0-9), "
        "và Phân loại đa nhãn (Multi-label Classification - một mẫu có thể có nhiều nhãn cùng lúc).\n"
        "  • Các thuật toán tiêu biểu: Multinomial Naïve Bayes, Logistic Regression, Support Vector Machine (SVM), "
        "K-Nearest Neighbors (KNN), Cây quyết định (Decision Tree), Rừng ngẫu nhiên (Random Forest), XGBoost, Mạng nơ-ron tích chập (CNN).",
        "a) Bài toán Phân loại (Classification):"
    )
    add_bullet(
        "Nhãn đầu ra y là một biến số thực liên tục (y ∈ R). Mô hình tìm kiếm một hàm số biểu diễn xu hướng biến thiên "
        "của biến mục tiêu theo các biến độc lập.\n"
        "  • Các thuật toán tiêu biểu: Linear Regression (Hồi quy tuyến tính), Ridge / Lasso Regression (Hồi quy có hiệu chỉnh L1/L2), "
        "Support Vector Regression (SVR), Gradient Boosted Trees (LightGBM, CatBoost), Mạng nơ-ron nhiều tầng (MLP).",
        "b) Bài toán Hồi quy (Regression):"
    )

    # 3.1.2 Học không giám sát
    add_h3("3.1.2. Học không giám sát (Unsupervised Learning)")
    add_p(
        "Trong học không giám sát, tập dữ liệu huấn luyện chỉ bao gồm các đặc trưng đầu vào D = {x_1, x_2, ..., x_N} "
        "mà hoàn toàn không có bất kỳ nhãn mục tiêu y_i nào. Mô hình phải tự khám phá cấu trúc tiềm ẩn, mẫu tương đồng, "
        "phân bố xác suất hoặc quy luật nội tại của dữ liệu."
    )
    add_p("Các bài toán trụ cột trong học không giám sát bao gồm:")
    add_bullet(
        "Phân chia tập dữ liệu thành các nhóm (cụm) riêng biệt sao cho các điểm dữ liệu trong cùng một cụm có độ tương đồng cao nhất, "
        "đồng thời các điểm dữ liệu giữa các cụm khác nhau có sự khác biệt tối đa.\n"
        "  • Thuật toán tiêu biểu: K-Means, K-Medoids, Phân cụm phân cấp (Hierarchical Clustering), DBSCAN (Mật độ không gian).\n"
        "  • Ứng dụng: Phân khúc khách hàng mục tiêu trong Marketing, nén ảnh, gom cụm tin tức thời sự.",
        "a) Gom cụm dữ liệu (Clustering):"
    )
    add_bullet(
        "Biến đổi dữ liệu từ không gian có số chiều rất lớn d xuống không gian số chiều thấp hơn k (k << d) "
        "sao cho bảo toàn tối đa thông tin quan trọng hoặc phương sai của dữ liệu gốc. Giúp giải quyết 'Lời nguyền số chiều' "
        "(Curse of Dimensionality), nén dung lượng và trực quan hóa dữ liệu trên đồ thị 2D/3D.\n"
        "  • Thuật toán tiêu biểu: PCA (Phân tích thành phần chính), t-SNE, UMAP, Autoencoders.",
        "b) Giảm chiều dữ liệu (Dimensionality Reduction):"
    )
    add_bullet(
        "Khám phá các mối liên hệ ngầm hoặc xác suất cùng xuất hiện giữa các thuộc tính trong cơ sở dữ liệu lớn. "
        "Tiêu biểu là bài toán Phân tích giỏ hàng mua sắm (Market Basket Analysis) với luật kinh điển: 'Nếu khách hàng mua Bỉm thì 70% sẽ mua Bia'.\n"
        "  • Thuật toán tiêu biểu: Thuật toán Apriori, FP-Growth.",
        "c) Khai phá luật kết hợp (Association Rule Mining):"
    )
    add_bullet(
        "Nhận diện các mẫu dữ liệu khác biệt dị thường so với phần đông còn lại. Ứng dụng trong phát hiện gian lận thanh toán, "
        "phát hiện xâm nhập mạng (IDS), phát hiện hỏng hóc máy móc cảm biến IoT.\n"
        "  • Thuật toán: Isolation Forest, One-Class SVM, Local Outlier Factor (LOF).",
        "d) Phát hiện bất thường (Anomaly Detection):"
    )

    # 3.1.3 Học bán giám sát
    add_h3("3.1.3. Học bán giám sát (Semi-supervised Learning)")
    add_p(
        "Trong thực tế, việc thu thập dữ liệu thô (chưa gán nhãn) rất dễ dàng và rẻ tiền, nhưng chi phí để thuê chuyên gia "
        "gán nhãn thủ công (như bác sĩ đọc ảnh X-quang, luật sư đọc hợp đồng pháp lý) lại vô cùng đắt đỏ và tốn thời gian. "
        "Học bán giám sát là giải pháp kết hợp một lượng nhỏ dữ liệu có nhãn cùng một khối lượng rất lớn dữ liệu không có nhãn "
        "để nâng cao độ chính xác của bộ phân loại."
    )
    add_bullet(
        "Kỹ thuật Gán nhãn giả (Pseudo-Labeling / Self-Training): Huấn luyện mô hình cơ sở trên tập dữ liệu có nhãn ít ỏi ban đầu, "
        "dùng mô hình này để dự đoán nhãn cho tập dữ liệu chưa gán nhãn, chọn lọc các mẫu có độ tin cậy cao nhất (High Confidence) "
        "bổ sung vào tập huấn luyện và lặp lại quá trình.",
        "Cơ chế hoạt động điển hình:"
    )

    # 3.1.4 Học tăng cường
    add_h3("3.1.4. Học tăng cường (Reinforcement Learning - RL)")
    add_p(
        "Học tăng cường là phương thức học dựa trên sự tương tác giữa một tác tử thông minh (Agent) và môi trường động (Environment). "
        "Không có dữ liệu mẫu hay đáp án đúng/sai tức thì như học có giám sát; thay vào đó, Agent tự hành động thông qua cơ chế Thử và Sai "
        "(Trial and Error), nhận lại các tín hiệu phần thưởng (Reward) hoặc hình phạt (Penalty). Mục tiêu tối thượng của Agent là "
        "tìm ra một chiến lược hành động (Policy π) nhằm tối đa hóa tổng phần thưởng tích lũy trong dài hạn."
    )
    add_p("Hệ thống học tăng cường được mô hình hóa theo Quá trình ra quyết định Markov (MDP) gồm 5 thành phần:")
    add_bullet("Trạng thái hiện tại của môi trường mà tác tử cảm nhận được.", "• Trạng thái (State - s):")
    add_bullet("Tập hợp các hành động khả dĩ mà tác tử có thể thực hiện tại trạng thái s.", "• Hành động (Action - a):")
    add_bullet("Giá trị vô hướng môi trường phản hồi sau khi tác tử thực hiện hành động a.", "• Phần thưởng (Reward - r):")
    add_bullet("Hàm xác suất quyết định tác tử sẽ chọn hành động nào khi ở trạng thái s.", "• Chiến lược (Policy - π(a|s)):")
    add_bullet("Kỳ vọng tổng phần thưởng chiết khấu mà tác tử có thể tích lũy từ thời điểm hiện tại tới tương lai.", "• Hàm giá trị (Value Function V(s) / Q(s, a)):")

    add_p(
        "Các thuật toán tiêu biểu: Q-Learning, Deep Q-Network (DQN), PPO (Proximal Policy Optimization). "
        "Ứng dụng đột phá: Hệ thống chơi cờ vây siêu đẳng AlphaGo, điều khiển xe tự lái Waymo/Tesla, "
        "huấn luyện robot di chuyển, và đặc biệt là giai đoạn tinh chỉnh mô hình ngôn ngữ lớn LLM qua phản hồi con người (RLHF)."
    )

    add_h2("3.2. Các tiêu chí phân loại kiến trúc mô hình quan trọng khác")
    add_bullet(
        "Mô hình tham số (Parametric Models) giả định mối quan hệ tuân theo một hàm toán học có số lượng tham số cố định, "
        "không đổi theo kích thước dữ liệu (ví dụ: Linear Regression, Logistic Regression, Naïve Bayes). "
        "Ngược lại, Mô hình phi tham số (Non-parametric Models) không đặt giả định trước về dạng hàm số, số lượng tham số tự do tăng theo "
        "kích thước tập dữ liệu (ví dụ: K-Nearest Neighbors, Decision Trees, SVM với RBF kernel).",
        "A. Mô hình Tham số vs Phi tham số (Parametric vs Non-parametric):"
    )

    add_bullet(
        "Mô hình sinh (Generative Models) tìm cách học phân phối xác suất đồng thời P(X, Y) hoặc P(X), mô tả cách dữ liệu được tạo ra "
        "(ví dụ: Naïve Bayes, Gaussian Mixture Models, Variational Autoencoder, Generative Adversarial Networks - GAN). "
        "Ngược lại, Mô hình phân biệt (Discriminative Models) học trực tiếp xác suất có điều kiện P(Y | X) hoặc ranh giới phân tách "
        "giữa các lớp (ví dụ: Logistic Regression, Support Vector Machines, Random Forest).",
        "B. Mô hình Sinh vs Mô hình Phân biệt (Generative vs Discriminative):"
    )

    # Bảng tổng kết phân loại mô hình
    tbl_types = doc.add_table(rows=5, cols=5)
    tbl_types.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl_types, color_hex="94a3b8", sz="4")

    headers_types = ["Mô hình", "Bản chất dữ liệu", "Mục tiêu bài toán", "Thuật toán tiêu biểu", "Ứng dụng thực tế"]
    for j, h in enumerate(headers_types):
        cell = tbl_types.cell(0, j)
        cell.text = h
        set_cell_background(cell, "1e3a8a")
        set_cell_margins(cell, 100, 100, 110, 110)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.runs[0].font.bold = True
        p.runs[0].font.color.rgb = RGBColor(255, 255, 255)
        p.runs[0].font.size = Pt(10)

    types_data = [
        ["Học có giám sát (Supervised)", "Đầy đủ đầu vào x và nhãn y", "Dự đoán nhãn rời rạc hoặc số liên tục", "Naïve Bayes, SVM, Random Forest, XGBoost", "Lọc spam email, định giá nhà, nhận diện mặt"],
        ["Học không giám sát (Unsupervised)", "Chỉ có đầu vào x, không có nhãn", "Khám phá cấu trúc, gom nhóm, giảm chiều", "K-Means, DBSCAN, PCA, Isolation Forest", "Phân khúc khách hàng, nén ảnh, chống gian lận"],
        ["Học bán giám sát (Semi-supervised)", "Ít mẫu có nhãn + Nhiều mẫu không nhãn", "Khai thác dữ liệu lớn chưa gán nhãn", "Pseudo-labeling, Self-training, Graph-based", "Chẩn đoán y tế chuyên sâu, phân loại giọng nói"],
        ["Học tăng cường (Reinforcement)", "Tương tác môi trường, nhận thưởng/phạt", "Tối đa hóa phần thưởng tích lũy", "Q-Learning, DQN, PPO, Actor-Critic", "Xe tự lái, Game AI (AlphaGo), Robot tự hành"]
    ]

    for i, row in enumerate(types_data, start=1):
        for j, val in enumerate(row):
            cell = tbl_types.cell(i, j)
            cell.text = val
            set_cell_margins(cell, 70, 70, 90, 90)
            if i % 2 == 0:
                set_cell_background(cell, "f8fafc")
            p = cell.paragraphs[0]
            p.runs[0].font.size = Pt(9.5)
            if j == 0:
                p.runs[0].font.bold = True
                p.runs[0].font.color.rgb = RGBColor(30, 58, 138)

    add_p("")

    # =========================================================================
    # PHẦN 4: ĐÁNH GIÁ MỘT MÔ HÌNH HỌC MÁY
    # =========================================================================
    add_h1("4. Đánh giá một mô hình học máy")

    add_h2("4.1. Mục đích và Tầm quan trọng của việc Đánh giá mô hình")
    add_p(
        "Trong học máy, việc mô hình đạt độ chính xác 100% trên tập huấn luyện (Training Set) không hề đồng nghĩa với việc "
        "mô hình sẽ hoạt động tốt trong môi trường thực tế. Mục đích tối thượng của đánh giá mô hình là đo lường năng lực "
        "tổng quát hóa (Generalization Ability) – tức khả năng dự đoán chính xác trên dữ liệu mới hoàn toàn mà mô hình chưa từng gặp trong quá trình học."
    )

    add_p("Trong quá trình phát triển mô hình, hai hiểm họa phổ biến nhất là:")
    add_bullet(
        "Mô hình quá phức tạp (nhiều tham số, học quá sâu), ghi nhớ thuộc lòng cả những nhiễu (noise) ngẫu nhiên của tập Train. "
        "Biểu hiện: Sai số trên tập Train rất nhỏ, nhưng sai số trên tập Test/Val lại cực kỳ lớn. "
        "Khắc phục: Thu thập thêm dữ liệu, giảm độ phức tạp mô hình, áp dụng hiệu chỉnh Regularization (L1/L2), Dropout, "
        "kỹ thuật dừng sớm (Early Stopping), tỉa nhánh cây (Pruning).",
        "• Hiện tượng Quá khớp (Overfitting):"
    )
    add_bullet(
        "Mô hình quá đơn giản hoặc các đặc trưng cung cấp không đủ mạnh để nắm bắt cấu trúc bản chất của dữ liệu. "
        "Biểu hiện: Sai số rất cao ngay trên cả tập Train lẫn tập Test. "
        "Khắc phục: Tăng độ phức tạp của mô hình, bổ sung thêm đặc trưng mới (Feature Engineering), giảm hệ số phạt Regularization.",
        "• Hiện tượng Chưa khớp (Underfitting):"
    )

    add_math_box(
        "Sự đánh đổi Độ chệch - Phương sai (Bias-Variance Tradeoff)",
        "Tổng sai số dự kiến = Bias^2 + Variance + sigma^2 (Nhiễu không thể giảm bớt)",
        [
            "Bias (Độ chệch): Sai số do giả định đơn giản hóa sai lầm của thuật toán (Bias cao dẫn đến Underfitting).",
            "Variance (Phương sai): Độ nhạy của mô hình với những biến động ngẫu nhiên trong tập dữ liệu huấn luyện (Variance cao dẫn đến Overfitting).",
            "Mục tiêu: Tìm điểm dung hòa tối ưu (Sweet Spot) tối thiểu hóa tổng sai số dự đoán."
        ]
    )

    add_h2("4.2. Chiến lược phân chia dữ liệu và Kiểm định chéo (Cross-Validation)")
    add_bullet(
        "Phân chia tập dữ liệu gốc thành 3 tập riêng biệt: Tập Huấn luyện (Train ~ 70%), Tập Kiểm định (Validation ~ 15% - dùng để chọn siêu tham số "
        "và dừng sớm), và Tập Kiểm tra độc lập (Test ~ 15% - hoàn toàn không đụng tới trong quá trình huấn luyện, chỉ mở ra để chấm điểm cuối cùng).",
        "1. Phương pháp Hold-Out:"
    )
    add_bullet(
        "Chia dữ liệu thành K phần (folds) bằng nhau. Mô hình được huấn luyện K lần: ở mỗi lần, chọn 1 fold làm tập kiểm tra và K-1 folds còn lại làm tập huấn luyện. "
        "Kết quả đánh giá cuối cùng là giá trị trung bình cộng và độ lệch chuẩn của K lần thử nghiệm. Giúp giảm thiểu tối đa sai lệch ngẫu nhiên do cách chia mẫu.",
        "2. Kiểm định chéo K phần (K-Fold Cross-Validation):"
    )
    add_bullet(
        "Đặc biệt bắt buộc đối với dữ liệu mất cân bằng (Imbalanced Data). Kỹ thuật này đảm bảo tỷ lệ phân bố giữa các lớp trong từng fold luôn tương đương "
        "hoàn hảo với tỷ lệ gốc của toàn bộ tập dữ liệu (ví dụ: giữ nguyên tỷ lệ 90% Ham - 10% Spam trong từng fold).",
        "3. Phân tầng kiểm định (Stratified K-Fold):"
    )

    add_h2("4.3. Các chỉ số đánh giá cho bài toán Phân loại (Classification Metrics)")

    add_h3("4.3.1. Ma trận nhầm lẫn (Confusion Matrix)")
    add_p(
        "Ma trận nhầm lẫn là công cụ nền tảng nhất để trực quan hóa hiệu năng phân loại, đối chiếu giữa Nhãn thực tế (Ground Truth) "
        "và Nhãn dự đoán (Predicted). Đối với bài toán nhị phân, ma trận có kích thước 2x2:"
    )

    # Bảng Confusion Matrix
    tbl_cm = doc.add_table(rows=3, cols=3)
    tbl_cm.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl_cm, color_hex="94a3b8", sz="6")

    cm_cells = [
        ["Ma trận nhầm lẫn 2x2", "Dự đoán DƯƠNG (Predicted Positive)", "Dự đoán ÂM (Predicted Negative)"],
        ["Thực tế DƯƠNG (Actual Positive)", "True Positive (TP)\n[Dự đoán đúng mẫu dương tính]", "False Negative (FN) - Lỗi Loại II\n[Bỏ sót mẫu dương tính thực tế]"],
        ["Thực tế ÂM (Actual Negative)", "False Positive (FP) - Lỗi Loại I\n[Báo động nhầm mẫu âm tính]", "True Negative (TN)\n[Dự đoán đúng mẫu âm tính]"]
    ]
    for i, row in enumerate(cm_cells):
        for j, val in enumerate(row):
            cell = tbl_cm.cell(i, j)
            cell.text = val
            set_cell_margins(cell, 80, 80, 110, 110)
            p = cell.paragraphs[0]
            if i == 0 or j == 0:
                p.runs[0].font.bold = True
                set_cell_background(cell, "1e3a8a" if i == 0 else "e2e8f0")
                if i == 0:
                    p.runs[0].font.color.rgb = RGBColor(255, 255, 255)
            else:
                p.runs[0].font.size = Pt(10)
                if (i == 1 and j == 1) or (i == 2 and j == 2):
                    set_cell_background(cell, "dcfce7") # Green tint for correct
                else:
                    set_cell_background(cell, "fee2e2") # Red tint for errors

    add_p("")
    add_p(
        "Ý nghĩa thực tiễn của Lỗi Loại I và Lỗi Loại II:\n"
        "• Trong bài toán Lọc thư rác: FP (Lỗi Loại I) là khi thư công việc quan trọng của đối tác bị đánh dấu nhầm thành Spam – gây hậu quả nghiêm trọng. "
        "Trong khi đó FN (Lỗi Loại II) là khi lọt một vài thư rác vào hòm thư chính – ít nguy hại hơn. Do đó, hệ thống lọc spam đòi hỏi Precision cực cao.\n"
        "• Trong bài toán Y tế (chẩn đoán ung thư): FN (Lỗi Loại II) là bệnh nhân ung thư bị chẩn đoán nhầm là khỏe mạnh – dẫn đến tử vong. "
        "Do đó, y tế bắt buộc phải ưu tiên tối đa Recall (Độ nhạy) để không bỏ sót bất kỳ mầm bệnh nào."
    )

    add_h3("4.3.2. Các chỉ số đo lường dẫn xuất")

    add_math_box(
        "1. Độ chính xác tổng thể (Accuracy)",
        "Accuracy = (TP + TN) / (TP + TN + FP + FN)",
        [
            "Ý nghĩa: Tỷ lệ phần trăm các mẫu được mô hình dự đoán chính xác trên toàn bộ tập dữ liệu.",
            "Bẫy dữ liệu mất cân bằng (Accuracy Paradox): Khi dữ liệu có 99% mẫu Ham và 1% Spam, mô hình 'ngốc' chỉ cần đoán 100% là Ham vẫn đạt Accuracy 99% nhưng hoàn toàn vô dụng. Vì vậy Accuracy không đáng tin cậy trên dữ liệu mất cân bằng."
        ]
    )

    add_math_box(
        "2. Độ chuẩn xác (Precision)",
        "Precision = TP / (TP + FP)",
        [
            "Ý nghĩa: Trong tất cả các trường hợp mô hình dự đoán là DƯƠNG (Positive), có bao nhiêu phần trăm thực sự là Dương tính.",
            "Ý nghĩa thực tế: Thể hiện độ tin cậy của mô hình khi đưa ra khẳng định (Precision càng cao thì càng ít báo động giả FP)."
        ]
    )

    add_math_box(
        "3. Độ thu hồi / Độ nhạy (Recall / Sensitivity)",
        "Recall = TP / (TP + FN)",
        [
            "Ý nghĩa: Trong tất cả các trường hợp thực tế là DƯƠNG (Positive), mô hình đã tìm ra và phát hiện được bao nhiêu phần trăm.",
            "Ý nghĩa thực tế: Thể hiện năng lực bao quát, không bỏ sót đối tượng mục tiêu (Recall càng cao thì FN càng thấp)."
        ]
    )

    add_math_box(
        "4. Điểm F1 (F1-Score)",
        "F1 = 2 * (Precision * Recall) / (Precision + Recall)",
        [
            "Ý nghĩa: Trung bình điều hòa (Harmonic Mean) giữa Precision và Recall.",
            "Tại sao dùng Harmonic Mean: Nếu một trong hai chỉ số (Precision hoặc Recall) bị rơi xuống quá thấp (gần 0), điểm F1 sẽ bị phạt nặng và rơi xuống thấp, buộc mô hình phải cân bằng hài hòa cả hai yếu tố."
        ]
    )

    add_math_box(
        "5. Đường cong ROC và Diện tích dưới đường cong (AUC-ROC)",
        "ROC Curve: Biểu diễn True Positive Rate (Recall) theo False Positive Rate (FPR = 1 - Specificity)",
        [
            "AUC = 0.5: Mô hình đoán ngẫu nhiên (hoàn toàn vô giá trị).",
            "AUC từ 0.8 đến 0.9: Mô hình đạt chất lượng tốt; AUC > 0.9: Mô hình xuất sắc.",
            "Ưu điểm lớn nhất: Đo lường năng lực phân tách tổng quát của mô hình độc lập với bất kỳ ngưỡng cắt quyết định (Threshold) nào."
        ]
    )

    add_h2("4.4. Các chỉ số đánh giá cho bài toán Hồi quy (Regression Metrics)")
    add_p("Trong bài toán hồi quy (biến mục tiêu y liên tục), mô hình được đánh giá thông qua khoảng cách sai số giữa giá trị thực tế y_i và giá trị dự đoán ŷ_i:")

    add_bullet(
        "MAE = (1 / n) * Sum |y_i - ŷ_i|\n"
        "Đo sai số trung bình tuyệt đối, có cùng đơn vị đo với biến mục tiêu. Rất trực quan và có tính bền vững (robust), không bị chi phối quá mạnh bởi các điểm dị biệt (outliers).",
        "• Sai số tuyệt đối trung bình (MAE - Mean Absolute Error):"
    )

    add_bullet(
        "MSE = (1 / n) * Sum (y_i - ŷ_i)^2\n"
        "Bình phương sai số trước khi lấy trung bình. Do tính chất bình phương, MSE phạt rất nặng những sai số lớn. Rất thích hợp khi các lỗi dự đoán lớn tiềm ẩn rủi ro nghiêm trọng.",
        "• Sai số bình phương trung bình (MSE - Mean Squared Error):"
    )

    add_bullet(
        "RMSE = Sqrt(MSE) = Sqrt[ (1 / n) * Sum (y_i - ŷ_i)^2 ]\n"
        "Căn bậc hai của MSE giúp đưa sai số về lại cùng đơn vị đo ban đầu với biến mục tiêu, vừa nhạy cảm với các lỗi lớn vừa dễ diễn giải.",
        "• Căn bậc hai sai số bình phương trung bình (RMSE):"
    )

    add_bullet(
        "R^2 = 1 - [ Sum (y_i - ŷ_i)^2 ] / [ Sum (y_i - y_mean)^2 ]\n"
        "Đo lường tỷ lệ phần trăm phương sai của biến mục tiêu được giải thích bởi các biến đặc trưng trong mô hình. "
        "R^2 thuộc (-∞, 1]. Nếu R^2 = 1.0: Mô hình dự đoán hoàn hảo; R^2 = 0: Mô hình không tốt hơn việc lấy trung bình đơn giản.",
        "• Hệ số xác định (R-squared / R^2) và Adjusted R^2:"
    )

    add_h2("4.5. Các chỉ số đánh giá bài toán Gom cụm (Clustering Metrics)")
    add_bullet(
        "Đo lường mức độ tương đồng của một điểm với cụm của chính nó (cohesion) so với cụm lân cận gần nhất (separation). "
        "Giá trị nằm trong khoảng [-1, +1]. Điểm số càng gần +1 chứng tỏ việc phân cụm càng rõ ràng và chính xác.",
        "• Điểm Silhouette (Silhouette Score):"
    )
    add_bullet(
        "Đo lường tổng khoảng cách bình phương từ các điểm tới tâm cụm tương ứng. Biểu đồ đường gấp khúc Inertia theo số cụm K "
        "giúp xác định 'điểm uốn' tối ưu (Elbow Method) để chọn số lượng cụm K hợp lý nhất.",
        "• Phương pháp Điểm uốn (Elbow Method / Inertia):"
    )

    # =========================================================================
    # PHẦN 5: QUY TRÌNH PHÁT TRIỂN MỘT MÔ HÌNH HỌC MÁY
    # =========================================================================
    add_h1("5. Quy trình phát triển một mô hình học máy (End-to-End Pipeline)")
    add_p(
        "Xây dựng một hệ thống học máy chất lượng công nghiệp không chỉ đơn thuần là gọi một hàm fit() thuật toán. "
        "Nó là một vòng đời khép kín kết hợp giữa Khoa học Dữ liệu và Kỹ thuật Phần mềm (chuẩn CRISP-DM và văn hóa MLOps hiện đại) "
        "gồm 8 giai đoạn tuần tự và lặp lại liên tục:"
    )

    # Giai đoạn 1
    add_h2("Giai đoạn 1: Xác định bài toán kinh doanh & Tiêu chí thành công (Business Understanding)")
    add_bullet("Hiểu rõ nỗi đau nghiệp vụ (Business Pain Point). Ví dụ: Người dùng than phiền hòm thư bị quá nhiều tin nhắn lừa đảo tài khoản.", "Nhiệm vụ:")
    add_bullet("Chuyển hóa bài toán thực tế thành bài toán học máy: Phân loại nhị phân văn bản có giám sát (Supervised Binary Text Classification).", "Mô hình hóa:")
    add_bullet("Định lượng mục tiêu thành công kép: Chỉ số nghiệp vụ (Giảm 90% thư rác lọt vào Inbox) và Chỉ số kỹ thuật ML (F1-score > 98%, độ trễ suy luận < 50ms/email).", "Tiêu chí thành công:")
    add_bullet("Đánh giá tính khả thi: Có sẵn nguồn dữ liệu không? Chi phí tính toán phần cứng thế nào? Học máy có thực sự cần thiết hay dùng rule-based tốt hơn?", "Thẩm định khả thi:")

    # Giai đoạn 2
    add_h2("Giai đoạn 2: Thu thập & Tích hợp dữ liệu (Data Collection & Ingestion)")
    add_bullet("Khai thác từ cơ sở dữ liệu nội bộ (SQL/NoSQL), REST API, file log hệ thống, IoT sensor, hoặc cào dữ liệu web (Web Scraping). Trong đề tài của nhóm: Tích hợp tập dữ liệu chuẩn Kaggle/UCI SMS Spam Collection gồm 5.572 mẫu tin nhắn.", "Nguồn dữ liệu:")
    add_bullet("Xác thực tính hợp pháp bản quyền dữ liệu, chính sách bảo vệ quyền riêng tư người dùng (GDPR) và phòng chống rò rỉ dữ liệu nhạy cảm.", "Tuân thủ pháp lý:")
    add_bullet("Xây dựng đường ống thu nạp dữ liệu tự động (Data Pipeline với Apache Kafka, Airflow).", "Tự động hóa:")

    # Giai đoạn 3
    add_h2("Giai đoạn 3: Khám phá & Tiền xử lý dữ liệu (EDA & Data Preprocessing)")
    add_bullet("Phân tích phân phối thống kê (mean, median, độ lệch chuẩn, độ lệch skewness). Trực quan hóa tương quan giữa các biến bằng biểu đồ phân tán (Scatter plot), Histogram, Heatmap ma trận tương quan.", "Khám phá dữ liệu (EDA):")
    add_bullet("Điền giá trị thiếu bằng trung bình (Mean), trung vị (Median), tần suất nhiều nhất (Mode) hoặc thuật toán KNN Imputer; loại bỏ dòng nếu tỷ lệ khuyết quá nhỏ.", "Xử lý dữ liệu khuyết (Missing Values):")
    add_bullet("Phát hiện qua phân vị IQR (Interquartile Range) hoặc Z-Score; quyết định cắt tỉa (Winsorization) hoặc loại bỏ.", "Xử lý ngoại lai (Outliers):")
    add_bullet("Nếu một lớp chiếm đa số áp đảo (như gian lận thẻ chiếm 0.1%): Áp dụng kỹ thuật tăng mẫu thiểu số (SMOTE, ADASYN) hoặc giảm mẫu đa số (Undersampling), hoặc gán trọng số phạt hàm mất mát (Class Weights).", "Cân bằng dữ liệu (Imbalanced Handling):")
    add_bullet("Chuẩn hóa chữ thường, xóa URL/Email/Số/Dấu câu, loại bỏ Stopwords, chuẩn hóa từ (Stemming / Lemmatization).", "Tiền xử lý văn bản chuyên biệt (NLP):")

    # Giai đoạn 4
    add_h2("Giai đoạn 4: Kỹ nghệ đặc trưng & Chọn lọc đặc trưng (Feature Engineering & Selection)")
    add_p(
        "\"Kỹ nghệ đặc trưng là nghệ thuật biến dữ liệu thô thành những thuộc tính làm cho thuật toán học máy phát huy hiệu quả tối đa.\" "
        "Đây là khâu quyết định trực tiếp tới 80% độ chính xác của toàn bộ hệ thống."
    )
    add_bullet("Chuyển hóa văn bản thành vector số học qua Mô hình túi từ (Bag-of-Words - CountVectorizer), TF-IDF hoặc Word Embeddings (Word2Vec, BERT).", "• Vector hóa văn bản:")
    add_bullet("One-Hot Encoding (cho biến phân loại không thứ bậc ít mức) hoặc Label / Ordinal Encoding (cho biến có thứ bậc rõ ràng).", "• Mã hóa biến phân loại:")
    add_bullet("Min-Max Scaler (đưa về đoạn [0, 1]) hoặc Standard Scaler (Z-score: đưa về trung bình 0, phương sai 1). Cực kỳ quan trọng với các mô hình dựa trên khoảng cách (KNN, SVM, K-Means) hoặc Gradient Descent.", "• Chuẩn hóa tỷ lệ (Feature Scaling):")
    add_bullet("Loại bỏ đặc trưng thừa, nhiễu và đa cộng tuyến thông qua: Phương pháp lọc (Filter: hệ số tương quan Pearson, Chi-Square), Phương pháp bọc (Wrapper: RFE) hoặc Phương pháp nhúng (Embedded: Lasso L1 regularization, Tree Feature Importance).", "• Lựa chọn đặc trưng (Feature Selection):")

    # Giai đoạn 5
    add_h2("Giai đoạn 5: Lựa chọn mô hình & Huấn luyện (Model Selection & Training)")
    add_bullet("Luôn bắt đầu bằng việc xây dựng một mô hình cơ sở thật đơn giản (Dummy Classifier, Logistic Regression cơ bản) để làm thước đo mốc so sánh.", "1. Xây dựng Baseline Model:")
    add_bullet("Thử nghiệm song song nhiều họ thuật toán khác nhau: Mô hình xác suất (Naïve Bayes), Mô hình tuyến tính (Logistic Regression), Cây quyết định & Rừng (Random Forest, XGBoost), Mạng nơ-ron (MLP).", "2. Thử nghiệm đa dạng thuật toán:")
    add_bullet("Tìm kiếm bộ tham số tối ưu (như hệ số làm mịn alpha, độ sâu cây max_depth, tốc độ học learning_rate) thông qua Grid Search (vét cạn), Random Search (ngẫu nhiên) hoặc Bayesian Optimization (Optuna).", "3. Tinh chỉnh siêu tham số (Hyperparameter Tuning):")
    add_bullet("Kết hợp nhiều mô hình riêng lẻ để đạt hiệu năng vượt trội: Bagging (Random Forest), Boosting (XGBoost, LightGBM), hoặc Stacking.", "4. Kỹ thuật Ensemble Learning:")

    # Giai đoạn 6
    add_h2("Giai đoạn 6: Đánh giá mô hình & Kiểm định chuyên sâu (Model Validation & Governance)")
    add_bullet("Chạy mô hình trên tập Test độc lập hoàn toàn (Unseen Data) bằng Stratified K-Fold Cross-Validation.", "1. Đánh giá khách quan:")
    add_bullet("Lập bảng Confusion Matrix chi tiết, đi sâu phân tích từng ca mô hình dự đoán sai (Sai sót do nhãn dữ liệu nhiễu hay do câu từ mơ hồ?).", "2. Phân tích lỗi (Error Analysis):")
    add_bullet("Sử dụng kỹ thuật SHAP (Shapley Additive exPlanations) hoặc Log-Odds Ratio (trong Naïve Bayes của Nhóm 11) để chỉ ra chính xác từ khóa/đặc trưng nào đã thúc đẩy mô hình đưa ra quyết định.", "3. Năng lực giải thích (Explainable AI - XAI):")
    add_bullet("Kiểm tra xem mô hình có bị thiên vị, phân biệt đối xử theo độ tuổi, giới tính, tôn giáo hay vùng miền hay không.", "4. Thẩm định đạo đức & công bằng (Fairness & Bias Audit):")

    # Giai đoạn 7
    add_h2("Giai đoạn 7: Đóng gói & Triển khai mô hình (Model Packaging & Deployment)")
    add_bullet("Lưu trữ cấu trúc và trọng số mô hình thành file nhị phân (Joblib, Pickle, ONNX, TorchScript).", "1. Đóng gói mô hình (Serialization):")
    add_bullet("Đóng gói mã nguồn, mô hình và thư viện phụ thuộc vào Docker Container để đảm bảo chạy đồng nhất trên mọi máy chủ.", "2. Container hóa:")
    add_bullet("Lựa chọn phương thức phục vụ suy luận phù hợp:\n"
               "  - Suy luận theo lô (Batch Inference): Chạy định kỳ nửa đêm cho khối lượng dữ liệu khổng lồ.\n"
               "  - Suy luận thời gian thực (Real-time Inference): Phục vụ qua RESTful API / gRPC Microservice (FastAPI, Flask, Triton Server).\n"
               "  - Nhúng thiết bị đầu cuối (Edge AI): Tối ưu hóa chạy trực tiếp trên điện thoại/IoT bằng TensorFlow Lite hoặc ONNX Runtime.", "3. Hình thức phục vụ (Serving Modes):")
    add_bullet("Áp dụng chiến lược phát hành an toàn: Canary Deployment (triển khai cho 5% người dùng trước), Shadow Deployment (chạy song song kiểm tra ngầm) hoặc A/B Testing.", "4. Chiến lược phát hành an toàn:")

    # Giai đoạn 8
    add_h2("Giai đoạn 8: Giám sát, Bảo trì & Vận hành MLOps (Monitoring & Continuous Retraining)")
    add_bullet("Đo lường thời gian phản hồi (Latency), số lượng yêu cầu mỗi giây (Throughput), tải CPU, RAM và GPU của máy chủ.", "1. Giám sát hạ tầng kỹ thuật:")
    add_bullet("Theo dõi hiện tượng Trôi dữ liệu (Data Drift: phân phối đầu vào P(X) thay đổi) và Trôi khái niệm (Concept Drift: quan hệ giữa P(Y|X) thay đổi do hành vi người dùng hoặc đối thủ thay đổi chiêu trò lừa đảo).", "2. Giám sát suy thoái mô hình (Model Degradation & Drift):")
    add_bullet("Thiết lập hệ thống CI/CD/CT (Continuous Training) tự động kích hoạt quá trình huấn luyện lại mô hình và thẩm định tự động ngay khi hiệu năng suy giảm dưới ngưỡng an toàn.", "3. Tự động hóa tái huấn luyện (Retraining Loop):")

    # Bảng tổng kết 8 bước
    tbl_pipe = doc.add_table(rows=9, cols=4)
    tbl_pipe.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl_pipe, color_hex="94a3b8", sz="4")

    headers_pipe = ["Giai đoạn", "Mục tiêu cốt lõi", "Công việc chính", "Đầu ra / Artifacts"]
    for j, h in enumerate(headers_pipe):
        cell = tbl_pipe.cell(0, j)
        cell.text = h
        set_cell_background(cell, "1e3a8a")
        set_cell_margins(cell, 100, 100, 110, 110)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.runs[0].font.bold = True
        p.runs[0].font.color.rgb = RGBColor(255, 255, 255)
        p.runs[0].font.size = Pt(10)

    pipe_data = [
        ["1. Định nghĩa bài toán", "Chuyển bài toán thực tế thành bài toán ML", "Xác định mục tiêu KPI, thẩm định tính khả thi", "Tài liệu đặc tả yêu cầu, Metrics đo lường"],
        ["2. Thu thập dữ liệu", "Xây dựng kho dữ liệu đại diện và phong phú", "Tích hợp DB, API, Scraping, kiểm tra bản quyền", "Tập dữ liệu thô (Raw Datasets)"],
        ["3. Tiền xử lý & EDA", "Làm sạch dữ liệu, thấu hiểu cấu trúc dữ liệu", "Phân tích phân phối, xử lý missing, outlier, balance", "Tập dữ liệu sạch (Cleaned Data)"],
        ["4. Kỹ nghệ đặc trưng", "Tạo ra các thuộc tính có tính phân tách cao", "Vector hóa BoW/TF-IDF, Scaling, Encoding, RFE", "Ma trận đặc trưng số học (X, y)"],
        ["5. Huấn luyện mô hình", "Tìm kiếm mô hình và tham số tối ưu nhất", "Baseline model, thử nghiệm đa thuật toán, Tuning", "Trọng số mô hình đã huấn luyện (θ*)"],
        ["6. Thẩm định chuyên sâu", "Đánh giá khả năng tổng quát hóa thực tế", "K-Fold, Confusion Matrix, XAI (SHAP/Log-Odds)", "Báo cáo kiểm thử hiệu năng & đạo đức"],
        ["7. Triển khai mô hình", "Đưa mô hình vào phục vụ người dùng thực", "Đóng gói Docker, REST API, A/B Testing", "Dịch vụ Microservice đang chạy trực tiếp"],
        ["8. Giám sát & MLOps", "Đảm bảo hệ thống duy trì chất lượng ổn định", "Giám sát Data Drift, Concept Drift, Retrain", "Bảng theo dõi Dashboard & CI/CD Pipeline"]
    ]

    for i, row in enumerate(pipe_data, start=1):
        for j, val in enumerate(row):
            cell = tbl_pipe.cell(i, j)
            cell.text = val
            set_cell_margins(cell, 70, 70, 90, 90)
            if i % 2 == 0:
                set_cell_background(cell, "f8fafc")
            p = cell.paragraphs[0]
            p.runs[0].font.size = Pt(9.5)
            if j == 0:
                p.runs[0].font.bold = True
                p.runs[0].font.color.rgb = RGBColor(30, 58, 138)

    add_p("")

    # =========================================================================
    # KẾT LUẬN & LIÊN HỆ ĐỀ TÀI BTL
    # =========================================================================
    add_h1("6. Kết luận và Liên hệ đề tài Bài tập lớn của Nhóm 11")
    add_p(
        "Học máy đã và đang tạo ra một cuộc cách mạng sâu sắc trong cách con người giải quyết các bài toán công nghệ thông tin. "
        "Bằng việc chuyển đổi từ tư duy lập trình luật lệ cứng nhắc sang mô hình suy diễn quy nạp dựa trên dữ liệu, "
        "học máy mở ra khả năng tự động hóa vượt bậc đối với những bài toán phi cấu trúc phức tạp mà trước đây máy tính bất lực."
    )
    add_p(
        "Trong khuôn khổ Bài tập lớn môn Trí tuệ Nhân tạo, Nhóm 11 đã hiện thực hóa trọn vẹn toàn bộ lý thuyết nền tảng trên "
        "thông qua đề tài: 'Xây dựng hệ thống phân loại thư rác bằng thuật toán Multinomial Naïve Bayes From Scratch'. "
        "Cụ thể:\n"
        "• Áp dụng mô hình Học có giám sát (Supervised Learning) với bài toán Phân loại nhị phân (Binary Text Classification).\n"
        "• Lập trình From Scratch thuật toán lõi CustomMultinomialNB và bộ vector hóa CustomCountVectorizer thuần túy bằng NumPy, "
        "giải quyết triệt để vấn đề tần suất bằng 0 bằng kỹ thuật làm mịn Laplace (alpha = 1.0) và loại bỏ lỗi tràn số dưới bằng Log-Likelihood.\n"
        "• Đánh giá mô hình toàn diện qua Ma trận nhầm lẫn (Confusion Matrix), Accuracy, Precision, Recall và F1-Score trên tập kiểm tra độc lập, "
        "đối chứng thực nghiệm 1-1 với thư viện chuẩn Scikit-learn (sai số log-likelihood < 1e-7, tỷ lệ đồng thuận 100%).\n"
        "• Cung cấp năng lực Giải thích mô hình (Explainable AI - XAI) thông qua xếp hạng trọng số Log-Odds Ratio của từng từ khóa.\n"
        "• Tuân thủ nghiêm ngặt quy trình chuẩn MLOps: Từ tiền xử lý chống rò rỉ dữ liệu (Data Leakage), đóng gói Backend REST API (app_server.py), "
        "đến phát triển hai giao diện người dùng hoàn chỉnh (Web Dashboard hiện đại và Desktop GUI Tkinter native)."
    )

    p_end = doc.add_paragraph()
    p_end.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_end.paragraph_format.space_before = Pt(14)
    r_end = p_end.add_run("Hà Nội, Ngày hoàn thành báo cáo chuyên đề – Nhóm 11")
    r_end.font.italic = True
    r_end.font.size = Pt(11)
    r_end.font.color.rgb = RGBColor(100, 116, 139)

    # Lưu tài liệu trực tiếp vào file Nhóm_11.docx
    output_filename = "Nhóm_11.docx"
    doc.save(output_filename)
    print(f"[OK] Đã tạo thành công tài liệu Word chuyên nghiệp: {output_filename}")

if __name__ == "__main__":
    build_document()
