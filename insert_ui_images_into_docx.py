"""
Script cập nhật file BTL TTNT.docx hoàn hảo:
1. Phục hồi từ backup gốc để thực hiện sửa đổi sạch sẽ và chính xác.
2. Sửa các công thức và số liệu bị khuyết trong văn bản.
3. Chèn ảnh minh chứng kiểm thử 2 mẫu dữ liệu vào mục 2.4 (Đúng thứ tự: Tiêu đề giới thiệu -> Ảnh 1 -> Caption 1 -> Ảnh 2 -> Caption 2).
4. Chèn đầy đủ 6 ảnh giao diện người dùng kèm chú thích chi tiết vào phần '1. Đánh giá các kết quả đạt được' (Mục Về mặt kỹ thuật phần mềm & ứng dụng).
"""

import os
import shutil
import docx
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

def main():
    backup_path = "BTL_TTNT_pre_image_backup.docx"
    doc_path = "BTL TTNT.docx"
    
    # 1. Khôi phục từ bản backup gốc sạch sẽ
    shutil.copy2(backup_path, doc_path)
    doc = docx.Document(doc_path)
    print(f"Loaded document from backup: {doc_path} ({len(doc.paragraphs)} paragraphs)")

    # -------------------------------------------------------------
    # 2. Sửa các số liệu bị khuyết trong văn bản
    # -------------------------------------------------------------
    corrections = {
        220: "True Positive (TP = 6): Bắt chính xác 100% các mẫu thư rác trong tập Test.",
        225: "Kết quả dự đoán: [SPAM] (Độ tin cậy: 99.99% - 100.00%)",
        226: "Phân phối xác suất: HAM = 0.01% | SPAM = 99.99%",
        228: "'now': Trọng số +1.813 -> Kéo mạnh về phía SPAM",
        229: "'claim': Trọng số +1.658 -> Kéo mạnh về phía SPAM",
        230: "'cash': Trọng số +1.253 -> Kéo mạnh về phía SPAM",
        231: "'urgent': Trọng số +1.253 -> Kéo mạnh về phía SPAM",
        234: "Kết quả dự đoán: [HAM] (Độ tin cậy: 99.99% - 100.00%)",
        235: "Phân phối xác suất: HAM = 99.99% | SPAM = 0.01%",
        237: "'please': Trọng số -1.925 -> Kéo mạnh về phía HAM",
        238: "'can': Trọng số -1.520 -> Kéo mạnh về phía HAM",
        239: "'attached': Trọng số -1.232 -> Kéo mạnh về phía HAM",
        240: "'meeting': Trọng số -1.232 -> Kéo mạnh về phía HAM",
        244: "Kết quả dự đoán: [SPAM] (Độ tin cậy: 96.57%)",
        245: "Phân phối xác suất: HAM = 3.43% | SPAM = 96.57%",
        246: "Từ khóa đặc trưng: 'now' (+1.813), 'guaranteed' (+0.965), 'crypto' (+0.560).",
        249: "Chuỗi rỗng (\"\"): Mô hình cảnh báo văn bản rỗng, tự động gán nhãn an toàn HAM (100.00%) tránh gây lỗi chương trình.",
        251: "Chuỗi chứa toàn bộ từ mới chưa từng học (\"Xyzqwerty abcdefgh unknownword\"): Mô hình nhận diện tình trạng Out-Of-Vocabulary (OOV), suy luận an toàn dựa trên phân phối xác suất tiên nghiệm (Prior Probability: HAM 50.00% / SPAM 50.00%).",
        259: "Cài đặt thành công mô hình CustomMultinomialNB và CustomCountVectorizer từ đầu bằng NumPy với độ chính xác và tham số toán học khớp tuyệt đối 100% với thư viện chuẩn công nghiệp scikit-learn.",
        260: "Giải quyết triệt để 2 vấn đề kinh điển trong NLP: hiện tượng xác suất bằng 0 (Zero-Frequency) bằng Laplace Smoothing (alpha = 1.0) và lỗi tràn số dưới (Arithmetic Underflow) bằng không gian Log-Likelihood."
    }

    for idx, new_text in corrections.items():
        if idx < len(doc.paragraphs):
            doc.paragraphs[idx].text = new_text

    print("[+] Đã sửa các giá trị text bị khuyết thành công.")

    # -------------------------------------------------------------
    # 3. Chèn ảnh minh chứng kiểm thử tại mục 2.4 (Trước 'Phần kết luận')
    # -------------------------------------------------------------
    target_p255 = None
    target_p_conclusion_header = None
    
    for i, p in enumerate(doc.paragraphs):
        if "(Chụp kết quả thực hiện chương trình với các mẫu dữ liệu đã kiểm thử)." in p.text:
            target_p255 = p
        if "Phần kết luận" in p.text and p.style.name == "Heading 1":
            target_p_conclusion_header = p

    if target_p255 and target_p_conclusion_header:
        target_p255.text = "Dưới đây là ảnh chụp màn hình minh chứng kết quả thực thi chương trình trên giao diện Web Dashboard với 2 mẫu dữ liệu đầu vào tiêu biểu (Mẫu 1 - Thư rác trúng thưởng và Mẫu 2 - Email công việc hợp lệ):"
        target_p255.runs[0].font.bold = True

        # Chèn TRƯỚC target_p_conclusion_header (tức là SAU target_p255)
        # 1. Ảnh kiểm thử Mẫu 1 (SPAM)
        p_img1 = target_p_conclusion_header.insert_paragraph_before()
        p_img1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = p_img1.add_run()
        r1.add_picture("screenshot_web_predict_spam.png", width=Inches(5.8))

        p_cap1 = target_p_conclusion_header.insert_paragraph_before()
        p_cap1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rcap1 = p_cap1.add_run("Hình 2.2: Kết quả thực nghiệm phân loại Mẫu 1 (Thư rác trúng thưởng) trên giao diện Web Dashboard.")
        rcap1.font.italic = True
        rcap1.font.size = Pt(10)

        # Dòng trắng cách đoạn
        target_p_conclusion_header.insert_paragraph_before()

        # 2. Ảnh kiểm thử Mẫu 2 (HAM)
        p_img2 = target_p_conclusion_header.insert_paragraph_before()
        p_img2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r2 = p_img2.add_run()
        r2.add_picture("screenshot_web_predict_ham.png", width=Inches(5.8))

        p_cap2 = target_p_conclusion_header.insert_paragraph_before()
        p_cap2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rcap2 = p_cap2.add_run("Hình 2.3: Kết quả thực nghiệm phân loại Mẫu 2 (Email công việc hợp lệ) trên giao diện Web Dashboard.")
        rcap2.font.italic = True
        rcap2.font.size = Pt(10)

        # Dòng trắng cách đoạn
        target_p_conclusion_header.insert_paragraph_before()

        print("[+] Đã chèn ảnh kiểm thử tại mục 2.4 đúng thứ tự thành công.")

    # -------------------------------------------------------------
    # 4. Chèn ảnh giao diện vào '1. Đánh giá các kết quả đạt được'
    # -------------------------------------------------------------
    target_p_limitations = None
    for p in doc.paragraphs:
        if "2. Hạn chế và hướng phát triển đề tài" in p.text:
            target_p_limitations = p
            break

    if target_p_limitations:
        def add_p(text="", bold=False, italic=False, font_size=11, align=WD_ALIGN_PARAGRAPH.LEFT):
            p = target_p_limitations.insert_paragraph_before()
            p.alignment = align
            if text:
                r = p.add_run(text)
                r.font.bold = bold
                r.font.italic = italic
                r.font.size = Pt(font_size)
            return p

        def add_img(img_filename, caption_text, width_inch=5.8):
            p_img = target_p_limitations.insert_paragraph_before()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r_img = p_img.add_run()
            r_img.add_picture(img_filename, width=Inches(width_inch))

            p_cap = target_p_limitations.insert_paragraph_before()
            p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r_cap = p_cap.add_run(caption_text)
            r_cap.font.italic = True
            r_cap.font.size = Pt(10)

            # Dòng trắng cách đoạn
            target_p_limitations.insert_paragraph_before()

        # Phần giới thiệu giao diện
        add_p()
        add_p("Hệ sinh thái giao diện người dùng trực quan của chương trình:", bold=True, font_size=12)
        add_p("Nhằm mang lại trải nghiệm thực nghiệm trực quan và dễ tiếp cận cho người sử dụng, đề tài đã phát triển hoàn chỉnh cả 2 nền tảng giao diện: Web Application Dashboard tương tác đa tính năng và Desktop GUI Native chạy độc lập trên hệ điều hành Windows:")

        # --- PHẦN A: WEB DASHBOARD ---
        add_p("a) Giao diện Web Application Dashboard (HTML5, Tailwind CSS, Chart.js, KaTeX):", bold=True, font_size=11)
        add_p("Giao diện Web Dashboard được xây dựng theo phong cách hiện đại (Dark Theme), hỗ trợ hiển thị công thức toán học KaTeX thời gian thực, biểu đồ động Chart.js, cùng các tính năng phân loại trực tiếp, giải thích từ khóa ảnh hưởng (Explainability), so sánh đối chứng mô hình và quản lý nạp dữ liệu từ máy tính.")

        # Hình 3.1
        add_img(
            "screenshot_web_predict_spam.png",
            "Hình 3.1: Giao diện Web Dashboard – Chức năng phân loại trực tiếp thư rác (SPAM), hiển thị độ tin cậy 100.00% và trực quan hóa giải thích quyết định qua Log-Odds Ratio."
        )

        # Hình 3.2
        add_img(
            "screenshot_web_predict_ham.png",
            "Hình 3.2: Giao diện Web Dashboard – Chức năng phân loại thư thường (HAM) với độ tin cậy 100.00% và phân tích các từ khóa nghiêng về nhãn hợp lệ."
        )

        # Hình 3.3
        add_img(
            "screenshot_web_benchmark.png",
            "Hình 3.3: Giao diện Web Dashboard – Bảng so sánh đối chứng 1-1 giữa Custom Naïve Bayes và Scikit-Learn kèm biểu đồ cột và Ma trận nhầm lẫn trực quan."
        )

        # Hình 3.4
        add_img(
            "screenshot_web_dataset.png",
            "Hình 3.4: Giao diện Web Dashboard – Quản lý dữ liệu, phân tích khám phá (EDA), biểu đồ phân phối nhãn và tính năng nạp file tập dữ liệu từ Laptop."
        )

        # --- PHẦN B: DESKTOP GUI ---
        add_p("b) Giao diện ứng dụng Desktop GUI Native (Python Tkinter):", bold=True, font_size=11)
        add_p("Ứng dụng Desktop Tkinter cung cấp trải nghiệm gọn nhẹ, hoạt động độc lập không cần trình duyệt web. Người dùng có thể nhanh chóng thử nghiệm các mẫu email có sẵn, nhập văn bản tùy ý, mở hộp thoại chọn file tập dữ liệu trực tiếp từ Laptop và theo dõi chi tiết ma trận nhầm lẫn cùng bảng đối chứng hiệu năng.")

        # Hình 3.5
        add_img(
            "screenshot_gui_desktop.png",
            "Hình 3.5: Giao diện Desktop GUI (Tkinter native) – Cửa sổ phân loại email trực tiếp, các mẫu thử nhanh và bảng trọng số từ vựng Log-Odds."
        )

        # Hình 3.6
        add_img(
            "screenshot_gui_benchmark.png",
            "Hình 3.6: Giao diện Desktop GUI (Tkinter native) – Bảng đối chứng các chỉ số đánh giá (Treeview) và chi tiết Ma trận nhầm lẫn."
        )

        print("[+] Đã chèn toàn bộ ảnh giao diện vào '1. Đánh giá các kết quả đạt được' thành công.")

    # Lưu lại tài liệu
    doc.save(doc_path)
    print(f"[SUCCESS] Đã lưu thành công file {doc_path} với {len(doc.paragraphs)} đoạn văn bản và đầy đủ ảnh giao diện!")

if __name__ == "__main__":
    main()
