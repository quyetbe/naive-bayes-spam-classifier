"""
Script tạo file slide PowerPoint review_lần_2_TTNT.pptx hoàn chỉnh:
- Tỷ lệ 16:9 chuẩn thuyết trình hiện đại.
- Màu sắc chuyên nghiệp: Nền tối công nghệ (Dark Tech Theme), chữ trắng tương phản cao, dễ đọc.
- Bố cục 2 cột (Cột chữ tóm tắt gạch đầu dòng + Cột ảnh minh họa).
- Đầy đủ 12 slide tương ứng 8 mục yêu cầu trong báo cáo.
"""

import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

def build_presentation():
    prs = Presentation()
    # Tỷ lệ 16:9: Rộng 13.333 inches, Cao 7.5 inches
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    blank_layout = prs.slide_layouts[6] # Layout trống hoàn toàn để tùy biến

    # Bảng màu chủ đạo
    COLOR_BG = RGBColor(15, 23, 42)        # Slate 900
    COLOR_CARD = RGBColor(30, 41, 59)      # Slate 800
    COLOR_PRIMARY = RGBColor(99, 102, 241) # Indigo 500
    COLOR_ACCENT = RGBColor(56, 189, 248)  # Sky 400
    COLOR_TEXT = RGBColor(241, 245, 249)   # Slate 100
    COLOR_MUTED = RGBColor(148, 163, 184)  # Slate 400
    COLOR_EMERALD = RGBColor(52, 211, 153) # Emerald 400

    def add_base_slide(title_text, subtitle_text=""):
        slide = prs.slides.add_slide(blank_layout)
        
        # Nền slide
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
        bg.fill.solid()
        bg.fill.fore_color.rgb = COLOR_BG
        bg.line.fill.background()

        # Header bar
        header_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.4), Inches(11.7), Inches(0.9))
        tf = header_box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        
        p = tf.paragraphs[0]
        p.text = title_text
        p.font.name = "Segoe UI"
        p.font.size = Pt(24)
        p.font.bold = True
        p.font.color.rgb = COLOR_TEXT

        if subtitle_text:
            p2 = tf.add_paragraph()
            p2.text = subtitle_text
            p2.font.name = "Segoe UI"
            p2.font.size = Pt(12)
            p2.font.color.rgb = COLOR_ACCENT
            p2.font.bold = False

        # Footer
        footer_box = slide.shapes.add_textbox(Inches(0.8), Inches(7.0), Inches(11.7), Inches(0.4))
        tff = footer_box.text_frame
        tff.margin_left = tff.margin_top = tff.margin_right = tff.margin_bottom = 0
        pf = tff.paragraphs[0]
        pf.text = "Báo Cáo Review Lần 2 - BTL Trí Tuệ Nhân Tạo | SV: Nguyễn Mạnh Quyết | Multinomial Naïve Bayes"
        pf.font.name = "Segoe UI"
        pf.font.size = Pt(10)
        pf.font.color.rgb = COLOR_MUTED

        return slide

    # =========================================================================
    # SLIDE 1: TRANG TIÊU ĐỀ
    # =========================================================================
    slide1 = prs.slides.add_slide(blank_layout)
    bg1 = slide1.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg1.fill.solid()
    bg1.fill.fore_color.rgb = COLOR_BG
    bg1.line.fill.background()

    # Hộp tiêu đề chính giữa
    tbox1 = slide1.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(11.333), Inches(3.8))
    tf1 = tbox1.text_frame
    tf1.word_wrap = True
    
    p = tf1.paragraphs[0]
    p.text = "BÀI TẬP LỚN MÔN HỌC: TRÍ TUỆ NHÂN TẠO"
    p.alignment = PP_ALIGN.CENTER
    p.font.name = "Segoe UI"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = COLOR_PRIMARY

    p2 = tf1.add_paragraph()
    p2.text = "HỆ THỐNG PHÂN LOẠI THƯ RÁC (SPAM EMAIL CLASSIFIER)\nBẰNG THUẬT TOÁN MULTINOMIAL NAÏVE BAYES FROM SCRATCH"
    p2.alignment = PP_ALIGN.CENTER
    p2.font.name = "Segoe UI"
    p2.font.size = Pt(28)
    p2.font.bold = True
    p2.font.color.rgb = COLOR_TEXT
    p2.space_before = Pt(14)
    p2.space_after = Pt(14)

    p3 = tf1.add_paragraph()
    p3.text = "BÁO CÁO REVIEW LẦN 2: THUẬT TOÁN, ĐỐI CHỨNG SCIKIT-LEARN & SẢN PHẨM ỨNG DỤNG"
    p3.alignment = PP_ALIGN.CENTER
    p3.font.name = "Segoe UI"
    p3.font.size = Pt(14)
    p3.font.bold = True
    p3.font.color.rgb = COLOR_ACCENT

    p4 = tf1.add_paragraph()
    p4.text = "Sinh viên thực hiện: Nguyễn Mạnh Quyết | Chuyên ngành: Công nghệ Thông tin"
    p4.alignment = PP_ALIGN.CENTER
    p4.font.name = "Segoe UI"
    p4.font.size = Pt(13)
    p4.font.color.rgb = COLOR_MUTED
    p4.space_before = Pt(24)

    # =========================================================================
    # SLIDE 2: 1. PHÁT BIỂU BÀI TOÁN
    # =========================================================================
    s2 = add_base_slide("1. PHÁT BIỂU BÀI TOÁN", "Bối cảnh thực tiễn và định nghĩa hình thức học máy")
    
    # Card trái: Bối cảnh & Tác hại
    c1 = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.5), Inches(5.6), Inches(5.2))
    c1.fill.solid(); c1.fill.fore_color.rgb = COLOR_CARD; c1.line.color.rgb = COLOR_PRIMARY
    tf = c1.text_frame; tf.word_wrap = True; tf.margin_left = tf.margin_top = Inches(0.3)
    p = tf.paragraphs[0]; p.text = "BỐI CẢNH & TÍNH CẤP THIẾT"; p.font.bold = True; p.font.size = Pt(16); p.font.color.rgb = COLOR_ACCENT
    
    bullets1 = [
        "Thư rác (Spam Email/SMS) chiếm gần 50% tổng lưu lượng tin nhắn toàn cầu.",
        "Gây tắc nghẽn đường truyền, tiêu tốn hạ tầng lưu trữ và giảm năng suất.",
        "Tiềm ẩn rủi ro an ninh nghiêm trọng: Lừa đảo tài chính (Phishing), phát tán mã độc tống tiền (Ransomware), đánh cắp danh tính.",
        "Nhu cầu thực tiễn: Cần hệ thống lọc tự động, tốc độ xử lý mili-giây, độ chính xác cao và có khả năng giải thích quyết định."
    ]
    for b in bullets1:
        p = tf.add_paragraph(); p.text = "• " + b; p.font.size = Pt(13); p.font.color.rgb = COLOR_TEXT; p.space_before = Pt(10)

    # Card phải: Định nghĩa toán học
    c2 = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.8), Inches(1.5), Inches(5.7), Inches(5.2))
    c2.fill.solid(); c2.fill.fore_color.rgb = COLOR_CARD; c2.line.color.rgb = COLOR_EMERALD
    tf2 = c2.text_frame; tf2.word_wrap = True; tf2.margin_left = tf2.margin_top = Inches(0.3)
    p = tf2.paragraphs[0]; p.text = "ĐỊNH NGHĨA HỌC MÁY CỐT LÕI"; p.font.bold = True; p.font.size = Pt(16); p.font.color.rgb = COLOR_EMERALD

    bullets2 = [
        "Bài toán: Phân loại Văn bản Nhị phân có giám sát (Supervised Binary Text Classification).",
        "Ánh xạ quyết định: f: D -> Y với tập nhãn Y = {ham, spam}.",
        "Mục tiêu mô hình: Tìm nhãn tối ưu y* có xác suất hậu nghiệm P(y* | x) lớn nhất đối với văn bản x.",
        "Điểm nhấn học thuật: Tự lập trình toàn bộ thuật toán Multinomial Naïve Bayes và bộ vector hóa BoW từ đầu (From Scratch) bằng NumPy, đối chứng 1-1 với Scikit-learn."
    ]
    for b in bullets2:
        p = tf2.add_paragraph(); p.text = "• " + b; p.font.size = Pt(13); p.font.color.rgb = COLOR_TEXT; p.space_before = Pt(10)

    # =========================================================================
    # SLIDE 3: 2. XÁC ĐỊNH YÊU CẦU, INPUT & OUTPUT
    # =========================================================================
    s3 = add_base_slide("2. XÁC ĐỊNH YÊU CẦU, INPUT & OUTPUT", "Phạm vi tính năng và ranh giới kỹ thuật của hệ thống")
    
    # 3 cột thông tin
    col_w = Inches(3.64)
    gap = Inches(0.39)

    # Cột 1: Yêu cầu cốt lõi
    b1 = s3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.5), col_w, Inches(5.2))
    b1.fill.solid(); b1.fill.fore_color.rgb = COLOR_CARD; b1.line.color.rgb = COLOR_PRIMARY
    tf = b1.text_frame; tf.word_wrap = True; tf.margin_left = tf.margin_top = Inches(0.25)
    p = tf.paragraphs[0]; p.text = "YÊU CẦU HỆ THỐNG"; p.font.bold = True; p.font.size = Pt(15); p.font.color.rgb = COLOR_PRIMARY
    reqs = [
        "From Scratch: 100% tự lập trình thuật toán Naive Bayes bằng NumPy.",
        "Laplace Smoothing: alpha = 1.0 loại bỏ Zero-Frequency.",
        "Chống Underflow: Tính toán toàn bộ trong không gian Log-Likelihood.",
        "Chống Data Leakage: BoW chỉ fit trên Train, transform trên Test.",
        "Đối chứng Sklearn: Đạt tỷ lệ đồng thuận tuyệt đối 100%.",
        "Explainability: Giải thích từ khóa dựa trên Log-Odds Ratio."
    ]
    for r in reqs:
        p = tf.add_paragraph(); p.text = "✔ " + r; p.font.size = Pt(11.5); p.font.color.rgb = COLOR_TEXT; p.space_before = Pt(8)

    # Cột 2: Input
    b2 = s3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8) + col_w + gap, Inches(1.5), col_w, Inches(5.2))
    b2.fill.solid(); b2.fill.fore_color.rgb = COLOR_CARD; b2.line.color.rgb = COLOR_ACCENT
    tf = b2.text_frame; tf.word_wrap = True; tf.margin_left = tf.margin_top = Inches(0.25)
    p = tf.paragraphs[0]; p.text = "INPUT CỦA HỆ THỐNG"; p.font.bold = True; p.font.size = Pt(15); p.font.color.rgb = COLOR_ACCENT
    inputs = [
        "Văn bản Email / SMS thô nhập trực tiếp từ bàn phím.",
        "File tập dữ liệu từ Laptop: Hỗ trợ .csv, .tsv, .txt (SMS Spam Collection).",
        "Tự động nhận diện cấu trúc cột (v1/v2, label/text).",
        "Bộ mã ký tự đa dạng: Tự giải mã UTF-8, Latin-1, CP1252.",
        "Siêu tham số: Hệ số Laplace alpha và tỷ lệ chia tập kiểm tra test_size."
    ]
    for inp in inputs:
        p = tf.add_paragraph(); p.text = "📥 " + inp; p.font.size = Pt(11.5); p.font.color.rgb = COLOR_TEXT; p.space_before = Pt(8)

    # Cột 3: Output
    b3 = s3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8) + (col_w + gap)*2, Inches(1.5), col_w, Inches(5.2))
    b3.fill.solid(); b3.fill.fore_color.rgb = COLOR_CARD; b3.line.color.rgb = COLOR_EMERALD
    tf = b3.text_frame; tf.word_wrap = True; tf.margin_left = tf.margin_top = Inches(0.25)
    p = tf.paragraphs[0]; p.text = "OUTPUT CỦA HỆ THỐNG"; p.font.bold = True; p.font.size = Pt(15); p.font.color.rgb = COLOR_EMERALD
    outputs = [
        "Nhãn phân loại: SPAM (Thư rác) hoặc HAM (Thư hợp lệ).",
        "Xác suất tin cậy Softmax: P(Ham|x) & P(Spam|x) in [0, 1].",
        "Giải thích từ khóa: Xếp hạng các từ có trọng số Log-Odds cao nhất.",
        "Trực quan hóa: Tô màu từ khóa (Đỏ: Spam, Xanh: Ham).",
        "Bảng chỉ số đánh giá: Accuracy, Precision, Recall, F1 & Confusion Matrix."
    ]
    for out in outputs:
        p = tf.add_paragraph(); p.text = "📤 " + out; p.font.size = Pt(11.5); p.font.color.rgb = COLOR_TEXT; p.space_before = Pt(8)

    # =========================================================================
    # SLIDE 4: 3. SƠ ĐỒ KHỐI HỆ THỐNG
    # =========================================================================
    s4 = add_base_slide("3. SƠ ĐỒ KHỐI KIẾN TRÚC HỆ THỐNG", "Luồng xử lý dữ liệu và huấn luyện qua 6 khối chức năng")
    
    # Cột trái: Ảnh sơ đồ khối
    if os.path.exists("diagram_system_architecture.png"):
        s4.shapes.add_picture("diagram_system_architecture.png", Inches(0.8), Inches(1.45), width=Inches(7.2))

    # Cột phải: Thuyết minh các khối
    c_right = s4.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(8.2), Inches(1.45), Inches(4.3), Inches(5.3))
    c_right.fill.solid(); c_right.fill.fore_color.rgb = COLOR_CARD; c_right.line.color.rgb = COLOR_PRIMARY
    tf = c_right.text_frame; tf.word_wrap = True; tf.margin_left = tf.margin_top = Inches(0.25)
    p = tf.paragraphs[0]; p.text = "6 KHỐI XỬ LÝ TRONG PIPELINE"; p.font.bold = True; p.font.size = Pt(14); p.font.color.rgb = COLOR_ACCENT
    steps = [
        "1. Ingestion: Đọc dữ liệu mẫu hoặc chọn file từ laptop.",
        "2. Preprocessing: clean_text làm sạch regex, xóa số, dấu câu, lọc 128 từ dừng.",
        "3. BoW: CustomCountVectorizer tạo từ điển |V| = 316 từ vựng (chống rò rỉ dữ liệu).",
        "4. Training: CustomMultinomialNB huấn luyện song song Sklearn MultinomialNB.",
        "5. Evaluation: Đánh giá Confusion Matrix, kiểm định sai số = 0, giải thích Log-Odds.",
        "6. UI Delivery: Web Dashboard tương tác và Desktop GUI native."
    ]
    for st in steps:
        p = tf.add_paragraph(); p.text = st; p.font.size = Pt(11); p.font.color.rgb = COLOR_TEXT; p.space_before = Pt(6)

    # =========================================================================
    # SLIDE 5: 4. MÔ TẢ THUẬT TOÁN & CƠ SỞ TOÁN HỌC
    # =========================================================================
    s5 = add_base_slide("4. MÔ TẢ THUẬT TOÁN (MULTINOMIAL NAÏVE BAYES)", "Cơ sở toán học, làm mịn Laplace và giải quyết tràn số dưới")
    
    col_w = Inches(5.6)
    # Khối 1: Định lý Bayes & Laplace
    c1 = s5.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.5), col_w, Inches(5.2))
    c1.fill.solid(); c1.fill.fore_color.rgb = COLOR_CARD; c1.line.color.rgb = COLOR_PRIMARY
    tf = c1.text_frame; tf.word_wrap = True; tf.margin_left = tf.margin_top = Inches(0.25)
    p = tf.paragraphs[0]; p.text = "CƠ SỞ TOÁN HỌC & LÀM MỊN LAPLACE"; p.font.bold = True; p.font.size = Pt(15); p.font.color.rgb = COLOR_ACCENT
    t1 = [
        "Định lý Bayes: P(C_k | x) ~ P(C_k) * Product [P(w_i | C_k)]^x_i",
        "Prior Probability: log P(C_k) = log(N_k) - log(N)",
        "Vấn đề Zero-Frequency: Nếu một từ chưa từng gặp trong lớp C_k, P(w_i | C_k) = 0 sẽ triệt tiêu tích xác suất về 0.",
        "Laplace Smoothing (alpha = 1.0):\nP(w_i | C_k) = (N_{k,i} + alpha) / (Sum N_{k,j} + alpha * |V|)",
        "Tác dụng: Đảm bảo mọi từ vựng luôn có xác suất > 0, bảo toàn tổng xác suất phân phối."
    ]
    for it in t1:
        p = tf.add_paragraph(); p.text = "• " + it; p.font.size = Pt(12); p.font.color.rgb = COLOR_TEXT; p.space_before = Pt(8)

    # Khối 2: Không gian Log & Stable Softmax
    c2 = s5.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.8), Inches(1.5), Inches(5.7), Inches(5.2))
    c2.fill.solid(); c2.fill.fore_color.rgb = COLOR_CARD; c2.line.color.rgb = COLOR_EMERALD
    tf = c2.text_frame; tf.word_wrap = True; tf.margin_left = tf.margin_top = Inches(0.25)
    p = tf.paragraphs[0]; p.text = "ỔN ĐỊNH SỐ HỌC & SUY LUẬN"; p.font.bold = True; p.font.size = Pt(15); p.font.color.rgb = COLOR_EMERALD
    t2 = [
        "Vấn đề Underflow: Nhân hàng trăm xác suất nhỏ (0 < P << 1) sẽ tràn số dưới về 0 trong chuẩn số thực máy tính 64-bit.",
        "Không gian Log-Likelihood:\nlog P(C_k | x) ~ log P(C_k) + Sum x_i * log P(w_i | C_k)",
        "Vector hóa ma trận NumPy: z = X @ W^T + b\n(Tối ưu hóa tốc độ tính toán gấp hàng chục lần).",
        "ArgMax Decision: y* = argmax_k (z_k)",
        "Stable Softmax (Log-Sum-Exp Trick):\nP(C_k | x) = exp(z_k - max(z)) / Sum exp(z_m - max(z))\n(Tránh hoàn toàn lỗi Overflow khi lũy thừa số lớn).",
        "XAI Log-Odds: Log-Odds(w) = log P(w|Spam) - log P(w|Ham)"
    ]
    for it in t2:
        p = tf.add_paragraph(); p.text = "• " + it; p.font.size = Pt(12); p.font.color.rgb = COLOR_TEXT; p.space_before = Pt(7)

    # =============================================================
    # SLIDE 6: 5. MÔ TẢ TẬP DỮ LIỆU (DATASET & EDA)
    # =============================================================
    s6 = add_base_slide("5. MÔ TẢ TẬP DỮ LIỆU (DATASET & EDA)", "Thống kê mô tả và khả năng mở rộng nạp file từ máy tính")
    
    # Cột trái: Bảng số liệu
    left_w = Inches(6.0)
    c_ds = s6.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.5), left_w, Inches(5.2))
    c_ds.fill.solid(); c_ds.fill.fore_color.rgb = COLOR_CARD; c_ds.line.color.rgb = COLOR_PRIMARY
    tf = c_ds.text_frame; tf.word_wrap = True; tf.margin_left = tf.margin_top = Inches(0.25)
    p = tf.paragraphs[0]; p.text = "THỐNG KÊ KHÁM PHÁ DỮ LIỆU (EDA)"; p.font.bold = True; p.font.size = Pt(15); p.font.color.rgb = COLOR_ACCENT

    eda_items = [
        "Tổng số mẫu chuẩn: 60 email/SMS thực tế.",
        "Tỷ lệ phân phối nhãn: 30 Ham (50%) / 30 Spam (50%) -> Cân bằng hoàn hảo.",
        "Tập huấn luyện (Train 80%): 48 mẫu (24 Ham / 24 Spam).",
        "Tập kiểm tra (Test 20%): 12 mẫu (6 Ham / 6 Spam).",
        "Kích thước từ điển từ vựng: |V| = 316 từ vựng độc nhất.",
        "Độ dài ký tự trung bình: Ham = 65.2 ký tự | Spam = 94.8 ký tự.",
        "Số từ trung bình mỗi mẫu: Ham = 12.1 từ | Spam = 16.4 từ.",
        "Nhận xét: Thư rác dài hơn do chứa nhiều từ ngữ kích thích, liên hệ và link URL."
    ]
    for it in eda_items:
        p = tf.add_paragraph(); p.text = "📊 " + it; p.font.size = Pt(12); p.font.color.rgb = COLOR_TEXT; p.space_before = Pt(6)

    # Cột phải: Nạp file từ Laptop
    if os.path.exists("screenshot_web_dataset.png"):
        s6.shapes.add_picture("screenshot_web_dataset.png", Inches(7.1), Inches(1.5), width=Inches(5.4))

    # =============================================================
    # SLIDE 7: 6A. CÀI ĐẶT MÃ NGUỒN - THUẬT TOÁN LÕI & BoW
    # =============================================================
    s7 = add_base_slide("6A. CÀI ĐẶT MÃ NGUỒN (CODE SCREENSHOTS - THUẬT TOÁN LÕI)", "Ảnh chụp màn hình lớp CustomMultinomialNB và CustomCountVectorizer")
    
    if os.path.exists("screenshot_code_custom_nb.png"):
        s7.shapes.add_picture("screenshot_code_custom_nb.png", Inches(0.8), Inches(1.5), width=Inches(5.7))

    if os.path.exists("screenshot_code_vectorizer.png"):
        s7.shapes.add_picture("screenshot_code_vectorizer.png", Inches(6.8), Inches(1.5), width=Inches(5.7))

    # =============================================================
    # SLIDE 8: 6B. CÀI ĐẶT MÃ NGUỒN - TIỀN XỬ LÝ & XAI
    # =============================================================
    s8 = add_base_slide("6B. CÀI ĐẶT MÃ NGUỒN (TIỀN XỬ LÝ & EXPLAINABILITY XAI)", "Ảnh chụp màn hình hàm clean_text và hàm predict_single trích xuất Log-Odds")
    
    if os.path.exists("screenshot_code_clean_text.png"):
        s8.shapes.add_picture("screenshot_code_clean_text.png", Inches(0.8), Inches(1.5), width=Inches(5.7))

    if os.path.exists("screenshot_code_explainability.png"):
        s8.shapes.add_picture("screenshot_code_explainability.png", Inches(6.8), Inches(1.5), width=Inches(5.7))

    # =============================================================
    # SLIDE 9: 6C. GIAO DIỆN ỨNG DỤNG THỰC TẾ
    # =============================================================
    s9 = add_base_slide("6C. GIAO DIỆN ỨNG DỤNG THỰC TẾ (WEB & DESKTOP GUI)", "Trải nghiệm trực quan phân loại email, giải thích từ khóa và nạp dữ liệu từ máy tính")
    
    if os.path.exists("screenshot_web_predict_spam.png"):
        s9.shapes.add_picture("screenshot_web_predict_spam.png", Inches(0.8), Inches(1.5), width=Inches(5.7))

    if os.path.exists("screenshot_gui_desktop.png"):
        s9.shapes.add_picture("screenshot_gui_desktop.png", Inches(6.8), Inches(1.5), width=Inches(5.7))

    # =============================================================
    # SLIDE 10: 7. ĐÁNH GIÁ KẾT QUẢ & ĐỐI CHỨNG SCIKIT-LEARN
    # =============================================================
    s10 = add_base_slide("7. ĐÁNH GIÁ KẾT QUẢ & ĐỐI CHỨNG 1-1 VỚI SCIKIT-LEARN", "Kết quả thực nghiệm trên tập kiểm tra độc lập chứng minh độ chính xác tuyệt đối")
    
    # Cột trái: Ảnh biểu đồ đối chứng & Ma trận nhầm lẫn
    if os.path.exists("screenshot_web_benchmark.png"):
        s10.shapes.add_picture("screenshot_web_benchmark.png", Inches(0.8), Inches(1.5), width=Inches(6.2))

    # Cột phải: Bảng số liệu đối chứng
    c_eval = s10.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7.3), Inches(1.5), Inches(5.2), Inches(5.2))
    c_eval.fill.solid(); c_eval.fill.fore_color.rgb = COLOR_CARD; c_eval.line.color.rgb = COLOR_EMERALD
    tf = c_eval.text_frame; tf.word_wrap = True; tf.margin_left = tf.margin_top = Inches(0.25)
    p = tf.paragraphs[0]; p.text = "BẢNG ĐỐI CHỨNG HIỆU NĂNG 1-1"; p.font.bold = True; p.font.size = Pt(14); p.font.color.rgb = COLOR_EMERALD

    metrics = [
        "Accuracy (Chính xác toàn cục): 91.67% vs 91.67% (Khớp 100%)",
        "Precision (Độ chuẩn xác - Spam): 85.71% vs 85.71% (Khớp 100%)",
        "Recall (Độ nhạy - Spam): 100.00% vs 100.00% (Khớp 100%)",
        "F1-Score (Trung bình điều hòa): 92.31% vs 92.31% (Khớp 100%)",
        "Tỷ lệ đồng thuận dự đoán: 100.00% (Tuyệt đối 12/12 mẫu)",
        "Sai số Log Prior: 0.00e+00 (Khớp tuyệt đối)",
        "Sai số Log Likelihood: 0.00e+00 (Sai số < 1e-15)",
        "Ma trận nhầm lẫn: TN = 5, FP = 1, FN = 0, TP = 6\n-> Bắt đúng 100% thư rác, không bỏ sót bất kỳ mẫu nào!"
    ]
    for m in metrics:
        p = tf.add_paragraph(); p.text = "✔ " + m; p.font.size = Pt(11); p.font.color.rgb = COLOR_TEXT; p.space_before = Pt(5)

    # =============================================================
    # SLIDE 11: 8. HƯỚNG PHÁT TRIỂN & NÂNG CẤP
    # =============================================================
    s11 = add_base_slide("8. HƯỚNG PHÁT TRIỂN & NÂNG CẤP HỆ THỐNG", "Các hướng nghiên cứu mở rộng trong giai đoạn tiếp theo")
    
    col_w = Inches(5.6)
    # Khối 1: Nâng cấp NLP
    c1 = s11.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.5), col_w, Inches(5.2))
    c1.fill.solid(); c1.fill.fore_color.rgb = COLOR_CARD; c1.line.color.rgb = COLOR_PRIMARY
    tf = c1.text_frame; tf.word_wrap = True; tf.margin_left = tf.margin_top = Inches(0.25)
    p = tf.paragraphs[0]; p.text = "CẢI TIẾN TRÍCH XUẤT ĐẶC TRƯNG & NLP"; p.font.bold = True; p.font.size = Pt(15); p.font.color.rgb = COLOR_ACCENT
    d1 = [
        "Chuyển từ Bag-of-Words sang TF-IDF: Đo lường mức độ quan trọng đặc thù của từ vựng đối với tài liệu, giảm ảnh hưởng của các từ phổ biến.",
        "Bổ sung N-grams (Bi-grams, Tri-grams): Nhận diện cụm từ đặc trưng như 'cash prize', 'gift card', 'click here' thay vì chỉ xét từ đơn lẻ.",
        "Chuẩn hóa hình thái học (Stemming / Lemmatization): Dùng PorterStemmer đưa biến thể 'winning', 'winner', 'won' về từ gốc 'win'.",
        "Mở rộng hỗ trợ tiếng Việt: Tích hợp bộ tách từ chuyên dụng PyVi hoặc Underthesea để phân loại thư rác tiếng Việt."
    ]
    for it in d1:
        p = tf.add_paragraph(); p.text = "🚀 " + it; p.font.size = Pt(12); p.font.color.rgb = COLOR_TEXT; p.space_before = Pt(10)

    # Khối 2: Học sâu & Ứng dụng thực tế
    c2 = s11.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.8), Inches(1.5), Inches(5.7), Inches(5.2))
    c2.fill.solid(); c2.fill.fore_color.rgb = COLOR_CARD; c2.line.color.rgb = COLOR_EMERALD
    tf = c2.text_frame; tf.word_wrap = True; tf.margin_left = tf.margin_top = Inches(0.25)
    p = tf.paragraphs[0]; p.text = "MÔ HÌNH HỌC SÂU & TRIỂN KHAI THỰC TẾ"; p.font.bold = True; p.font.size = Pt(15); p.font.color.rgb = COLOR_EMERALD
    d2 = [
        "Mô hình Học sâu (Deep Learning): Thử nghiệm Recurrent Neural Networks (Bi-LSTM / GRU) để nắm bắt quan hệ ngữ cảnh phụ thuộc xa trong văn bản dài.",
        "Fine-tuning Transformers (BERT / RoBERTa): Sử dụng mô hình ngôn ngữ lớn tiền huấn luyện để xử lý các email phishing tinh vi có đảo ngữ.",
        "Tích hợp API thực tế: Đóng gói thành Docker Container, xây dựng plugin lọc thư rác trực tiếp cho các dịch vụ email như Gmail API hoặc Outlook Add-in.",
        "Cơ chế Học thích nghi (Online Learning): Cập nhật trọng số theo thời gian thực khi người dùng gắn cờ thư rác mới."
    ]
    for it in d2:
        p = tf.add_paragraph(); p.text = "🌟 " + it; p.font.size = Pt(12); p.font.color.rgb = COLOR_TEXT; p.space_before = Pt(10)

    # =============================================================
    # SLIDE 12: KẾT LUẬN & HỎI ĐÁP (Q&A)
    # =============================================================
    s12 = prs.slides.add_slide(blank_layout)
    bg12 = s12.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg12.fill.solid(); bg12.fill.fore_color.rgb = COLOR_BG; bg12.line.fill.background()

    tbox12 = s12.shapes.add_textbox(Inches(1.5), Inches(1.8), Inches(10.333), Inches(3.8))
    tf12 = tbox12.text_frame; tf12.word_wrap = True
    
    p = tf12.paragraphs[0]
    p.text = "TỔNG KẾT REVIEW LẦN 2"
    p.alignment = PP_ALIGN.CENTER
    p.font.name = "Segoe UI"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = COLOR_PRIMARY

    p2 = tf12.add_paragraph()
    p2.text = "HOÀN THÀNH XUẤT SẮC CÁC MỤC TIÊU ĐỀ RA\nTHUẬT TOÁN CHUẨN XÁC • ĐỐI CHỨNG 100% • ỨNG DỤNG HOÀN THIỆN"
    p2.alignment = PP_ALIGN.CENTER
    p2.font.name = "Segoe UI"
    p2.font.size = Pt(24)
    p2.font.bold = True
    p2.font.color.rgb = COLOR_TEXT
    p2.space_before = Pt(14)
    p2.space_after = Pt(20)

    p3 = tf12.add_paragraph()
    p3.text = "CẢM ƠN QUÝ THẦY CÔ VÀ CÁC BẠN ĐÃ LẮNG NGHE!\nQ & A - HỎI VÀ ĐÁP"
    p3.alignment = PP_ALIGN.CENTER
    p3.font.name = "Segoe UI"
    p3.font.size = Pt(20)
    p3.font.bold = True
    p3.font.color.rgb = COLOR_ACCENT

    prs.save("review_lần_2_TTNT.pptx")
    print("[SUCCESS] Đã tạo thành công file PowerPoint: review_lần_2_TTNT.pptx")

if __name__ == "__main__":
    build_presentation()
