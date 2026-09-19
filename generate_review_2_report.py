"""
Tạo tài liệu Báo cáo Review lần 2 môn Trí tuệ Nhân tạo:
Tệp đầu ra:
1. review_lần_2_TTNT.docx (Tài liệu Word chuẩn học thuật với ảnh sơ đồ, ảnh code và ảnh giao diện)
2. review_lần_2_TTNT.md (Tài liệu Markdown chuẩn đầy đủ)
"""

import os
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

def set_cell_background(cell, color_hex):
    """Đặt màu nền cho ô trong bảng."""
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    """Đặt padding cho ô."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(f'<w:tcMar {nsdecls("w")}><w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/><w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tcMar>')
    tcPr.append(tcMar)

def create_review_docx():
    doc = docx.Document()

    # Thiết lập lề trang A4 chuẩn (1 inch = 2.54 cm)
    sections = doc.sections
    for s in sections:
        s.top_margin = Inches(1.0)
        s.bottom_margin = Inches(1.0)
        s.left_margin = Inches(1.0)
        s.right_margin = Inches(1.0)

    # Đổi font mặc định Normal sang Times New Roman
    style_normal = doc.styles['Normal']
    style_normal.font.name = 'Times New Roman'
    style_normal.font.size = Pt(12)
    style_normal.font.color.rgb = RGBColor(30, 41, 59) # Slate 800

    def add_title(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(text)
        run.bold = True
        run.font.size = Pt(18)
        run.font.color.rgb = RGBColor(15, 23, 42)
        return p

    def add_subtitle(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(16)
        run = p.add_run(text)
        run.bold = True
        run.font.size = Pt(13)
        run.font.color.rgb = RGBColor(79, 70, 229) # Indigo 600
        return p

    def add_meta(label, val):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3)
        r1 = p.add_run(f"• {label}: ")
        r1.bold = True
        r2 = p.add_run(val)
        return p

    def add_h1(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(16)
        p.paragraph_format.space_after = Pt(6)
        run = p.add_run(text)
        run.bold = True
        run.font.size = Pt(14)
        run.font.color.rgb = RGBColor(30, 58, 138) # Blue 900
        return p

    def add_h2(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(text)
        run.bold = True
        run.font.size = Pt(12.5)
        run.font.color.rgb = RGBColor(37, 99, 235) # Blue 600
        return p

    def add_p(text, bold=False, italic=False):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.line_spacing = 1.15
        run = p.add_run(text)
        run.bold = bold
        run.italic = italic
        run.font.size = Pt(12)
        return p

    def add_bullet(text, bold_prefix=""):
        p = doc.add_paragraph(style='List Bullet')
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.15
        if bold_prefix:
            r1 = p.add_run(bold_prefix + " ")
            r1.bold = True
        r2 = p.add_run(text)
        return p

    def add_image_with_caption(img_path, caption):
        if not os.path.exists(img_path):
            print(f"[!] Warning: {img_path} not found")
            return
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(8)
        p_img.paragraph_format.space_after = Pt(4)
        r_img = p_img.add_run()
        r_img.add_picture(img_path, width=Inches(5.8))

        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.paragraph_format.space_before = Pt(0)
        p_cap.paragraph_format.space_after = Pt(12)
        r_cap = p_cap.add_run(caption)
        r_cap.font.size = Pt(10.5)
        r_cap.font.italic = True
        r_cap.font.color.rgb = RGBColor(71, 85, 105)

    # -------------------------------------------------------------
    # TRANG TIÊU ĐỀ & THÔNG TIN
    # -------------------------------------------------------------
    add_title("BÁO CÁO REVIEW LẦN 2 - BÀI TẬP LỚN MÔN TRÍ TUỆ NHÂN TẠO")
    add_subtitle("ĐỀ TÀI: XÂY DỰNG HỆ THỐNG PHÂN LOẠI THƯ RÁC BẰNG THUẬT TOÁN MULTINOMIAL NAÏVE BAYES (FROM SCRATCH) VÀ ĐỐI CHỨNG VỚI SCIKIT-LEARN")

    add_meta("Môn học", "Trí tuệ Nhân tạo (Artificial Intelligence)")
    add_meta("Sinh viên thực hiện", "Nguyễn Mạnh Quyết")
    add_meta("Lớp / Chuyên ngành", "Công nghệ Thông tin / Trí tuệ Nhân tạo")
    add_meta("Giai đoạn báo cáo", "Review Lần 2 - Hoàn thiện Thuật toán, Đánh giá Thực nghiệm & Xây dựng Ứng dụng")
    add_p("")

    # =============================================================
    # 1. PHÁT BIỂU BÀI TOÁN
    # =============================================================
    add_h1("1. Phát biểu bài toán")
    add_p("Trong bối cảnh bùng nổ truyền thông số, thư điện tử (Email) và tin nhắn (SMS) là kênh liên lạc thiết yếu trong công việc và đời sống. Tuy nhiên, vấn nạn thư rác (Spam Messages) chiếm tới gần 50% tổng lưu lượng tin nhắn toàn cầu, gây lãng phí dung lượng lưu trữ, tiêu tốn băng thông mạng và tiềm ẩn nguy cơ bảo mật nghiêm trọng như tấn công lừa đảo (Phishing), phát tán mã độc (Malware) và đánh cắp thông tin tài khoản ngân hàng.")
    add_p("Dưới góc độ Trí tuệ Nhân tạo, bài toán phân loại thư rác được định nghĩa là một bài toán Phân loại Văn bản Nhị phân có giám sát (Supervised Binary Text Classification).")
    add_p("Về mặt hình thức toán học, bài toán được mô tả như sau:")
    add_p("Cho tập dữ liệu huấn luyện D gồm N mẫu văn bản: D = {(d_1, y_1), (d_2, y_2), ..., (d_N, y_N)}, trong đó mỗi văn bản d_i là một chuỗi ký tự tự nhiên và y_i thuộc tập nhãn nhị phân Y = {ham, spam} (với ham là thư hợp lệ, spam là thư rác). Mục tiêu là xây dựng một hàm quyết định f: D -> Y sao cho với một văn bản email mới chưa từng thấy d*, hệ thống có thể dự đoán chính xác nhãn y* = f(d*) với độ chính xác và độ tin cậy cao nhất.")
    add_p("Điểm nhấn học thuật của đề tài: Toàn bộ thuật toán Multinomial Naïve Bayes (CustomMultinomialNB) và bộ vector hóa Túi từ Bag-of-Words (CustomCountVectorizer) được lập trình từ đầu (From Scratch) bằng thư viện toán ma trận NumPy, giải quyết các thách thức toán học thực tế và so sánh đối chứng 1-1 với thư viện chuẩn công nghiệp Scikit-learn.")

    # =============================================================
    # 2. XÁC ĐỊNH YÊU CẦU, INPUT, OUTPUT
    # =============================================================
    add_h1("2. Xác định yêu cầu, Input, Output của hệ thống")
    add_h2("2.1. Yêu cầu của hệ thống (System Requirements)")
    add_bullet("Cài đặt thuật toán Multinomial Naïve Bayes hoàn toàn từ đầu bằng NumPy, không gọi hàm phân loại có sẵn của thư viện bên ngoài.", "Yêu cầu thuật toán core:")
    add_bullet("Áp dụng kỹ thuật làm mịn Laplace (alpha = 1.0) nhằm xử lý triệt để bài toán tần suất bằng 0 (Zero-Frequency Problem).", "Làm mịn xác suất:")
    add_bullet("Tính toán 100% trong không gian Log-Likelihood (Sigma log P) để chống tràn số dưới (Arithmetic Underflow). Sử dụng Log-Sum-Exp Trick để tính xác suất hậu nghiệm an toàn.", "Ổn định số học:")
    add_bullet("Thiết kế bộ vector hóa Bag-of-Words chỉ fit trên tập Train, transform độc lập trên tập Test, tự động bỏ qua từ vựng mới OOV (Out-Of-Vocabulary) nhằm chống rò rỉ dữ liệu.", "Chống rò rỉ dữ liệu (Data Leakage):")
    add_bullet("Thực nghiệm đối chứng 1-1 với Scikit-learn trên cùng một tập kiểm tra độc lập; đảm bảo sai số log-likelihood < 1e-7 và tỷ lệ đồng thuận đạt 100%.", "Đối chứng khoa học:")
    add_bullet("Cung cấp năng lực giải thích mô hình (Explainability - XAI) thông qua trọng số Log-Odds Ratio của từng từ khóa.", "Giải thích quyết định:")
    add_bullet("Hỗ trợ người dùng chọn file tập dữ liệu (.csv, .tsv, .txt) từ máy tính (Laptop) để huấn luyện lại mô hình theo nhu cầu thực tế.", "Khả năng mở rộng dữ liệu:")
    add_bullet("Phát triển 2 giao diện hoàn chỉnh: Web Dashboard (HTML5/Tailwind/Chart.js/KaTeX) và Desktop GUI (Tkinter native).", "Giao diện ứng dụng:")

    add_h2("2.2. Xác định Input và Output của hệ thống")
    add_p("• INPUT CỦA HỆ THỐNG:", bold=True)
    add_bullet("Chuỗi văn bản thô (Raw text string) của email hoặc tin nhắn SMS được người dùng nhập/dán trực tiếp vào giao diện.", "Đầu vào suy luận đơn lẻ:")
    add_bullet("File tập dữ liệu dạng .csv, .tsv hoặc .txt (Tab-separated UCI format) chứa các cột nhãn (v1/label/Category) và nội dung tin nhắn (v2/text/Message) được nạp từ máy tính người dùng.", "Đầu vào huấn luyện tập dữ liệu:")
    add_bullet("Hệ số làm mịn Laplace alpha (mặc định 1.0) và tỷ lệ phân chia tập kiểm tra test_size (mặc định 20%).", "Đầu vào siêu tham số (Hyperparameters):")

    add_p("• OUTPUT CỦA HỆ THỐNG:", bold=True)
    add_bullet("Nhãn phân loại dự đoán: 'SPAM' (Thư rác/Lừa đảo) hoặc 'HAM' (Thư thường hợp lệ).", "Kết quả phân loại (Class Label):")
    add_bullet("Phân phối xác suất hậu nghiệm chuẩn hóa P(Ham|x) và P(Spam|x) thuộc [0, 1] cùng mức độ tin cậy (Confidence score).", "Xác suất tin cậy (Posterior Proba):")
    add_bullet("Danh sách các từ khóa có ảnh hưởng lớn nhất được xếp hạng theo trọng số Log-Odds Ratio, cùng trực quan hóa tô màu từ khóa theo chiều hướng tác động (Xanh: Kéo về Ham, Đỏ: Kéo về Spam).", "Giải thích quyết định (Explainability):")
    add_bullet("Bảng so sánh đối chứng 1-1 giữa Custom Naïve Bayes và Scikit-Learn: Accuracy, Precision, Recall, F1-Score, Tỷ lệ đồng thuận và Ma trận nhầm lẫn (Confusion Matrix).", "Chỉ số đánh giá mô hình:")

    # =============================================================
    # 3. SƠ ĐỒ KHỐI HỆ THỐNG
    # =============================================================
    add_h1("3. Sơ đồ khối hệ thống")
    add_p("Hệ thống được thiết kế theo một quy trình xử lý ngôn ngữ tự nhiên (NLP Pipeline) khép kín, tối ưu hóa và chống rò rỉ dữ liệu giữa các pha huấn luyện và kiểm thử. Dưới đây là sơ đồ khối kiến trúc toàn diện của hệ thống:")

    add_image_with_caption(
        "diagram_system_architecture.png",
        "Hình 1: Sơ đồ khối kiến trúc hệ thống Phân loại Email Spam (Multinomial Naïve Bayes Pipeline)."
    )

    add_p("Quy trình xử lý tuần tự qua 6 khối chính:")
    add_bullet("Khối tiếp nhận dữ liệu (Data Ingestion): Tiếp nhận tập dữ liệu mẫu tích hợp hoặc duyệt file từ máy tính (CSV/TSV/TXT).", "1.")
    add_bullet("Khối Tiền xử lý văn bản (clean_text): Chuẩn hóa chữ thường, regex loại bỏ URL/email/số, xóa dấu câu và lọc bỏ 128 từ dừng (stopwords) tiếng Anh.", "2.")
    add_bullet("Khối Phân chia & Vector hóa (BoW): Phân chia phân tầng Stratified Split (80/20). CustomCountVectorizer chỉ fit trên Train để tạo từ điển |V|, sau đó transform sang ma trận tần suất từ.", "3.")
    add_bullet("Khối Huấn luyện mô hình (Training Pipeline): CustomMultinomialNB tính Prior và Likelihood với Laplace smoothing 100% trong không gian Log-Likelihood; Scikit-Learn MultinomialNB được huấn luyện song song để đối chứng.", "4.")
    add_bullet("Khối Đánh giá & Suy luận (Evaluation & Inference): Đánh giá ma trận nhầm lẫn, tính Accuracy, Precision, Recall, F1; hàm predict_single trích xuất trọng số Log-Odds phục vụ giải thích.", "5.")
    add_bullet("Khối Giao diện người dùng: Cung cấp cả Web Dashboard tương tác và Desktop GUI Tkinter native.", "6.")

    # =============================================================
    # 4. MÔ TẢ THUẬT TOÁN
    # =============================================================
    add_h1("4. Mô tả thuật toán (Ý tưởng, thuật toán, cơ sở toán học)")
    add_h2("4.1. Ý tưởng thuật toán")
    add_p("Thuật toán Naïve Bayes dựa trên việc ứng dụng Định lý Bayes trong lý thuyết xác suất thống kê kết hợp với giả định 'ngây thơ' (Naïve assumption): Các từ vựng xuất hiện độc lập với nhau khi biết trước nhãn lớp của tài liệu. Mặc dù trong ngôn ngữ tự nhiên các từ luôn có mối quan hệ ngữ pháp và ngữ cảnh, giả định độc lập này giúp giảm độ phức tạp tính toán từ hàm số mũ xuống tuyến tính mà vẫn đem lại hiệu quả phân loại xuất sắc trên thực tế.")

    add_h2("4.2. Cơ sở toán học chi tiết")
    add_p("1. Định lý Bayes tổng quát:")
    add_p("Xác suất hậu nghiệm của văn bản x = (x_1, x_2, ..., x_|V|) thuộc lớp C_k in {ham, spam}:")
    add_p("P(C_k | x) = [ P(C_k) * P(x | C_k) ] / P(x) proportional to P(C_k) * P(x | C_k)")
    add_p("Trong đó P(C_k) là xác suất tiên nghiệm (Prior), P(x | C_k) là xác suất có điều kiện (Likelihood).")

    add_p("2. Giả định độc lập Naïve Bayes:")
    add_p("P(x | C_k) = Product_{i=1}^{|V|} [ P(w_i | C_k) ]^{x_i}")

    add_p("3. Xác suất tiên nghiệm (Prior Probability):")
    add_p("P(C_k) = N_k / N  ==>  log P(C_k) = log(N_k) - log(N)")
    add_p("Với N_k là số lượng email thuộc lớp C_k, N là tổng số lượng email tập Train.")

    add_p("4. Kỹ thuật làm mịn Laplace Smoothing (Giải quyết Zero-Frequency):")
    add_p("Nếu một từ w_i chưa từng xuất hiện trong lớp C_k ở tập Train, P(w_i | C_k) = 0 sẽ làm triệt tiêu toàn bộ tích xác suất về 0. Để giải quyết, thuật toán áp dụng Laplace Smoothing (alpha = 1.0):")
    add_p("P(w_i | C_k) = ( N_{k, i} + alpha ) / ( Sum_{j=1}^{|V|} N_{k, j} + alpha * |V| )")
    add_p("Với N_{k, i} là số lần từ w_i xuất hiện trong lớp C_k, |V| là kích thước từ điển từ vựng học được từ tập Train.")

    add_p("5. Tính toán trong không gian Log-Likelihood (Giải quyết Arithmetic Underflow):")
    add_p("Vì xác suất của mỗi từ là một số rất nhỏ (0 < P << 1), khi nhân hàng trăm xác suất nhỏ, tích số sẽ tiến về 0 và gây ra lỗi tràn số dưới (Arithmetic Underflow) trên máy tính. Để loại bỏ hoàn toàn lỗi này, thuật toán chuyển sang tính toán trong không gian Logarit:")
    add_p("log P(C_k | x) proportional to log P(C_k) + Sum_{i=1}^{|V|} x_i * log P(w_i | C_k)")
    add_p("Biểu diễn dưới dạng đại số ma trận tối ưu trên NumPy:")
    add_p("z = X @ W^T + b")
    add_p("Trong đó X là ma trận đếm từ (N x |V|), W là ma trận feature_log_prob_ (2 x |V|), b là vector class_log_prior_ (2).")
    add_p("Quy tắc ra quyết định (ArgMax Decision Rule): y* = argmax_{k} z_k.")

    add_p("6. Chuẩn hóa xác suất bằng Log-Sum-Exp Trick (Stable Softmax):")
    add_p("Để tính toán xác suất hậu nghiệm P(C_k | x) in [0, 1] mà không bị tràn số mũ (Overflow) khi tính exp(z_k):")
    add_p("P(C_k | x) = exp(z_k - max(z)) / Sum_{m} exp(z_m - max(z))")

    add_p("7. Trích xuất giải thích quyết định qua Log-Odds Ratio:")
    add_p("Log-Odds(w_i) = log P(w_i | Spam) - log P(w_i | Ham) = log [ P(w_i | Spam) / P(w_i | Ham) ]")
    add_p("Nếu Log-Odds > 0: Từ vựng nghiêng về SPAM; Nếu Log-Odds < 0: Từ vựng nghiêng về HAM.")

    # =============================================================
    # 5. MÔ TẢ DỮ LIỆU (DATASET)
    # =============================================================
    add_h1("5. Mô tả dữ liệu (Dataset)")
    add_h2("5.1. Bộ dữ liệu mẫu chuẩn (Built-in Benchmark Dataset)")
    add_p("Hệ thống tích hợp sẵn bộ dữ liệu chuẩn gồm 60 email/SMS thực tế, được phân bổ cân bằng tuyệt đối nhằm phục vụ huấn luyện và kiểm định chất lượng mô hình:")

    # Tạo bảng mô tả Dataset
    table_ds = doc.add_table(rows=7, cols=4)
    table_ds.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers = ["Thuộc tính thống kê", "Toàn bộ dữ liệu", "Lớp HAM (Thư thường)", "Lớp SPAM (Thư rác)"]
    for j, h in enumerate(headers):
        cell = table_ds.cell(0, j)
        cell.text = h
        set_cell_background(cell, "1e3a8a")
        set_cell_margins(cell, 120, 120, 150, 150)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.runs[0].font.bold = True
        p.runs[0].font.color.rgb = RGBColor(255, 255, 255)
        p.runs[0].font.size = Pt(10.5)

    data_rows = [
        ["Tổng số mẫu (Samples)", "60 mẫu (100%)", "30 mẫu (50.0%)", "30 mẫu (50.0%)"],
        ["Số mẫu huấn luyện (Train 80%)", "48 mẫu", "24 mẫu", "24 mẫu"],
        ["Số mẫu kiểm tra (Test 20%)", "12 mẫu", "6 mẫu", "6 mẫu"],
        ["Độ dài ký tự trung bình", "80.0 ký tự", "65.2 ký tự", "94.8 ký tự"],
        ["Số từ trung bình mỗi mẫu", "14.2 từ", "12.1 từ", "16.4 từ"],
        ["Kích thước từ điển (|V|)", "316 từ vựng", "-", "-"]
    ]
    for i, row in enumerate(data_rows, start=1):
        for j, val in enumerate(row):
            cell = table_ds.cell(i, j)
            cell.text = val
            set_cell_margins(cell, 80, 80, 120, 120)
            if i % 2 == 0:
                set_cell_background(cell, "f8fafc")
            p = cell.paragraphs[0]
            p.runs[0].font.size = Pt(10.5)
            if j == 0:
                p.runs[0].font.bold = True
            if j > 0:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    add_p("")
    add_p("Nhận xét từ dữ liệu: Thư rác (Spam) có độ dài ký tự và số từ trung bình lớn hơn đáng kể so với thư thường (Ham) do thư rác thường chứa nhiều thông tin liên hệ, link website và các lời kêu gọi hành động khẩn cấp (Call-to-Action).")

    add_h2("5.2. Khả năng mở rộng nạp dữ liệu từ máy tính (Laptop)")
    add_p("Bên cạnh tập dữ liệu mẫu, hệ thống cung cấp hàm load_dataset() và module giao diện cho phép nạp các tập dữ liệu thực tế lớn từ máy tính cá nhân:")
    add_bullet("Hỗ trợ đa định dạng: File CSV, TSV (Tab-separated) và Text file không tiêu đề.", "Định dạng file:")
    add_bullet("Tương thích hoàn hảo với tập dữ liệu kinh điển Kaggle SMS Spam Dataset và UCI SMS Spam Collection (5.572 tin nhắn).", "Tập dữ liệu quy chuẩn:")
    add_bullet("Tự động giải mã utf-8, latin-1, cp1252 chống lỗi bảng mã, và tự động nhận diện ánh xạ tên cột (v1/v2, label/text, Category/Message).", "Tự động nhận diện:")

    # =============================================================
    # 6. CÀI ĐẶT
    # =============================================================
    add_h1("6. Cài đặt (Giới thiệu project, chụp ảnh màn hình code)")
    add_h2("6.1. Giới thiệu cấu trúc Project")
    add_p("Dự án được tổ chức theo kiến trúc module hóa rõ ràng, độc lập và dễ mở rộng:")
    add_bullet("spam_classifier.py: Chứa toàn bộ mã nguồn thuật toán lõi CustomMultinomialNB, bộ vector hóa CustomCountVectorizer, module tiền xử lý clean_text, kiểm thử tự động 4 bước Self-Correction và benchmark đối chứng Scikit-Learn.", "1.")
    add_bullet("app_server.py: Máy chủ Web Backend nhẹ xây dựng trên http.server chuẩn của Python (Zero external web dependencies), cung cấp các REST API: /api/predict, /api/stats, /api/metrics, /api/retrain, /api/browse_laptop.", "2.")
    add_bullet("web/index.html: Giao diện Web SPA Dashboard hiện đại sử dụng Tailwind CSS, Chart.js, KaTeX, hỗ trợ phân loại thời gian thực và giải thích từ khóa.", "3.")
    add_bullet("gui_app.py: Ứng dụng Desktop GUI chạy trực tiếp trên Windows bằng Python Tkinter native.", "4.")
    add_bullet("run_app.py: Trình khởi chạy hợp nhất cho phép lựa chọn linh hoạt chế độ chạy qua cờ lệnh: --mode web, --mode gui, --mode cli kèm tùy chọn duyệt file từ laptop -f / --choose-file.", "5.")

    add_h2("6.2. Chụp ảnh màn hình các đoạn mã nguồn cốt lõi (Code Screenshots)")
    add_p("Dưới đây là ảnh chụp màn hình các khối mã nguồn trọng tâm của đề tài được lập trình từ đầu:")

    add_image_with_caption(
        "screenshot_code_custom_nb.png",
        "Hình 2: Ảnh chụp màn hình mã nguồn lớp CustomMultinomialNB (Thuật toán lõi Naïve Bayes From Scratch)."
    )

    add_image_with_caption(
        "screenshot_code_vectorizer.png",
        "Hình 3: Ảnh chụp màn hình mã nguồn lớp CustomCountVectorizer (Mô hình Túi từ BoW chống Data Leakage)."
    )

    add_image_with_caption(
        "screenshot_code_clean_text.png",
        "Hình 4: Ảnh chụp màn hình mã nguồn hàm clean_text (Pipeline tiền xử lý văn bản NLP)."
    )

    add_image_with_caption(
        "screenshot_code_explainability.png",
        "Hình 5: Ảnh chụp màn hình mã nguồn hàm predict_single và trích xuất giải thích XAI qua Log-Odds Ratio."
    )

    add_h2("6.3. Chụp ảnh màn hình giao diện ứng dụng thực tế")
    add_p("Dưới đây là ảnh chụp màn hình các giao diện ứng dụng được phát triển trong đề tài:")

    add_image_with_caption(
        "screenshot_web_predict_spam.png",
        "Hình 6: Giao diện Web Dashboard – Chức năng phân loại thư rác (SPAM) và trực quan hóa từ khóa Log-Odds."
    )

    add_image_with_caption(
        "screenshot_web_benchmark.png",
        "Hình 7: Giao diện Web Dashboard – Biểu đồ so sánh đối chứng 1-1 với Scikit-Learn và Ma trận nhầm lẫn."
    )

    add_image_with_caption(
        "screenshot_gui_desktop.png",
        "Hình 8: Giao diện Desktop GUI Tkinter native – Cửa sổ phân loại email và danh sách từ khóa tác động."
    )

    # =============================================================
    # 7. ĐÁNH GIÁ KẾT QUẢ VÀ KẾT LUẬN
    # =============================================================
    add_h1("7. Đánh giá kết quả và kết luận")
    add_h2("7.1. Bảng đánh giá đối chứng thực nghiệm với Scikit-learn")
    add_p("Mô hình tự lập trình CustomMultinomialNB được đánh giá đối chứng trực tiếp với mô hình Scikit-Learn MultinomialNB trên cùng một tập kiểm tra độc lập (12 mẫu, 20% stratified test set):")

    # Bảng kết quả đối chứng
    table_eval = doc.add_table(rows=7, cols=4)
    table_eval.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers_eval = ["Chỉ số đánh giá (Metric)", "Custom Naïve Bayes (Tự viết)", "Scikit-Learn (Thư viện chuẩn)", "Chênh lệch sai số"]
    for j, h in enumerate(headers_eval):
        cell = table_eval.cell(0, j)
        cell.text = h
        set_cell_background(cell, "1e3a8a")
        set_cell_margins(cell, 120, 120, 150, 150)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.runs[0].font.bold = True
        p.runs[0].font.color.rgb = RGBColor(255, 255, 255)
        p.runs[0].font.size = Pt(10.5)

    eval_rows = [
        ["Accuracy (Độ chính xác toàn cục)", "91.67%", "91.67%", "0.00% (Khớp 100%)"],
        ["Precision (Độ chuẩn xác - Spam)", "85.71%", "85.71%", "0.00% (Khớp 100%)"],
        ["Recall (Độ nhạy / Bao phủ - Spam)", "100.00%", "100.00%", "0.00% (Khớp 100%)"],
        ["F1-Score (Điểm F1 điều hòa - Spam)", "92.31%", "92.31%", "0.00% (Khớp 100%)"],
        ["Tỷ lệ dự đoán đồng thuận (Agreement)", "100.00%", "100.00%", "Tuyệt đối (12/12)"],
        ["Sai số Log Likelihood lớn nhất (Max Diff)", "0.00e+00", "0.00e+00", "< 1e-15"]
    ]
    for i, row in enumerate(eval_rows, start=1):
        for j, val in enumerate(row):
            cell = table_eval.cell(i, j)
            cell.text = val
            set_cell_margins(cell, 80, 80, 120, 120)
            if i % 2 == 0:
                set_cell_background(cell, "f8fafc")
            p = cell.paragraphs[0]
            p.runs[0].font.size = Pt(10.5)
            if j == 0:
                p.runs[0].font.bold = True
            if j > 0:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    add_p("")
    add_h2("7.2. Phân tích Ma trận nhầm lẫn (Confusion Matrix)")
    add_p("Ma trận nhầm lẫn trên tập kiểm tra (labels = ['ham', 'spam']):")
    add_p("                      Dự đoán HAM         Dự đoán SPAM\n  Thực tế HAM   :          5                   1           (TN = 5, FP = 1)\n  Thực tế SPAM  :          0                   6           (FN = 0, TP = 6)")
    add_bullet("True Negative (TN = 5): 5 thư thường được nhận diện chính xác là Ham.", "1.")
    add_bullet("False Positive (FP = 1): 1 thư thường bị nghi ngờ phân loại nhầm thành Spam.", "2.")
    add_bullet("False Negative (FN = 0): Hoàn toàn không có thư rác nào bị lọt lưới (Recall đạt 100%).", "3.")
    add_bullet("True Positive (TP = 6): Toàn bộ 6/6 thư rác thực tế đều bị mô hình chặn chính xác.", "4.")

    add_h2("7.3. Đánh giá các kịch bản thực nghiệm và Edge Cases")
    add_bullet("Email rác trúng thưởng ('WINNER! You have won a $50,000 cash prize...'): Dự đoán SPAM (Độ tin cậy: 100.00%). Top từ khóa: 'now' (+1.813), 'claim' (+1.658), 'cash' (+1.253).", "Kịch bản 1 (Spam):")
    add_bullet("Email công việc ('Hi John, can you please review the attached slide deck...'): Dự đoán HAM (Độ tin cậy: 100.00%). Top từ khóa: 'please' (-1.925), 'can' (-1.520), 'attached' (-1.232).", "Kịch bản 2 (Ham):")
    add_bullet("Chuỗi rỗng (\"\") và chuỗi chỉ có số/ký tự đặc biệt: Hệ thống kích hoạt cơ chế bảo vệ ngoại lệ, gán nhãn an toàn HAM (100.00%) tránh dừng chương trình đột ngột.", "Kịch bản 3 (Edge Case):")
    add_bullet("Chuỗi toàn từ mới chưa học OOV ('Xyzqwerty abcdefgh unknownword'): Mô hình suy luận an toàn dựa trên xác suất tiên nghiệm Prior (HAM 50% / SPAM 50%).", "Kịch bản 4 (OOV Test):")

    add_h2("7.4. Kết luận")
    add_p("Đề tài đã hoàn thành xuất sắc các mục tiêu đặt ra cho giai đoạn Review lần 2:")
    add_bullet("Lập trình thành công thuật toán Multinomial Naïve Bayes và bộ trích xuất đặc trưng Bag-of-Words hoàn toàn từ đầu (From Scratch) bằng NumPy.", "1. Về mặt thuật toán:")
    add_bullet("Khẳng định tính đúng đắn khoa học với sai số toán học bằng 0 và tỷ lệ đồng thuận 100% so với thư viện Scikit-learn.", "2. Về mặt đối chứng:")
    add_bullet("Đóng gói thành hệ sinh thái ứng dụng trực quan (Web Dashboard + Desktop GUI), hỗ trợ nạp dữ liệu từ máy tính và giải thích quyết định dựa trên từ khóa.", "3. Về mặt ứng dụng:")

    # =============================================================
    # 8. HƯỚNG PHÁT TRIỂN
    # =============================================================
    add_h1("8. Hướng phát triển")
    add_p("Trong các giai đoạn tiếp theo, hệ thống có thể được nghiên cứu mở rộng và tối ưu hóa theo các hướng sau:")
    add_bullet("Chuyển từ Bag-of-Words đếm tần suất đơn thuần sang TF-IDF (Term Frequency - Inverse Document Frequency) nhằm đánh giá trọng số mức độ đặc thù của từ vựng đối với từng tài liệu.", "1. Cải tiến trích xuất đặc trưng:")
    add_bullet("Tích hợp N-grams (Bi-grams, Tri-grams) như 'gift card', 'cash prize', 'click here' để nắm bắt được mối quan hệ cụm từ thay vì chỉ xét từ đơn lẻ.", "2. Bổ sung N-grams:")
    add_bullet("Áp dụng các thư viện phân tích hình thái học như PorterStemmer hoặc Lemmatization để đưa các biến thể từ về dạng gốc (ví dụ: 'winning', 'wins', 'won' -> 'win').", "3. Chuẩn hóa ngữ pháp:")
    add_bullet("Mở rộng pipeline tiền xử lý tiếng Việt bằng các bộ tách từ như PyVi hoặc Underthesea để phân loại thư rác tiếng Việt.", "4. Hỗ trợ đa ngôn ngữ:")
    add_bullet("Nghiên cứu thử nghiệm và so sánh đối chứng với các kiến trúc học sâu (Deep Learning) hiện đại như Bi-LSTM và Transformer (BERT/RoBERTa) trên các tập dữ liệu email doanh nghiệp quy mô lớn.", "5. Ứng dụng mô hình học sâu:")

    doc.save("review_lần_2_TTNT.docx")
    print("[SUCCESS] Đã tạo thành công tài liệu: review_lần_2_TTNT.docx")

def create_review_md():
    md_content = """# BÁO CÁO REVIEW LẦN 2 - BÀI TẬP LỚN MÔN TRÍ TUỆ NHÂN TẠO

**ĐỀ TÀI:**  
**XÂY DỰNG HỆ THỐNG PHÂN LOẠI THƯ RÁC BẰNG THUẬT TOÁN MULTINOMIAL NAÏVE BAYES (FROM SCRATCH) VÀ ĐỐI CHỨNG VỚI SCIKIT-LEARN**

- **Môn học:** Trí tuệ Nhân tạo (Artificial Intelligence)
- **Sinh viên thực hiện:** Nguyễn Mạnh Quyết
- **Giai đoạn báo cáo:** Review Lần 2 - Hoàn thiện Thuật toán, Đánh giá Thực nghiệm & Xây dựng Ứng dụng

---

## 1. PHÁT BIỂU BÀI TOÁN

Trong bối cảnh bùng nổ truyền thông số, thư điện tử (Email) và tin nhắn (SMS) là kênh liên lạc thiết yếu trong công việc và đời sống. Tuy nhiên, vấn nạn thư rác (Spam Messages) chiếm tới gần 50% tổng lưu lượng tin nhắn toàn cầu, gây lãng phí dung lượng lưu trữ, tiêu tốn băng thông mạng và tiềm ẩn nguy cơ bảo mật nghiêm trọng như tấn công lừa đảo (Phishing), phát tán mã độc (Malware) và đánh cắp thông tin tài khoản ngân hàng.

Dưới góc độ Trí tuệ Nhân tạo, bài toán phân loại thư rác được định nghĩa là một bài toán **Phân loại Văn bản Nhị phân có giám sát (Supervised Binary Text Classification)**.

Về mặt hình thức toán học, bài toán được mô tả như sau:
Cho tập dữ liệu huấn luyện $\\mathcal{D}$ gồm $N$ mẫu văn bản:
$$\\mathcal{D} = \\{(d_1, y_1), (d_2, y_2), \\dots, (d_N, y_N)\\}$$
Trong đó mỗi văn bản $d_i$ là một chuỗi ký tự tự nhiên và $y_i$ thuộc tập nhãn nhị phân $\\mathcal{Y} = \\{\\text{ham}, \\text{spam}\\}$ (với *ham* là thư hợp lệ, *spam* là thư rác). Mục tiêu là xây dựng một hàm quyết định $f: \\mathcal{D} \\longrightarrow \\mathcal{Y}$ sao cho với một văn bản email mới chưa từng thấy $d^*$, hệ thống có thể dự đoán chính xác nhãn $y^* = f(d^*)$ với độ chính xác và độ tin cậy cao nhất.

**Điểm nhấn học thuật của đề tài:** Toàn bộ thuật toán **Multinomial Naïve Bayes (`CustomMultinomialNB`)** và bộ vector hóa Túi từ **Bag-of-Words (`CustomCountVectorizer`)** được lập trình từ đầu (From Scratch) bằng thư viện toán ma trận NumPy, giải quyết các thách thức toán học thực tế và so sánh đối chứng 1-1 với thư viện chuẩn công nghiệp Scikit-learn.

---

## 2. XÁC ĐỊNH YÊU CẦU, INPUT, OUTPUT CỦA HỆ THỐNG

### 2.1. Yêu cầu của hệ thống (System Requirements)
1. **Yêu cầu thuật toán core:** Cài đặt thuật toán Multinomial Naïve Bayes hoàn toàn từ đầu bằng NumPy, không gọi hàm phân loại có sẵn của thư viện bên ngoài.
2. **Làm mịn xác suất:** Áp dụng kỹ thuật làm mịn Laplace ($\\alpha = 1.0$) nhằm xử lý triệt để bài toán tần suất bằng 0 (Zero-Frequency Problem).
3. **Ổn định số học:** Tính toán 100% trong không gian Log-Likelihood ($\\sum \\log P$) để chống tràn số dưới (Arithmetic Underflow). Sử dụng Log-Sum-Exp Trick để tính xác suất hậu nghiệm an toàn.
4. **Chống rò rỉ dữ liệu (Data Leakage):** Thiết kế bộ vector hóa Bag-of-Words chỉ fit trên tập Train, transform độc lập trên tập Test, tự động bỏ qua từ vựng mới OOV (Out-Of-Vocabulary) nhằm chống rò rỉ dữ liệu.
5. **Đối chứng khoa học:** Thực nghiệm đối chứng 1-1 với Scikit-learn trên cùng một tập kiểm tra độc lập; đảm bảo sai số log-likelihood $< 10^{-7}$ và tỷ lệ đồng thuận đạt 100%.
6. **Giải thích quyết định:** Cung cấp năng lực giải thích mô hình (Explainability - XAI) thông qua trọng số Log-Odds Ratio của từng từ khóa.
7. **Khả năng mở rộng dữ liệu:** Hỗ trợ người dùng chọn file tập dữ liệu (.csv, .tsv, .txt) từ máy tính (Laptop) để huấn luyện lại mô hình theo nhu cầu thực tế.
8. **Giao diện ứng dụng:** Phát triển 2 giao diện hoàn chỉnh: Web Dashboard (HTML5/Tailwind/Chart.js/KaTeX) và Desktop GUI (Tkinter native).

### 2.2. Xác định Input và Output của hệ thống
- **INPUT CỦA HỆ THỐNG:**
  - **Đầu vào suy luận đơn lẻ:** Chuỗi văn bản thô (Raw text string) của email hoặc tin nhắn SMS được người dùng nhập/dán trực tiếp vào giao diện.
  - **Đầu vào huấn luyện tập dữ liệu:** File tập dữ liệu dạng `.csv`, `.tsv` hoặc `.txt` (Tab-separated UCI format) chứa các cột nhãn (`v1`/`label`/`Category`) và nội dung tin nhắn (`v2`/`text`/`Message`) được nạp từ máy tính người dùng.
  - **Đầu vào siêu tham số (Hyperparameters):** Hệ số làm mịn Laplace $\\alpha$ (mặc định 1.0) và tỷ lệ phân chia tập kiểm tra `test_size` (mặc định 20%).
- **OUTPUT CỦA HỆ THỐNG:**
  - **Kết quả phân loại (Class Label):** Nhãn phân loại dự đoán: `'SPAM'` (Thư rác/Lừa đảo) hoặc `'HAM'` (Thư thường hợp lệ).
  - **Xác suất tin cậy (Posterior Proba):** Phân phối xác suất hậu nghiệm chuẩn hóa $P(\\text{Ham} \\mid \\mathbf{x})$ và $P(\\text{Spam} \\mid \\mathbf{x})$ thuộc $[0, 1]$ cùng mức độ tin cậy (Confidence score).
  - **Giải thích quyết định (Explainability):** Danh sách các từ khóa có ảnh hưởng lớn nhất được xếp hạng theo trọng số Log-Odds Ratio, cùng trực quan hóa tô màu từ khóa theo chiều hướng tác động (Xanh: Kéo về Ham, Đỏ: Kéo về Spam).
  - **Chỉ số đánh giá mô hình:** Bảng so sánh đối chứng 1-1 giữa Custom Naïve Bayes và Scikit-Learn: Accuracy, Precision, Recall, F1-Score, Tỷ lệ đồng thuận và Ma trận nhầm lẫn (Confusion Matrix).

---

## 3. SƠ ĐỒ KHỐI HỆ THỐNG

Hệ thống được thiết kế theo một quy trình xử lý ngôn ngữ tự nhiên (NLP Pipeline) khép kín, tối ưu hóa và chống rò rỉ dữ liệu:

![Sơ đồ khối kiến trúc hệ thống](diagram_system_architecture.png)

*Quy trình xử lý tuần tự qua 6 khối chính:*
1. **Khối tiếp nhận dữ liệu (Data Ingestion):** Tiếp nhận tập dữ liệu mẫu tích hợp hoặc duyệt file từ máy tính (CSV/TSV/TXT).
2. **Khối Tiền xử lý văn bản (`clean_text`):** Chuẩn hóa chữ thường, regex loại bỏ URL/email/số, xóa dấu câu và lọc bỏ 128 từ dừng (stopwords) tiếng Anh.
3. **Khối Phân chia & Vector hóa (BoW):** Phân chia phân tầng Stratified Split (80/20). `CustomCountVectorizer` chỉ fit trên Train để tạo từ điển $|V|$, sau đó transform sang ma trận tần suất từ.
4. **Khối Huấn luyện mô hình (Training Pipeline):** `CustomMultinomialNB` tính Prior và Likelihood với Laplace smoothing 100% trong không gian Log-Likelihood; Scikit-Learn MultinomialNB được huấn luyện song song để đối chứng.
5. **Khối Đánh giá & Suy luận (Evaluation & Inference):** Đánh giá ma trận nhầm lẫn, tính Accuracy, Precision, Recall, F1; hàm `predict_single` trích xuất trọng số Log-Odds phục vụ giải thích.
6. **Khối Giao diện người dùng:** Cung cấp cả Web Dashboard tương tác và Desktop GUI Tkinter native.

---

## 4. MÔ TẢ THUẬT TOÁN (Ý TƯỞNG, THUẬT TOÁN, CƠ SỞ TOÁN HỌC)

### 4.1. Ý tưởng thuật toán
Thuật toán Naïve Bayes dựa trên việc ứng dụng Định lý Bayes trong lý thuyết xác suất thống kê kết hợp với giả định "ngây thơ" (Naïve assumption): Các từ vựng xuất hiện độc lập với nhau khi biết trước nhãn lớp của tài liệu. Mặc dù trong ngôn ngữ tự nhiên các từ luôn có mối quan hệ ngữ pháp và ngữ cảnh, giả định độc lập này giúp giảm độ phức tạp tính toán từ hàm số mũ xuống tuyến tính mà vẫn đem lại hiệu quả phân loại xuất sắc trên thực tế.

### 4.2. Cơ sở toán học chi tiết
1. **Định lý Bayes tổng quát:**
   $$P(C_k \\mid \\mathbf{x}) = \\frac{P(C_k) \\cdot P(\\mathbf{x} \\mid C_k)}{P(\\mathbf{x})} \\propto P(C_k) \\cdot P(\\mathbf{x} \\mid C_k)$$
   Trong đó $P(C_k)$ là xác suất tiên nghiệm (Prior), $P(\\mathbf{x} \\mid C_k)$ là xác suất có điều kiện (Likelihood).

2. **Giả định độc lập Naïve Bayes:**
   $$P(\\mathbf{x} \\mid C_k) = \\prod_{i=1}^{|V|} [ P(w_i \\mid C_k) ]^{x_i}$$

3. **Xác suất tiên nghiệm (Prior Probability):**
   $$P(C_k) = \\frac{N_k}{N} \\implies \\log P(C_k) = \\log(N_k) - \\log(N)$$

4. **Kỹ thuật làm mịn Laplace Smoothing (Giải quyết Zero-Frequency):**
   $$P(w_i \\mid C_k) = \\frac{N_{k, i} + \\alpha}{\\sum_{j=1}^{|V|} N_{k, j} + \\alpha \\cdot |V|}$$
   Với $\\alpha = 1.0$, tránh việc một từ chưa từng xuất hiện làm triệt tiêu tích xác suất về 0.

5. **Tính toán trong không gian Log-Likelihood (Giải quyết Arithmetic Underflow):**
   $$\\log P(C_k \\mid \\mathbf{x}) \\propto \\log P(C_k) + \\sum_{i=1}^{|V|} x_i \\cdot \\log P(w_i \\mid C_k)$$
   Biểu diễn ma trận vector hóa trên NumPy:
   $$\\mathbf{z} = \\mathbf{X} \\cdot \\mathbf{W}^T + \\mathbf{b}$$
   Quy tắc ra quyết định: $\\hat{y} = \\arg\\max_k \\mathbf{z}_k$.

6. **Chuẩn hóa xác suất bằng Log-Sum-Exp Trick (Stable Softmax):**
   $$P(C_k \\mid \\mathbf{x}) = \\frac{\\exp(\\mathbf{z}_k - \\max \\mathbf{z})}{\\sum_m \\exp(\\mathbf{z}_m - \\max \\mathbf{z})}$$

7. **Trích xuất giải thích quyết định qua Log-Odds Ratio:**
   $$\\text{Log-Odds}(w_i) = \\log P(w_i \\mid \\text{Spam}) - \\log P(w_i \\mid \\text{Ham})$$

---

## 5. MÔ TẢ DỮ LIỆU (DATASET)

### 5.1. Bảng thống kê mô tả dữ liệu mẫu chuẩn (EDA)

| Thuộc tính thống kê | Toàn bộ dữ liệu | Lớp HAM (Thư thường) | Lớp SPAM (Thư rác) |
| :--- | :---: | :---: | :---: |
| **Tổng số mẫu (Samples)** | **60 mẫu (100%)** | 30 mẫu (50.0%) | 30 mẫu (50.0%) |
| **Số mẫu huấn luyện (Train 80%)** | **48 mẫu** | 24 mẫu | 24 mẫu |
| **Số mẫu kiểm tra (Test 20%)** | **12 mẫu** | 6 mẫu | 6 mẫu |
| **Độ dài ký tự trung bình** | **80.0 ký tự** | 65.2 ký tự | 94.8 ký tự |
| **Số từ trung bình mỗi mẫu** | **14.2 từ** | 12.1 từ | 16.4 từ |
| **Kích thước từ điển ($|V|$)** | **316 từ vựng** | - | - |

### 5.2. Khả năng mở rộng nạp dữ liệu từ Laptop
- Hỗ trợ định dạng CSV, TSV (Tab-separated) và Text file chuẩn UCI SMS Spam Collection (5.572 tin nhắn).
- Tự động nhận dạng mã hóa utf-8, latin-1 và ánh xạ tên cột linh hoạt.

---

## 6. CÀI ĐẶT (GIỚI THIỆU PROJECT, ẢNH MÀN HÌNH CODE & GIAO DIỆN)

### 6.1. Cấu trúc Project
```text
BTL_TTNT/
├── spam_classifier.py     # Module cốt lõi: Custom MultinomialNB, BoW, Preprocessing, Benchmark
├── app_server.py          # Máy chủ HTTP REST API Backend phục vụ ứng dụng Web
├── gui_app.py             # Ứng dụng Desktop giao diện đồ họa Tkinter native
├── run_app.py             # Trình khởi chạy hợp nhất (--mode web/gui/cli, -f chọn file)
└── web/
    └── index.html         # Giao diện Web SPA Dashboard (Tailwind CSS, Chart.js, KaTeX)
```

### 6.2. Ảnh chụp màn hình các đoạn mã nguồn cốt lõi

#### 1. Lớp thuật toán cốt lõi CustomMultinomialNB
![Mã nguồn CustomMultinomialNB](screenshot_code_custom_nb.png)

#### 2. Lớp trích xuất đặc trưng CustomCountVectorizer (Bag-of-Words)
![Mã nguồn CustomCountVectorizer](screenshot_code_vectorizer.png)

#### 3. Pipeline tiền xử lý văn bản clean_text
![Mã nguồn clean_text](screenshot_code_clean_text.png)

#### 4. Module suy luận predict_single và Explainability qua Log-Odds
![Mã nguồn predict_single](screenshot_code_explainability.png)

### 6.3. Ảnh chụp màn hình giao diện ứng dụng thực tế

#### 1. Web Dashboard - Phân loại thư rác (SPAM) & Giải thích Log-Odds
![Web Predict Spam](screenshot_web_predict_spam.png)

#### 2. Web Dashboard - So sánh đối chứng Scikit-Learn & Ma trận nhầm lẫn
![Web Benchmark](screenshot_web_benchmark.png)

#### 3. Desktop GUI Tkinter Native
![Desktop GUI](screenshot_gui_desktop.png)

---

## 7. ĐÁNH GIÁ KẾT QUẢ VÀ KẾT LUẬN

### 7.1. Bảng đánh giá đối chứng thực nghiệm với Scikit-learn

| Chỉ số đánh giá (Metric) | Custom Naïve Bayes (Tự viết) | Scikit-Learn (Thư viện chuẩn) | Chênh lệch sai số |
| :--- | :---: | :---: | :---: |
| **Accuracy (Độ chính xác toàn cục)** | **91.67%** | **91.67%** | **0.00% (Khớp 100%)** |
| **Precision (Độ chuẩn xác - Spam)** | **85.71%** | **85.71%** | **0.00% (Khớp 100%)** |
| **Recall (Độ nhạy / Bao phủ - Spam)** | **100.00%** | **100.00%** | **0.00% (Khớp 100%)** |
| **F1-Score (Điểm F1 điều hòa - Spam)** | **92.31%** | **92.31%** | **0.00% (Khớp 100%)** |
| **Tỷ lệ dự đoán đồng thuận (Agreement)** | **100.00%** | **100.00%** | **Tuyệt đối (12/12 mẫu)** |
| **Sai số Log Likelihood lớn nhất** | **0.00e+00** | **0.00e+00** | **< 1e-15** |

### 7.2. Ma trận nhầm lẫn (Confusion Matrix)
```text
                      Dự đoán HAM         Dự đoán SPAM
  Thực tế HAM   :          5                   1           (TN = 5, FP = 1)
  Thực tế SPAM  :          0                   6           (FN = 0, TP = 6)
```
- **TN = 5:** 5 thư thường được dự đoán chính xác là Ham.
- **FP = 1:** 1 thư thường bị báo nhầm thành Spam.
- **FN = 0:** Không có thư rác nào bị lọt lưới (Recall đạt 100%).
- **TP = 6:** Bắt chính xác 100% các mẫu thư rác.

### 7.3. Kết luận
1. Cài đặt thành công mô hình Multinomial Naïve Bayes và bộ trích xuất đặc trưng Bag-of-Words từ đầu bằng NumPy.
2. Kiểm định khoa học chứng minh độ chính xác tương đương và sai số toán học bằng 0 so với thư viện Scikit-learn.
3. Đóng gói hoàn chỉnh sản phẩm phần mềm (Web Dashboard + Desktop GUI) có khả năng giải thích từ khóa và nạp dữ liệu từ máy tính người dùng.

---

## 8. HƯỚNG PHÁT TRIỂN

1. **Cải tiến trích xuất đặc trưng:** Nâng cấp từ Bag-of-Words sang TF-IDF để phản ánh chính xác tầm quan trọng của từ vựng.
2. **Bổ sung N-grams:** Kết hợp Bi-grams, Tri-grams để bắt các cụm từ đặc trưng như *"gift card"*, *"cash prize"*, *"click here"*.
3. **Chuẩn hóa hình thái từ:** Tích hợp Stemming hoặc Lemmatization để đưa các biến thể từ về từ gốc.
4. **Hỗ trợ đa ngôn ngữ:** Tích hợp bộ tách từ tiếng Việt (PyVi/Underthesea) để lọc thư rác tiếng Việt.
5. **Mở rộng mô hình học sâu:** Thử nghiệm đối chứng với Bi-LSTM, Transformer (BERT/RoBERTa) trên các tập dữ liệu email lớn.
"""
    with open("review_lần_2_TTNT.md", "w", encoding="utf-8") as f:
        f.write(md_content)
    print("[SUCCESS] Đã tạo thành công tài liệu: review_lần_2_TTNT.md")

if __name__ == "__main__":
    create_review_docx()
    create_review_md()
