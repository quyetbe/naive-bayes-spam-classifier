# 🛡️ AI SPAM EMAIL CLASSIFIER - MULTINOMIAL NAÏVE BAYES FROM SCRATCH

[![Python Version](https://img.shields.io/badge/Python-3.10%2B-blue.svg?logo=python&logoColor=white)](https://www.python.org/)
[![NumPy](https://img.shields.io/badge/NumPy-From%20Scratch-013243.svg?logo=numpy&logoColor=white)](https://numpy.org/)
[![Scikit-Learn](https://img.shields.io/badge/Scikit--Learn-1--1%20Benchmark-F7931E.svg?logo=scikit-learn&logoColor=white)](https://scikit-learn.org/)
[![UI Desktop](https://img.shields.io/badge/GUI-Tkinter%20Native-teal.svg)](#-chế-độ-2-desktop-gui-application)
[![UI Web](https://img.shields.io/badge/Web-Tailwind%20%2B%20Chart.js-indigo.svg)](#-chế-độ-1-web-interactive-dashboard-khuyến-nghị)
[![Status](https://img.shields.io/badge/BTL%20TTNT-Review%20L%E1%BA%A7n%202%20Ho%C3%A0n%20T%E1%BA%A5t-success.svg)](#)

> **Học phần:** Trí tuệ Nhân tạo (Artificial Intelligence)  
> **Đề tài:** Xây dựng Hệ thống Phân loại Thư rác (Spam Email Classifier) bằng Thuật toán **Multinomial Naïve Bayes tự lập trình từ đầu (From Scratch)**, đối chứng thực nghiệm 1-1 với thư viện **Scikit-Learn**, tích hợp cơ chế giải thích quyết định **Explainable AI (Log-Odds Ratio)** và đóng gói thành ứng dụng **Web Dashboard & Desktop GUI**.

---

## 📑 MỤC LỤC
1. [Giới Thiệu Đề Tài](#-1-giới-thiệu-đề-tài)
2. [Các Tính Năng Kỹ Thuật Nổi Bật](#-2-các-tính-năng-kỹ-thuật-nổi-bật)
3. [Cơ Sở Toán Học & Thuật Toán Lõi](#-3-cơ-sở-toán-học--thuật-toán-lõi)
4. [Sơ Đồ Kiến Trúc Hệ Thống](#-4-sơ-đồ-kiến-trúc-hệ-thống)
5. [Kết Quả Thực Nghiệm & Đối Chứng 1-1](#-5-kết-quả-thực-nghiệm--đối-chứng-1-1-với-scikit-learn)
6. [Cấu Trúc Thư Mục Dự Án](#-6-cấu-trúc-thư-mục-dự-án)
7. [Hướng Dẫn Cài Đặt & Khởi Chạy](#-7-hướng-dẫn-cài-đặt--khởi-chạy)
8. [Bộ Dữ Liệu Kiểm Thử Nạp Từ Laptop](#-8-bộ-dữ-liệu-kiểm-thử-nạp-từ-laptop)
9. [Kịch Bản Demo 5 Bước Thuyết Trình](#-9-kịch-bản-demo-5-bước-thuyết-trình)
10. [Phân Công Công Việc Nhóm 2 Người](#-10-phân-công-công-việc-nhóm-2-người)

---

## 🎯 1. GIỚI THIỆU ĐỀ TÀI

Thư rác (*Spam Email / SMS Phishing*) hiện chiếm gần 50% tổng lưu lượng thư tín toàn cầu, gây lãng phí băng thông hạ tầng lưu trữ và tiềm ẩn rủi ro lừa đảo tài chính tinh vi.

Đề tài giải quyết bài toán **Phân loại Văn bản Nhị phân có giám sát (*Supervised Binary Text Classification*)**:
$$\mathcal{D} \rightarrow \mathcal{Y} = \{\text{ham}, \text{spam}\}$$
Mục tiêu là tìm nhãn $y^*$ có xác suất hậu nghiệm lớn nhất đối với một văn bản đầu vào:
$$y^* = \arg\max_{y \in \{\text{ham}, \text{spam}\}} P(y \mid \mathbf{x})$$

Điểm sáng của đồ án là **tuyệt đối không sử dụng hàm học máy có sẵn** để gian lận, mà xây dựng 100% thuật toán lõi từ con số 0 bằng ma trận số học **NumPy**, đồng thời đối chứng kiểm định sai số bằng $0$ so với thư viện công nghiệp **Scikit-Learn**.

---

## ⚡ 2. CÁC TÍNH NĂNG KỸ THUẬT NỔI BẬT

* **Thuật toán From-Scratch 100%:** Lớp `CustomMultinomialNB` và lớp `CustomCountVectorizer` được tự viết theo đúng chuẩn giao diện hướng đối tượng OOP (`fit`, `transform`, `predict`, `predict_proba`).
* **Làm mịn Laplace ($\alpha = 1.0$):** Loại bỏ hoàn toàn lỗi xác suất bằng 0 (*Zero-Frequency Problem*) khi gặp từ vựng chưa từng xuất hiện trong tập huấn luyện.
* **Chống tràn số dưới (Arithmetic Underflow):** Chuyển đổi toàn bộ không gian tính toán sang **$\sum \log$ (Log-Likelihood)** và vector hóa phép nhân ma trận siêu tốc:
  $$\mathbf{z} = \mathbf{X}\mathbf{W}^T + \mathbf{b}$$
* **Hàm Softmax ổn định số học (Log-Sum-Exp Trick):** Quy đổi điểm Log-score thành xác suất tin cậy $[0, 1]$ mà không bị lỗi tràn số dương (*Floating Overflow*).
* **Chống rò rỉ dữ liệu (Anti Data Leakage):** Bộ từ vựng Bag-of-Words chỉ được `fit` trên tập Train, sau đó áp dụng `transform` trên tập Test.
* **Explainable AI (XAI):** Trích xuất các từ khóa ảnh hưởng mạnh nhất đến quyết định phân loại dựa trên tỷ lệ **Log-Odds Ratio**:
  $$\text{Log-Odds}(w) = \log P(w \mid \text{Spam}) - \log P(w \mid \text{Ham})$$
* **Chọn File Trực Tiếp Từ Laptop:** Hỗ trợ mở hộp thoại hệ điều hành Windows để nạp các định dạng `.csv`, `.tsv`, `.txt` (Kaggle, UCI, Enron).
* **Đa nền tảng giao diện:** Đóng gói song song bản **Web Dashboard (Tailwind CSS, Chart.js)** và bản **Desktop GUI Native (Tkinter)**.

---

## 📐 3. CƠ SỞ TOÁN HỌC & THUẬT TOÁN LÕI

### 3.1. Xác suất Tiên nghiệm (Prior Probability)
Xác suất xuất hiện của mỗi lớp $C_k \in \{\text{ham}, \text{spam}\}$ trong tập dữ liệu:
$$P(C_k) = \frac{N_k}{N} \implies \log P(C_k) = \log(N_k) - \log(N)$$

### 3.2. Xác suất Có điều kiện với Làm mịn Laplace (Likelihood)
Tần suất xuất hiện của từ $w_i$ trong tài liệu thuộc lớp $C_k$:
$$P(w_i \mid C_k) = \frac{N_{k,i} + \alpha}{\sum_{j=1}^{|V|} N_{k,j} + \alpha \cdot |V|}$$
* $N_{k,i}$: Số lần từ $w_i$ xuất hiện trong các văn bản thuộc lớp $C_k$.
* $|V|$: Tổng kích thước từ điển từ vựng độc nhất.
* $\alpha = 1.0$: Tham số làm mịn Laplace.

### 3.3. Không gian Log-Likelihood chống Tràn số dưới (Underflow)
Trong biểu diễn số thực 64-bit chuẩn IEEE 754, việc nhân hàng trăm xác suất nhỏ ($0 < P \ll 1$) sẽ dẫn tới tràn số dưới về $0.0$. Hệ thống chuyển sang phép cộng trong không gian Logarit:
$$\log P(C_k \mid \mathbf{x}) \propto \log P(C_k) + \sum_{i=1}^{|V|} x_i \cdot \log P(w_i \mid C_k)$$

### 3.4. Kỹ thuật Stable Softmax (Log-Sum-Exp Trick)
Để tính xác suất phần trăm mà không gặp lỗi tràn số khi tính $\exp(z_k)$:
$$P(C_k \mid \mathbf{x}) = \frac{\exp(z_k - \max(\mathbf{z}))}{\sum_{m} \exp(z_m - \max(\mathbf{z}))}$$

---

## 🏗️ 4. SƠ ĐỒ KIẾN TRÚC HỆ THỐNG

Hệ thống hoạt động theo quy trình khép kín 6 tầng:

```
[1. DATA INGESTION]
  • Tập dữ liệu mẫu 60 mẫu cân bằng
  • Chọn file ngoài từ Laptop (.csv, .tsv, .txt)
           │
           ▼
[2. NLP PREPROCESSING]
  • Lowercase, Regex làm sạch URL, email, số, dấu câu
  • Tokenization & Lọc bỏ 128 từ dừng (Stopwords)
           │
           ▼
[3. FEATURE EXTRACTION]
  • CustomCountVectorizer (Bag-of-Words)
  • Fit trên Train, Transform trên Test (|V| từ vựng)
           │
           ▼
[4. MODEL ENGINE]
  ┌─────────────────────────┴─────────────────────────┐
  ▼                                                   ▼
[CustomMultinomialNB]                     [Scikit-Learn MultinomialNB]
(NumPy From-Scratch)                      (Thư viện đối chứng)
  └─────────────────────────┬─────────────────────────┘
                            │
                            ▼
[5. EVALUATION & EXPLAINABILITY (XAI)]
  • Đo lường: Accuracy, Precision, Recall, F1, Confusion Matrix
  • Kiểm định sai số Max Diff = 0.00e+00 (Khớp 100%)
  • Xếp hạng từ khóa Log-Odds Ratio
                            │
                            ▼
[6. APPLICATION DELIVERY]
  ┌─────────────────────────┴─────────────────────────┐
  ▼                                                   ▼
[Web Interactive Dashboard]               [Desktop Native GUI]
(Python HTTP, Tailwind, Chart.js)         (Tkinter Native Window)
```

---

## 📊 5. KẾT QUẢ THỰC NGHIỆM & ĐỐI CHỨNG 1-1 VỚI SCIKIT-LEARN

Thử nghiệm trên tập kiểm tra độc lập (Test Set, tỷ lệ 80:20, $\alpha = 1.0$):

| Chỉ Số Đánh Giá (Metric) | Custom Naïve Bayes (Tự Viết) | Scikit-Learn MultinomialNB | Tỷ Lệ Đồng Thuận | Sai Số Tuyệt Đối |
| :--- | :---: | :---: | :---: | :---: |
| **Accuracy (Độ chính xác toàn cục)** | **91.67%** | **91.67%** | **100.00%** | **0.00e+00** |
| **Precision (Độ chuẩn xác - Spam)** | **85.71%** | **85.71%** | **100.00%** | **0.00e+00** |
| **Recall (Độ nhạy/Bao phủ - Spam)** | **100.00%** | **100.00%** | **100.00%** | **0.00e+00** |
| **F1-Score (Trung bình điều hòa)** | **92.31%** | **92.31%** | **100.00%** | **0.00e+00** |
| **Sai số Log Prior lớn nhất** | - | - | - | **0.00e+00** |
| **Sai số Log Likelihood lớn nhất** | - | - | - | **< 1.00e-15** |

### Ma Trận Nhầm Lẫn (Confusion Matrix):
$$\begin{pmatrix} \text{TN} = 5 & \text{FP} = 1 \\ \text{FN} = 0 & \text{TP} = 6 \end{pmatrix}$$
* $\text{FN} = 0 \implies$ **Bắt chuẩn 100% thư rác**, không để lọt bất kỳ thư rác độc hại nào!

---

## 📁 6. CẤU TRÚC THƯ MỤC DỰ ÁN

```
BTL_TTNT/
│
├── spam_classifier.py            # Thuật toán lõi Custom NB, BoW, Preprocessing, XAI & CLI
├── gui_app.py                    # Ứng dụng Desktop GUI hoàn chỉnh bằng Tkinter
├── app_server.py                 # Web Server Backend REST API (Zero-dependency)
├── run_app.py                    # Trình khởi chạy thống nhất (Web / GUI / CLI)
│
├── web/                          # Frontend Web Application
│   └── index.html                # Single Page App (Tailwind CSS, Chart.js, KaTeX)
│
├── test_files/                   # Kho dữ liệu kiểm thử nạp từ Laptop
│   ├── datasets/                 # Các file tập dữ liệu huấn luyện (.csv, .tsv)
│   │   ├── dataset_emails_standard_100.csv
│   │   ├── dataset_kaggle_sms_spam.csv
│   │   ├── dataset_uci_sms_collection.tsv
│   │   ├── dataset_corporate_enron.csv
│   │   └── dataset_bilingual_vietnam.csv
│   ├── single_emails/            # Các file email đơn lẻ (.txt) để test phân loại
│   │   ├── spam_trung_thuong_xo_so.txt
│   │   ├── spam_khoa_tai_khoan_ngan_hang.txt
│   │   ├── spam_dau_tu_tien_ao_crypto.txt
│   │   ├── ham_bien_ban_hop_du_an.txt
│   │   ├── ham_xac_nhan_ve_may_bay.txt
│   │   └── ...
│   └── README_HUONG_DAN_TEST.txt # Hướng dẫn chi tiết kiểm thử
│
├── requirements.txt              # Danh sách thư viện phụ thuộc
├── BTL TTNT.docx                 # Báo cáo tổng thể Bài tập lớn
├── review_lần_2_TTNT.docx        # Báo cáo Word Review lần 2 (Đầy đủ 8 mục & 11 hình ảnh)
├── review_lần_2_TTNT.pptx        # Slide trình chiếu PowerPoint 16:9 chuyên nghiệp
└── README.md                     # Tài liệu giới thiệu dự án (File này)
```

---

## 🚀 7. HƯỚNG DẪN CÀI ĐẶT & KHỞI CHẠY

### 7.1. Yêu cầu môi trường
* **Python:** Phiên bản `3.8` trở lên (Khuyến nghị `Python 3.10` - `3.12`).
* Hệ điều hành: Windows, macOS hoặc Linux.

### 7.2. Cài đặt thư viện
Mở Terminal / Command Prompt tại thư mục dự án và chạy:
```powershell
pip install -r requirements.txt
```

### 7.3. Khởi chạy ứng dụng

#### 🌐 Chế độ 1: Web Interactive Dashboard (Khuyến nghị)
```powershell
python run_app.py --mode web
```
*(Hoặc chạy trực tiếp: `python app_server.py`)*  
Hệ thống sẽ tự động mở trình duyệt web tại địa chỉ: 👉 **`http://127.0.0.1:5000`**

#### 🖥️ Chế độ 2: Desktop GUI Application
```powershell
python run_app.py --mode gui
```
*(Hoặc chạy trực tiếp: `python gui_app.py`)*  
Cửa sổ đồ họa máy tính Tkinter sẽ hiển thị tức thì với đầy đủ 3 Tab tính năng.

#### ⌨️ Chế độ 3: Dòng lệnh Terminal (CLI)
```powershell
python run_app.py --mode cli
```
*(Hoặc chạy: `python spam_classifier.py --dataset test_dataset_standard_100.csv`)*

---

## 📂 8. BỘ DỮ LIỆU KIỂM THỬ NẠP TỪ LAPTOP

Dự án chuẩn bị sẵn các file dữ liệu đa dạng trong thư mục `test_files/` và thư mục gốc để kiểm thử tính năng **"Chọn File Từ Laptop"**:

1. **`test_dataset_standard_100.csv` (100 mẫu):** 50 Ham : 50 Spam, chuẩn email công việc và thư rác tài chính.
2. **`test_dataset_kaggle_format.csv` (80 mẫu):** Định dạng chuẩn Kaggle với cột `v1, v2`.
3. **`test_dataset_uci_format.tsv` (70 mẫu):** Định dạng Tab-separated không header của kho dữ liệu UCI.
4. **`test_dataset_corporate_enron.csv` (60 mẫu):** Định dạng email văn phòng doanh nghiệp `Category, Message`.
5. **`test_dataset_vietnam_bilingual.csv` (50 mẫu):** Song ngữ Việt - Anh thực tế (OTP Vietcombank, Shopee, tin nhắn rác vay tiền).
6. **Các file `.txt` email đơn lẻ:** `test_email_spam_1.txt`, `test_email_ham_1.txt`... dùng để nạp trực tiếp vào ô phân loại.

---

## 🎬 9. KỊCH BẢN DEMO 5 BƯỚC THUYẾT TRÌNH

Khi trình diễn trước Hội đồng chấm thi, thực hiện tuần tự theo 5 bước:

* **Bước 1 (Khám phá dữ liệu - Tab EDA):** Trình chiếu biểu đồ tròn cân bằng 50% Ham - 50% Spam, bảng 20 mẫu dữ liệu thô, thống kê chiều dài văn bản và kích thước từ điển $|V| = 316$.
* **Bước 2 (Nạp file từ máy tính - Ingestion):** Bấm nút **"📂 Chọn File Từ Laptop"**, chọn `test_dataset_standard_100.csv`. Hệ thống tự động nhận diện cấu trúc, giải mã UTF-8, tăng từ vựng lên 534 từ và huấn luyện lại ngay lập tức.
* **Bước 3 (Phân loại & Giải thích XAI - Tab Predict):**
  * Thử Spam: Nạp file `test_email_spam_1.txt` $\rightarrow$ Nhãn đỏ **SPAM (99.9%)**, bảng từ khóa chỉ ra: `winner` (+1.81), `prize` (+1.52), `cash` (+1.41).
  * Thử Ham: Nạp file `test_email_ham_1.txt` $\rightarrow$ Nhãn xanh **HAM (99.9%)**, từ khóa: `meeting` (-1.92), `team` (-1.52).
  * Thử Edge case: Nhập chuỗi rỗng hoặc từ lạ OOV để chứng minh hệ thống không bao giờ bị crash.
* **Bước 4 (Đánh giá đối chứng 1-1 - Tab Benchmark):** Trình chiếu bảng so sánh đạt tỷ lệ đồng thuận **100.00%** so với Scikit-learn, Recall đạt **100.00%** (không bỏ sót thư rác), sai số toán học bằng $0$.
* **Bước 5 (Cơ sở lý thuyết - Tab Theory):** Trình bày các công thức toán KaTeX: Định lý Bayes, làm mịn Laplace $\alpha = 1.0$, Log-Likelihood và Stable Softmax.

---

## 👥 10. PHÂN CÔNG CÔNG VIỆC NHÓM 2 NGƯỜI

| Thành Viên | Vai Trò & Chuyên Môn | Trách Nhiệm Chính | Mức Đóng Góp |
| :--- | :--- | :--- | :---: |
| **Nguyễn Mạnh Quyết** *(Trưởng nhóm)* | **AI & ML Core Engineer** | • Nghiên cứu cơ sở toán học xác suất Bayes.<br>• Viết thuật toán lõi `CustomMultinomialNB` & `CustomCountVectorizer` from-scratch.<br>• Xây dựng cơ chế Explainable AI (Log-Odds Ratio).<br>• Thực nghiệm & đối chứng 1-1 với Scikit-Learn. | **50%** *(Hoàn thành xuất sắc)* |
| **[Họ tên bạn cùng nhóm]** | **Application & Data Engineer** | • Thu thập, chuẩn hóa 5 bộ dữ liệu kiểm thử (.csv, .tsv, .txt).<br>• Phát triển ứng dụng Web Dashboard (Tailwind CSS, Chart.js).<br>• Phát triển ứng dụng Desktop GUI Native (Tkinter).<br>• Thiết kế Slide PowerPoint 16:9 & Kịch bản demo. | **50%** *(Hoàn thành xuất sắc)* |

---

## 📜 GIẤY PHÉP & BẢN QUYỀN (LICENSE)

Dự án được xây dựng phục vụ mục đích học tập và nghiên cứu trong học phần **Trí tuệ Nhân tạo**. Mã nguồn được phát hành theo giấy phép **MIT License**.
