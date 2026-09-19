"""
Tạo sơ đồ khối kiến trúc hệ thống dạng ảnh PNG độ phân giải cao.
"""

import os
import subprocess

html_content = """<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body {
    background-color: #0b0f19;
    font-family: 'Segoe UI', system-ui, -apple-system, sans-serif;
    display: flex;
    justify-content: center;
    align-items: center;
    padding: 30px;
  }
  .diagram-card {
    background: #131826;
    border: 1px solid rgba(255, 255, 255, 0.12);
    border-radius: 16px;
    padding: 28px 36px;
    width: 1050px;
    box-shadow: 0 20px 40px rgba(0,0,0,0.6);
  }
  .header {
    text-align: center;
    margin-bottom: 26px;
  }
  .header h2 {
    color: #e2e8f0;
    font-size: 20px;
    font-weight: 700;
    letter-spacing: 0.5px;
  }
  .header p {
    color: #818cf8;
    font-size: 12.5px;
    margin-top: 4px;
    font-weight: 500;
  }
  .flow-container {
    display: flex;
    flex-direction: column;
    gap: 16px;
    align-items: center;
  }
  .node-row {
    display: flex;
    gap: 20px;
    width: 100%;
    justify-content: center;
  }
  .box {
    background: #1e2538;
    border: 1.5px solid #3b4261;
    border-radius: 10px;
    padding: 12px 18px;
    color: #f1f5f9;
    text-align: center;
    font-size: 13px;
    box-shadow: 0 4px 6px rgba(0,0,0,0.3);
  }
  .box-title {
    font-weight: 700;
    margin-bottom: 4px;
  }
  .box-desc {
    font-size: 11.5px;
    color: #94a3b8;
  }
  .arrow-down {
    color: #6366f1;
    font-size: 18px;
    font-weight: bold;
    line-height: 1;
  }
  .theme-blue { border-color: #3b82f6; background: rgba(59, 130, 246, 0.12); }
  .theme-blue .box-title { color: #60a5fa; }
  .theme-emerald { border-color: #10b981; background: rgba(16, 185, 129, 0.12); }
  .theme-emerald .box-title { color: #34d399; }
  .theme-purple { border-color: #8b5cf6; background: rgba(139, 92, 246, 0.12); }
  .theme-purple .box-title { color: #a78bfa; }
  .theme-amber { border-color: #f59e0b; background: rgba(245, 158, 11, 0.12); }
  .theme-amber .box-title { color: #fbbf24; }
  .theme-rose { border-color: #f43f5e; background: rgba(244, 63, 94, 0.12); }
  .theme-rose .box-title { color: #fb7185; }
</style>
</head>
<body>
  <div class="diagram-card">
    <div class="header">
      <h2>SƠ ĐỒ KHỐI KIẾN TRÚC HỆ THỐNG PHÂN LOẠI EMAIL SPAM</h2>
      <p>Pipeline Xử lý Ngôn ngữ Tự nhiên & Thuật toán Multinomial Naïve Bayes From Scratch</p>
    </div>
    <div class="flow-container">
      <!-- Node 1: Input -->
      <div class="box theme-blue" style="width: 85%;">
        <div class="box-title">1. NGUỒN DỮ LIỆU ĐẦU VÀO (DATA INGESTION)</div>
        <div class="box-desc">Tập dữ liệu chuẩn tích hợp (60 mẫu) HOẶC Nạp trực tiếp từ Laptop (CSV, TSV, TXT, UCI SMS Spam Collection)</div>
      </div>
      
      <div class="arrow-down">↓</div>

      <!-- Node 2: Preprocessing -->
      <div class="box theme-emerald" style="width: 85%;">
        <div class="box-title">2. TIỀN XỬ LÝ VĂN BẢN (clean_text)</div>
        <div class="box-desc">Chuyển chữ thường (lowercase) → Regex xóa URL & Email → Xóa chữ số/SĐT → Loại bỏ dấu câu → Lọc 128 Stopwords tiếng Anh</div>
      </div>

      <div class="arrow-down">↓</div>

      <!-- Node 3: Split & Feature Extraction -->
      <div class="node-row" style="width: 85%;">
        <div class="box theme-purple" style="flex: 1;">
          <div class="box-title">3A. PHÂN CHIA PHÂN TẦNG</div>
          <div class="box-desc">Stratified Train / Test Split (80% Train / 20% Test) đảm bảo cân bằng tỷ lệ lớp</div>
        </div>
        <div class="box theme-purple" style="flex: 1;">
          <div class="box-title">3B. TRÍCH XUẤT ĐẶC TRƯNG (BoW)</div>
          <div class="box-desc">CustomCountVectorizer: Chỉ fit trên Train (|V| = 316 từ), transform độc lập trên Test (Chống Data Leakage)</div>
        </div>
      </div>

      <div class="arrow-down">↓</div>

      <!-- Node 4: Training Benchmark -->
      <div class="node-row" style="width: 85%;">
        <div class="box theme-amber" style="flex: 1.1;">
          <div class="box-title">4A. CUSTOM MULTINOMIAL NAÏVE BAYES</div>
          <div class="box-desc">Laplace Smoothing (&alpha; = 1.0) • Tính Prior & Likelihood 100% trong không gian Log-Likelihood • Stable Softmax (Log-Sum-Exp)</div>
        </div>
        <div class="box theme-amber" style="flex: 0.9;">
          <div class="box-title">4B. SCIKIT-LEARN BENCHMARK</div>
          <div class="box-desc">MultinomialNB (Scikit-Learn 1.9.0) đối chứng 1-1, kiểm định sai số toán học = 0.00e+00</div>
        </div>
      </div>

      <div class="arrow-down">↓</div>

      <!-- Node 5: Evaluation & Explainability -->
      <div class="node-row" style="width: 85%;">
        <div class="box theme-rose" style="flex: 1;">
          <div class="box-title">5A. ĐÁNH GIÁ HIỆU NĂNG & MA TRẬN</div>
          <div class="box-desc">Accuracy 91.67% • Precision 85.71% • Recall 100% • F1 92.31% • Confusion Matrix (TN=5, FP=1, FN=0, TP=6)</div>
        </div>
        <div class="box theme-rose" style="flex: 1;">
          <div class="box-title">5B. SUY LUẬN & GIẢI THÍCH (XAI)</div>
          <div class="box-desc">predict_single: Trích xuất Log-Odds Ratio xếp hạng các từ vựng tác động mạnh nhất về phía SPAM/HAM</div>
        </div>
      </div>

      <div class="arrow-down">↓</div>

      <!-- Node 6: Applications -->
      <div class="node-row" style="width: 85%;">
        <div class="box theme-blue" style="flex: 1;">
          <div class="box-title">6A. GIAO DIỆN WEB DASHBOARD</div>
          <div class="box-desc">Tailwind CSS + Chart.js + KaTeX + REST API: Phân loại thời gian thực, trực quan hóa từ khóa và tinh chỉnh siêu tham số</div>
        </div>
        <div class="box theme-blue" style="flex: 1;">
          <div class="box-title">6B. GIAO DIỆN DESKTOP GUI</div>
          <div class="box-desc">Tkinter Native: Ứng dụng Desktop Windows độc lập, hỗ trợ nút chọn file từ máy tính và cây thư mục đánh giá</div>
        </div>
      </div>

    </div>
  </div>
</body>
</html>
"""

def main():
    temp_html = "temp_system_architecture.html"
    with open(temp_html, "w", encoding="utf-8") as f:
        f.write(html_content)
        
    chrome_path = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
    out_png = os.path.abspath("diagram_system_architecture.png")
    file_url = "file:///" + os.path.abspath(temp_html).replace("\\", "/")
    
    cmd = [
        chrome_path,
        "--headless=new",
        "--no-sandbox",
        "--disable-gpu",
        f"--screenshot={out_png}",
        "--window-size=1120,840",
        file_url
    ]
    subprocess.run(cmd, capture_output=True)
    if os.path.exists(temp_html):
        os.remove(temp_html)
    print(f"[+] Đã tạo {out_png} (Kích thước: {os.path.getsize(out_png)} bytes)")

if __name__ == "__main__":
    main()
