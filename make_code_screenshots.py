"""
Module tạo ảnh chụp màn hình code đẹp chuẩn IDE (Syntax-highlighted Code Screenshots)
sử dụng Pygments + HTML5 + Google Chrome Headless.
"""

import os
import subprocess
import pygments
from pygments.lexers import PythonLexer
from pygments.formatters import HtmlFormatter

def capture_code_screenshot(code_text: str, title: str, output_png: str, window_height: int = 750) -> str:
    formatter = HtmlFormatter(style='monokai', nowrap=True)
    highlighted = pygments.highlight(code_text.strip(), PythonLexer(), formatter)
    
    html = f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  * {{ box-sizing: border-box; }}
  body {{
    background-color: #0b0f19;
    padding: 24px;
    margin: 0;
    font-family: 'Consolas', 'Courier New', monospace;
    display: flex;
    justify-content: center;
  }}
  .window {{
    background: #181c27;
    border-radius: 12px;
    box-shadow: 0 25px 50px -12px rgba(0, 0, 0, 0.7);
    border: 1px solid rgba(255, 255, 255, 0.12);
    overflow: hidden;
    width: 980px;
  }}
  .titlebar {{
    background: #11141d;
    padding: 12px 18px;
    display: flex;
    align-items: center;
    border-bottom: 1px solid rgba(255, 255, 255, 0.08);
  }}
  .dots {{
    display: flex;
    gap: 8px;
    margin-right: 16px;
  }}
  .dot {{
    width: 12px;
    height: 12px;
    border-radius: 50%;
  }}
  .dot-red {{ background: #ff5f56; }}
  .dot-yellow {{ background: #ffbd2e; }}
  .dot-green {{ background: #27c93f; }}
  .title {{
    color: #94a3b8;
    font-size: 13px;
    font-weight: 600;
  }}
  .code-container {{
    padding: 22px 26px;
    font-size: 13.5px;
    line-height: 1.58;
    color: #f8f8f2;
    overflow: hidden;
  }}
  pre {{ margin: 0; font-family: 'Consolas', 'Courier New', monospace; }}
</style>
<style>{HtmlFormatter(style='monokai').get_style_defs('.highlight')}</style>
</head>
<body>
  <div class="window">
    <div class="titlebar">
      <div class="dots">
        <div class="dot dot-red"></div>
        <div class="dot dot-yellow"></div>
        <div class="dot dot-green"></div>
      </div>
      <div class="title">{title}</div>
    </div>
    <div class="code-container">
      <div class="highlight"><pre>{highlighted}</pre></div>
    </div>
  </div>
</body>
</html>"""

    temp_html = "temp_render_code.html"
    with open(temp_html, "w", encoding="utf-8") as f:
        f.write(html)
        
    chrome_path = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
    out_abs = os.path.abspath(output_png)
    file_url = "file:///" + os.path.abspath(temp_html).replace("\\", "/")
    
    cmd = [
        chrome_path,
        "--headless=new",
        "--no-sandbox",
        "--disable-gpu",
        f"--screenshot={out_abs}",
        f"--window-size=1040,{window_height}",
        file_url
    ]
    subprocess.run(cmd, capture_output=True)
    if os.path.exists(temp_html):
        os.remove(temp_html)
        
    print(f"[+] Đã tạo ảnh code {output_png} (Kích thước: {os.path.getsize(out_abs)} bytes)")
    return out_abs

def main():
    # 1. Snippet CustomMultinomialNB
    code_nb = '''class CustomMultinomialNB:
    """Mô hình phân loại Multinomial Naïve Bayes tự lập trình từ đầu (From Scratch)."""
    def __init__(self, alpha: float = 1.0) -> None:
        self.alpha = float(alpha)               # Hệ số làm mịn Laplace
        self.classes_ = np.array([])
        self.class_log_prior_ = np.array([])    # Prior: log P(C_k)
        self.feature_log_prob_ = np.array([])   # Likelihood: log P(w_i | C_k)
        self.n_features_ = 0

    def fit(self, X: np.ndarray, y: np.ndarray) -> "CustomMultinomialNB":
        X = np.asarray(X, dtype=np.float64)
        n_samples, n_features = X.shape
        self.n_features_ = n_features
        self.classes_ = np.unique(y)
        n_classes = len(self.classes_)

        self.class_log_prior_ = np.zeros(n_classes)
        self.feature_log_prob_ = np.zeros((n_classes, n_features))

        for idx, c in enumerate(self.classes_):
            X_c = X[y == c]
            # 1. Prior: log P(C_k) = log(N_k) - log(N)
            self.class_log_prior_[idx] = np.log(X_c.shape[0]) - np.log(n_samples)

            # 2. Likelihood với Laplace Smoothing:
            count_w_in_c = np.sum(X_c, axis=0)
            total_words_in_c = np.sum(count_w_in_c)
            smoothed_word_count = count_w_in_c + self.alpha
            smoothed_total_words = total_words_in_c + self.alpha * n_features
            self.feature_log_prob_[idx] = np.log(smoothed_word_count) - np.log(smoothed_total_words)
        return self

    def _joint_log_likelihood(self, X: np.ndarray) -> np.ndarray:
        # Tính toán trên không gian log: z = X @ W.T + b (Tránh hoàn toàn tràn số dưới)
        return np.dot(X, self.feature_log_prob_.T) + self.class_log_prior_

    def predict(self, X: np.ndarray) -> np.ndarray:
        jll = self._joint_log_likelihood(X)
        return self.classes_[np.argmax(jll, axis=1)]

    def predict_proba(self, X: np.ndarray) -> np.ndarray:
        # Numerically Stable Softmax (Log-Sum-Exp Trick)
        jll = self._joint_log_likelihood(X)
        max_jll = np.max(jll, axis=1, keepdims=True)
        exp_jll = np.exp(jll - max_jll)
        return exp_jll / np.sum(exp_jll, axis=1, keepdims=True)'''

    capture_code_screenshot(code_nb, "spam_classifier.py - CustomMultinomialNB (Thuật toán cốt lõi)", "screenshot_code_custom_nb.png", 980)

    # 2. Snippet CustomCountVectorizer
    code_vec = '''class CustomCountVectorizer:
    """Bộ trích xuất đặc trưng Túi từ (Bag-of-Words) tự xây dựng - Chống Data Leakage."""
    def __init__(self, min_df: int = 1, max_features: Optional[int] = None) -> None:
        self.min_df = min_df
        self.max_features = max_features
        self.vocabulary_: Dict[str, int] = {}
        self.feature_names_: List[str] = []
        self.is_fitted: bool = False

    def fit(self, raw_documents: List[str]) -> "CustomCountVectorizer":
        doc_counts, term_freqs = {}, {}
        for doc in raw_documents:
            words = doc.split()
            seen = set()
            for w in words:
                term_freqs[w] = term_freqs.get(w, 0) + 1
                if w not in seen:
                    doc_counts[w] = doc_counts.get(w, 0) + 1
                    seen.add(w)
        valid_words = [w for w, c in doc_counts.items() if c >= self.min_df]
        valid_words.sort()
        self.vocabulary_ = {word: idx for idx, word in enumerate(valid_words)}
        self.feature_names_ = valid_words
        self.is_fitted = True
        return self

    def transform(self, raw_documents: List[str]) -> np.ndarray:
        if not self.is_fitted:
            raise ValueError("CustomCountVectorizer chưa được fit!")
        n_samples = len(raw_documents)
        n_features = len(self.vocabulary_)
        matrix = np.zeros((n_samples, n_features), dtype=np.int64)
        for i, doc in enumerate(raw_documents):
            for word in doc.split():
                if word in self.vocabulary_:
                    matrix[i, self.vocabulary_[word]] += 1
        return matrix  # Bỏ qua từ vựng mới OOV một cách an toàn mà không đổi kích thước'''

    capture_code_screenshot(code_vec, "spam_classifier.py - CustomCountVectorizer (Mô hình Túi từ BoW)", "screenshot_code_vectorizer.png", 820)

    # 3. Snippet Preprocessing clean_text
    code_prep = r'''def clean_text(text: Union[str, Any], stopwords: Optional[Set[str]] = None) -> str:
    """Tiền xử lý chuỗi văn bản thô theo chuẩn NLP cho bài toán phân loại email."""
    if stopwords is None:
        stopwords = DEFAULT_STOPWORDS
    if not isinstance(text, str) or not text.strip():
        return ""

    # 1. Chuyển chữ thường
    text = text.lower()
    # 2. Loại bỏ đường dẫn URLs và địa chỉ Email
    text = re.sub(r"https?://\S+|www\.\S+", " ", text)
    text = re.sub(r"\S+@\S+", " ", text)
    # 3. Loại bỏ số điện thoại và chữ số
    text = re.sub(r"\b\d+\b", " ", text)
    # 4. Loại bỏ dấu câu và ký tự đặc biệt
    text = text.translate(str.maketrans("", "", string.punctuation))
    # 5. Tách từ (Tokenization) và lọc Stopwords tiếng Anh
    tokens = text.split()
    filtered_tokens = [
        word for word in tokens
        if word not in stopwords and len(word) > 1 and word.isalpha()
    ]
    return " ".join(filtered_tokens)'''

    capture_code_screenshot(code_prep, "spam_classifier.py - clean_text (Pipeline Tiền xử lý văn bản)", "screenshot_code_clean_text.png", 560)

    # 4. Snippet Explainability & Predict Single
    code_inf = '''def predict_single(email_text: Optional[str], model: CustomMultinomialNB, 
                   vectorizer: CustomCountVectorizer, top_k_words: int = 5) -> Dict[str, Any]:
    """Dự đoán nhãn (Ham/Spam), tính độ tin cậy và giải thích từ khóa qua Log-Odds."""
    if not email_text or not email_text.strip():
        return {"label": "ham", "confidence": 1.0, "status": "warning_empty", "top_words": []}

    cleaned = clean_text(email_text)
    vector = vectorizer.transform([cleaned])
    pred_label = str(model.predict(vector)[0])
    probabilities = model.predict_proba(vector)[0]

    # Trích xuất từ khóa ảnh hưởng (XAI - Explainability qua Log-Odds Ratio)
    word_contributions = []
    active_indices = np.where(vector[0] > 0)[0]
    ham_idx, spam_idx = 0, 1
    for idx in active_indices:
        word = vectorizer.feature_names_[idx]
        log_ratio = model.feature_log_prob_[spam_idx, idx] - model.feature_log_prob_[ham_idx, idx]
        word_contributions.append({
            "word": word,
            "spam_weight": float(log_ratio),
            "leans_to": "SPAM" if log_ratio > 0 else "HAM"
        })
    word_contributions.sort(key=lambda x: abs(x["spam_weight"]), reverse=True)
    return {"label": pred_label, "probabilities": probabilities, "top_words": word_contributions[:top_k_words]}'''

    capture_code_screenshot(code_inf, "spam_classifier.py - predict_single & Explainability (XAI Log-Odds)", "screenshot_code_explainability.png", 640)

if __name__ == "__main__":
    main()
