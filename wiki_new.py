import os
import datetime
import sqlite3
import io
import tkinter as tk
from tkinter import filedialog
from concurrent.futures import ThreadPoolExecutor
from flask import Flask, request, render_template_string
from flask_compress import Compress
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler
from docx import Document as DocxDocument
from PyPDF2 import PdfReader
from pptx import Presentation
from openpyxl import load_workbook

# ===================== CONFIG =====================
DB_FILE = "encyclopedia.db"

# Function to select ROOT_DIR via file browser
def select_root_directory():
    root = tk.Tk()
    root.withdraw()  # Hide the main window
    root.attributes('-topmost', True)  # Bring the dialog to the front
    folder_path = filedialog.askdirectory(title="Select Root Directory for Encyclopedia")
    root.destroy()
    if not folder_path:  # If user cancels selection
        print("No directory selected. Using default directory.")
        return r"\\qty-d0e0nas\D0E3\Project Document\Monitor\ASUS\2025"
    return folder_path

# Get ROOT_DIR from user selection
ROOT_DIR = select_root_directory()
print(f"Selected directory: {ROOT_DIR}")

app = Flask(__name__)
Compress(app)  # Kích hoạt nén dữ liệu để tăng tốc độ phản hồi

# ===================== DATABASE & INDEXING =====================

def init_db():
    """Khởi tạo cơ sở dữ liệu, tạo bảng FTS5 để tìm kiếm toàn văn."""
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("DROP TABLE IF EXISTS encyclopedia_fts")
    c.execute("""
        CREATE VIRTUAL TABLE encyclopedia_fts
        USING fts5(title, path, content, filetype UNINDEXED, modified UNINDEXED);
    """)
    conn.commit()
    conn.close()
    print("✅ Database initialized.")

def extract_text(path):
    """Trích xuất văn bản từ các loại tệp tin khác nhau."""
    ext = os.path.splitext(path)[-1].lower()
    text = ""
    try:
        if ext == ".pdf":
            reader = PdfReader(path)
            text = "\n".join(page.extract_text() or "" for page in reader.pages)
        elif ext == ".docx":
            doc = DocxDocument(path)
            text = "\n".join(p.text for p in doc.paragraphs)
        elif ext == ".pptx":
            prs = Presentation(path)
            texts = []
            for slide in prs.slides:
                for shape in slide.shapes:
                    if hasattr(shape, "text"):
                        texts.append(shape.text)
            text = "\n".join(texts)
        elif ext == ".xlsx":
            wb = load_workbook(path, data_only=True)
            texts = []
            for sheet in wb.worksheets:
                for row in sheet.iter_rows(values_only=True):
                    texts.extend(str(cell) for cell in row if cell)
            text = "\n".join(texts)
        elif ext in [".txt", ".md"]:
            with open(path, "r", encoding="utf-8", errors="ignore") as f:
                text = "\n".join(line.strip() for line in f)
    except Exception as e:
        print(f"❌ ERROR: Cannot extract {path}: {e}")
        return ""
    return text

def index_file(path, conn):
    """Lập chỉ mục một tệp tin vào CSDL."""
    text = extract_text(path)
    if not text.strip():
        return
    filetype = os.path.splitext(path)[-1].lower().replace(".", "")
    modified = int(os.path.getmtime(path))
    title = os.path.basename(path)

    conn.execute("""
    INSERT INTO encyclopedia_fts (title, path, content, filetype, modified)
    VALUES (?, ?, ?, ?, ?)
    """, (title, path, text, filetype, modified))
    conn.commit()
    print(f"✅ Indexed: {path}")

def build_initial_index(root_dir, conn, workers=4):
    """Lập chỉ mục ban đầu với đa luồng."""
    def index_file_safe(path):
        try:
            index_file(path, conn)
        except Exception as e:
            print(f"❌ ERROR: Cannot index {path}: {e}")

    with ThreadPoolExecutor(max_workers=workers) as executor:
        for root, _, files in os.walk(root_dir):
            for f in files:
                path = os.path.join(root, f)
                executor.submit(index_file_safe, path)

# ===================== AUTO UPDATE (watchdog) =====================

class FileWatcher(FileSystemEventHandler):
    """Xử lý sự kiện khi có thay đổi trong thư mục."""
    def __init__(self):
        self.batch = set()

    def on_modified(self, event):
        if not event.is_directory:
            self.batch.add(event.src_path)

    def on_created(self, event):
        if not event.is_directory:
            self.batch.add(event.src_path)

    def on_deleted(self, event):
        if not event.is_directory:
            self.batch.add(event.src_path)

    def process_batch(self):
        conn = sqlite3.connect(DB_FILE)
        for path in self.batch:
            try:
                conn.execute("DELETE FROM encyclopedia_fts WHERE path = ?", (path,))
                index_file(path, conn)
            except Exception as e:
                print(f"❌ ERROR: {e}")
        conn.commit()
        conn.close()
        self.batch.clear()

def start_watcher(watch_dir):
    """Khởi động trình giám sát thư mục."""
    event_handler = FileWatcher()
    observer = Observer()
    observer.schedule(event_handler, watch_dir, recursive=True)
    observer.start()
    return observer, event_handler

# ===================== SEARCH =====================

def highlight_keywords(content, keywords):
    """Làm nổi bật từ khóa trong nội dung và chỉ giữ lại các dòng chứa từ khóa."""
    if not keywords:
        return content

    lines = content.split("\n")
    highlighted_lines = []

    for line in lines:
        for keyword in keywords.split():
            if keyword.lower() in line.lower():
                for k in keywords.split():
                    line = line.replace(k, f"<mark>{k}</mark>")
                    line = line.replace(k.capitalize(), f"<mark>{k.capitalize()}</mark>")
                    line = line.replace(k.upper(), f"<mark>{k.upper()}</mark>")
                highlighted_lines.append(line)
                break
    return "\n".join(highlighted_lines)

def search_db(query, filetype=None, from_date=None, to_date=None):
    """Tìm kiếm trong cơ sở dữ liệu dựa trên các tham số."""
    conn = sqlite3.connect(DB_FILE)
    conn.row_factory = sqlite3.Row
    c = conn.cursor()

    sql = """
    SELECT title, path, content, filetype, modified
    FROM encyclopedia_fts
    WHERE 1=1
    """
    params = []

    if query:
        sql += " AND content MATCH ?"
        params.append(query)
    if filetype:
        sql += " AND filetype = ?"
        params.append(filetype)
    if from_date:
        ts = int(datetime.datetime.strptime(from_date, "%Y-%m-%d").timestamp())
        sql += " AND modified >= ?"
        params.append(ts)
    if to_date:
        ts = int(datetime.datetime.strptime(to_date, "%Y-%m-%d").timestamp())
        sql += " AND modified <= ?"
        params.append(ts)

    sql += " ORDER BY modified DESC LIMIT 100"
    c.execute(sql, params)
    rows = c.fetchall()
    conn.close()

    results = []
    for row in rows:
        row_dict = dict(row)
        row_dict["content"] = highlight_keywords(row_dict["content"], query)
        results.append(row_dict)

    return results

# ===================== FLASK UI =====================

HTML_TEMPLATE = """
<!DOCTYPE html>
<html>
<head>
    <title>📚 Encyclopedia Search</title>
    <style>
        body { font-family: Arial, sans-serif; margin: 40px; background: #f9f9f9; }
        .result { background: white; margin: 10px 0; padding: 15px; border-radius: 10px; }
        mark { background-color: yellow; color: black; }
        .directory-info { background: #e9f7fe; padding: 10px; border-radius: 5px; margin-bottom: 15px; }
    </style>
</head>
<body>
    <h1>📚 Encyclopedia Search</h1>
    <div class="directory-info">
        <strong>Current Directory:</strong> {{root_dir}}
    </div>
    <form method="get">
        <input type="text" name="q" placeholder="Nhập từ khóa..." value="{{query|default('')}}" size="50">
        <input type="submit" value="Search">
    </form>
    {% if results %}
        <h2>Kết quả: {{ results|length }} file</h2>
        {% for r in results %}
        <div class="result">
            <div><strong>{{r['title']}}</strong></div>
            <div>{{r['path']}}</div>
            <div>{{r['content']|safe}}</div>
        </div>
        {% endfor %}
    {% elif query %}
        <p>❌ Không tìm thấy kết quả nào.</p>
    {% endif %}
</body>
</html>
"""

@app.route("/", methods=["GET"])
def home():
    query = request.args.get("q", "").strip()
    results = search_db(query) if query else []
    return render_template_string(HTML_TEMPLATE, query=query, results=results, root_dir=ROOT_DIR)

# ===================== MAIN =====================
if __name__ == "__main__":
    if not os.path.exists(DB_FILE) or os.path.getsize(DB_FILE) == 0:
        print("💡 Database file not found or empty. Initializing...")
        init_db()
        conn = sqlite3.connect(DB_FILE)
        build_initial_index(ROOT_DIR, conn)
        conn.close()

    observer, event_handler = start_watcher(ROOT_DIR)

    print("\n🚀 Encyclopedia running at http://127.0.0.1:5000")
    print(f"🔍 Indexing directory: {ROOT_DIR}")
    print("Press Ctrl+C to stop.")
    try:
        app.run(debug=True, port=5000, use_reloader=False)
    except KeyboardInterrupt:
        observer.stop()
        observer.join()
        print("\n👋 Application stopped.")