import os
import datetime
import sqlite3
import io
import re
import tkinter as tk
from tkinter import filedialog
from concurrent.futures import ThreadPoolExecutor
from flask import Flask, request, render_template_string, redirect, url_for, make_response, jsonify
from flask_compress import Compress
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler
from docx import Document as DocxDocument
from PyPDF2 import PdfReader
from pptx import Presentation
from openpyxl import load_workbook

# ===================== CONFIG =====================
DB_FILE = "encyclopedia.db"
# List of problematic file extensions to skip
SKIP_EXTENSIONS = ['.exe', '.dll', '.bin', '.dat', '.zip', '.rar', '.7z', '.tar', '.gz', '.iso', 
                  '.jpg', '.jpeg', '.png', '.gif', '.bmp', '.tif', '.tiff', '.mp3', '.mp4', 
                  '.avi', '.mov', '.wmv', '.flv', '.db', '.mdb', '.accdb', '.pst']
# Maximum file size to index (in MB)
MAX_FILE_SIZE_MB = 50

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
app.config['SESSION_COOKIE_SAMESITE'] = 'Lax'  # Cookie security setting

# Observer for file changes
observer = None
event_handler = None

# Indexing status
indexing_status = {
    "is_indexing": False,
    "total_files": 0,
    "processed_files": 0,
    "indexed_files": 0,
    "skipped_files": 0,
    "error_files": 0
}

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

def should_skip_file(path):
    """Check if a file should be skipped during indexing."""
    # Skip by extension
    ext = os.path.splitext(path)[1].lower()
    if ext in SKIP_EXTENSIONS:
        return True
    
    # Skip by size
    try:
        size_mb = os.path.getsize(path) / (1024 * 1024)  # Convert to MB
        if size_mb > MAX_FILE_SIZE_MB:
            print(f"⚠️ Skipping large file ({size_mb:.1f} MB): {path}")
            return True
    except Exception:
        return True  # Skip if can't determine size
    
    return False

def extract_text(path):
    """Trích xuất văn bản từ các loại tệp tin khác nhau."""
    if should_skip_file(path):
        return ""
        
    ext = os.path.splitext(path)[1].lower()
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
        indexing_status["error_files"] += 1
        print(f"❌ ERROR: Cannot extract {path}: {e}")
        return ""
    return text

def index_file(path, conn):
    """Lập chỉ mục một tệp tin vào CSDL."""
    indexing_status["processed_files"] += 1
    
    # Skip files that should not be indexed
    if should_skip_file(path):
        indexing_status["skipped_files"] += 1
        return
    
    text = extract_text(path)
    if not text.strip():
        indexing_status["skipped_files"] += 1
        return
        
    filetype = os.path.splitext(path)[1].lower().replace(".", "")
    modified = int(os.path.getmtime(path))
    title = os.path.basename(path)

    try:
        conn.execute("""
        INSERT INTO encyclopedia_fts (title, path, content, filetype, modified)
        VALUES (?, ?, ?, ?, ?)
        """, (title, path, text, filetype, modified))
        conn.commit()
        indexing_status["indexed_files"] += 1
        print(f"✅ Indexed: {path}")
    except Exception as e:
        indexing_status["error_files"] += 1
        print(f"❌ ERROR: Cannot index {path}: {e}")

def count_files(root_dir):
    """Count the number of files to be indexed."""
    count = 0
    for root, _, files in os.walk(root_dir):
        for f in files:
            path = os.path.join(root, f)
            if not should_skip_file(path):
                count += 1
    return count

def build_initial_index(root_dir, conn, workers=4):
    """Lập chỉ mục ban đầu với đa luồng."""
    global indexing_status
    
    # Reset indexing status
    indexing_status = {
        "is_indexing": True,
        "total_files": 0,
        "processed_files": 0,
        "indexed_files": 0,
        "skipped_files": 0,
        "error_files": 0
    }
    
    # Count files first to provide progress updates
    print("Counting files to index...")
    indexing_status["total_files"] = count_files(root_dir)
    print(f"Found {indexing_status['total_files']} files to process")
    
    def index_file_safe(path):
        try:
            index_file(path, conn)
        except Exception as e:
            indexing_status["error_files"] += 1
            print(f"❌ ERROR: Cannot index {path}: {e}")

    with ThreadPoolExecutor(max_workers=workers) as executor:
        for root, _, files in os.walk(root_dir):
            for f in files:
                path = os.path.join(root, f)
                executor.submit(index_file_safe, path)
    
    indexing_status["is_indexing"] = False
    print(f"Indexing complete: {indexing_status['indexed_files']} indexed, {indexing_status['skipped_files']} skipped, {indexing_status['error_files']} errors")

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

def stop_watcher():
    """Dừng trình giám sát thư mục."""
    if observer:
        observer.stop()
        observer.join()
        print("Watcher stopped.")

# ===================== SEARCH =====================

def extract_lines_with_keywords(content, keywords):
    """Extract and highlight only lines containing keywords."""
    if not keywords or not content:
        return ""

    # Split keywords and filter out empty ones
    keyword_list = [k.lower() for k in keywords.split() if k.strip()]
    if not keyword_list:
        return content

    # Split content into lines
    lines = content.split('\n')
    matching_lines = []
    
    # Context lines to show before and after matching lines
    context_lines = 0
    
    # Find lines containing any keyword
    for i, line in enumerate(lines):
        line_lower = line.lower()
        found = False
        
        # Check if any keyword is in this line
        for keyword in keyword_list:
            if keyword in line_lower:
                found = True
                break
        
        # If found, add this line and context lines
        if found:
            # Add preceding context lines
            start_idx = max(0, i - context_lines)
            for j in range(start_idx, i):
                if lines[j] not in matching_lines:
                    matching_lines.append(lines[j])
            
            # Add the matching line with highlighted keywords
            highlighted_line = line
            for keyword in keyword_list:
                # Simple string replacement for highlighting
                keyword_pattern = re.escape(keyword)
                
                # Function to replace with highlighted version
                def highlight_match(match):
                    return f"<mark>{match.group(0)}</mark>"
                
                # Apply highlighting with case-insensitive matching
                highlighted_line = re.sub(
                    f"(?i){keyword_pattern}", 
                    highlight_match, 
                    highlighted_line
                )
            
            matching_lines.append(highlighted_line)
            
            # Add following context lines
            end_idx = min(len(lines), i + context_lines + 1)
            for j in range(i + 1, end_idx):
                if lines[j] not in matching_lines:
                    matching_lines.append(lines[j])
    
    # Join the matching lines with line breaks
    return '\n'.join(matching_lines)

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
        row_dict["content"] = extract_lines_with_keywords(row_dict["content"], query)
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
        .result { background: white; margin: 20px 0; padding: 20px; border-radius: 10px; box-shadow: 0 2px 5px rgba(0,0,0,0.1); }
        mark { background-color: yellow; color: black; padding: 0 2px; }
        .directory-info { background: #e9f7fe; padding: 15px; border-radius: 5px; margin-bottom: 15px; display: flex; justify-content: space-between; align-items: center; }
        .title { font-size: 18px; font-weight: bold; margin-bottom: 5px; }
        .path { color: #666; font-size: 14px; margin-bottom: 10px; }
        .content { white-space: pre-wrap; line-height: 1.5; max-height: 300px; overflow-y: auto; padding: 10px; background: #f9f9f9; border-radius: 5px; }
        .search-form { margin: 20px 0; display: flex; align-items: center; }
        input[type="text"] { padding: 8px; width: 60%; border: 1px solid #ddd; border-radius: 4px; margin-right: 10px; }
        input[type="submit"], button { padding: 8px 15px; background: #4285f4; color: white; border: none; border-radius: 4px; cursor: pointer; }
        input[type="submit"]:hover, button:hover { background: #3367d6; }
        button.reset { background: #f44336; margin-left: 10px; }
        button.reset:hover { background: #d32f2f; }
        button.dir-reset { background: #ff9800; }
        button.dir-reset:hover { background: #f57c00; }
        .line { margin: 5px 0; }
        .actions { display: flex; }
        .status-message { padding: 10px; margin: 10px 0; border-radius: 5px; background-color: #e8f5e9; color: #2e7d32; }
        .indexing-status { padding: 10px; margin: 10px 0; border-radius: 5px; background-color: #fff3e0; color: #e65100; }
        .loading-overlay { 
            display: none; 
            position: fixed; 
            top: 0; 
            left: 0; 
            width: 100%; 
            height: 100%; 
            background: rgba(0,0,0,0.7); 
            z-index: 1000; 
            justify-content: center; 
            align-items: center; 
            flex-direction: column;
        }
        .loading-spinner {
            border: 6px solid #f3f3f3;
            border-top: 6px solid #3498db;
            border-radius: 50%;
            width: 50px;
            height: 50px;
            animation: spin 1s linear infinite;
            margin-bottom: 20px;
        }
        .loading-text {
            color: white;
            font-size: 18px;
        }
        @keyframes spin {
            0% { transform: rotate(0deg); }
            100% { transform: rotate(360deg); }
        }
        .progress-container {
            width: 300px;
            background-color: #f1f1f1;
            border-radius: 5px;
            margin: 10px 0;
        }
        .progress-bar {
            height: 20px;
            background-color: #4CAF50;
            border-radius: 5px;
            text-align: center;
            line-height: 20px;
            color: white;
        }
    </style>
    <script>
        // Function to clear all cookies
        function clearAllCookies() {
            const cookies = document.cookie.split(";");
            
            for (let i = 0; i < cookies.length; i++) {
                const cookie = cookies[i];
                const eqPos = cookie.indexOf("=");
                const name = eqPos > -1 ? cookie.substr(0, eqPos) : cookie;
                document.cookie = name + "=;expires=Thu, 01 Jan 1970 00:00:00 GMT;path=/";
            }
        }
        
        // Clear browser cache for this page
        function clearCache() {
            if (window.caches) {
                caches.keys().then(function(names) {
                    for (let name of names) {
                        caches.delete(name);
                    }
                });
            }
        }
        
        // Function to handle directory reset
        function resetDirectory() {
            clearAllCookies();
            clearCache();
            showLoading("Changing directory...");
            document.getElementById('reset-dir-form').submit();
        }
        
        // Function to clear search
        function clearSearch() {
            clearAllCookies();
            clearCache();
            window.location.href = '/clear';
        }
        
        // Show loading overlay
        function showLoading(message) {
            document.getElementById('loading-overlay').style.display = 'flex';
            document.getElementById('loading-text').innerText = message || 'Loading...';
        }
        
        // Hide loading overlay
        function hideLoading() {
            document.getElementById('loading-overlay').style.display = 'none';
        }
        
        // Function to check indexing status
        function checkIndexingStatus() {
            fetch('/indexing_status')
                .then(response => response.json())
                .then(data => {
                    if (data.is_indexing) {
                        const statusDiv = document.getElementById('indexing-status');
                        if (statusDiv) {
                            const progress = data.total_files > 0 ? 
                                Math.round((data.processed_files / data.total_files) * 100) : 0;
                            
                            statusDiv.innerHTML = `
                                <strong>Indexing in progress...</strong><br>
                                Processed: ${data.processed_files} / ${data.total_files} files 
                                (${data.indexed_files} indexed, ${data.skipped_files} skipped, ${data.error_files} errors)
                                <div class="progress-container">
                                    <div class="progress-bar" style="width:${progress}%">${progress}%</div>
                                </div>
                            `;
                            statusDiv.style.display = 'block';
                            
                            // Check again in 2 seconds
                            setTimeout(checkIndexingStatus, 2000);
                        }
                    } else {
                        const statusDiv = document.getElementById('indexing-status');
                        if (statusDiv) {
                            statusDiv.style.display = 'none';
                        }
                    }
                })
                .catch(error => console.error('Error checking indexing status:', error));
        }
        
        // Add event listener to show loading when form is submitted
        document.addEventListener('DOMContentLoaded', function() {
            const searchForm = document.querySelector('.search-form');
            if (searchForm) {
                searchForm.addEventListener('submit', function() {
                    showLoading('Searching...');
                });
            }
            
            // Check indexing status on page load
            checkIndexingStatus();
        });
    </script>
</head>
<body>
    <h1>📚 Encyclopedia Search</h1>
    
    <!-- Loading Overlay -->
    <div id="loading-overlay" class="loading-overlay">
        <div class="loading-spinner"></div>
        <div id="loading-text" class="loading-text">Loading...</div>
    </div>
    
    {% if status_message %}
    <div class="status-message">{{ status_message }}</div>
    {% endif %}
    
    <!-- Indexing Status -->
    <div id="indexing-status" class="indexing-status" style="display: none;"></div>
    
    <div class="directory-info">
        <div><strong>Current Directory:</strong> {{root_dir}}</div>
        <form id="reset-dir-form" action="/reset_dir" method="post">
            <button type="button" onclick="resetDirectory()" class="dir-reset">Change Directory</button>
        </form>
    </div>
    <form method="get" class="search-form">
        <input type="text" name="q" placeholder="Nhập từ khóa..." value="{{query|default('')}}" size="50">
        <input type="submit" value="Search">
        {% if query %}
        <button type="button" onclick="clearSearch()" class="reset">Clear</button>
        {% endif %}
    </form>
    {% if results %}
        <h2>Kết quả: {{ results|length }} file</h2>
        {% for r in results %}
        <div class="result">
            <div class="title">{{r['title']}}</div>
            <div class="path">{{r['path']}}</div>
            <div class="content">{{r['content']|safe}}</div>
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
    status_message = request.args.get("message", "")
    results = search_db(query) if query else []
    return render_template_string(HTML_TEMPLATE, 
                                 query=query, 
                                 results=results, 
                                 root_dir=ROOT_DIR,
                                 status_message=status_message)

@app.route("/clear", methods=["GET"])
def clear_search():
    """Clear search and cookies."""
    response = make_response(redirect(url_for('home', message="Search cleared")))
    
    # Clear all cookies
    for cookie in request.cookies:
        response.delete_cookie(cookie)
    
    # Set cache control headers to prevent caching
    response.headers["Cache-Control"] = "no-cache, no-store, must-revalidate"
    response.headers["Pragma"] = "no-cache"
    response.headers["Expires"] = "0"
    
    return response

@app.route("/reset_dir", methods=["POST"])
def reset_dir():
    global ROOT_DIR, observer, event_handler
    
    # Stop current watcher
    if observer:
        observer.stop()
        observer.join()
    
    # Select new directory
    new_dir = select_root_directory()
    
    # Update ROOT_DIR
    ROOT_DIR = new_dir
    print(f"Directory changed to: {ROOT_DIR}")
    
    # Reinitialize database and index
    init_db()
    conn = sqlite3.connect(DB_FILE)
    
    # Start indexing in a separate thread
    import threading
    indexing_thread = threading.Thread(
        target=build_initial_index,
        args=(ROOT_DIR, conn)
    )
    indexing_thread.daemon = True
    indexing_thread.start()
    
    # Restart watcher with new directory
    observer, event_handler = start_watcher(ROOT_DIR)
    
    # Create response with redirect
    response = make_response(redirect(url_for('home', message=f"Directory changed to: {ROOT_DIR}")))
    
    # Clear all cookies
    for cookie in request.cookies:
        response.delete_cookie(cookie)
    
    # Set cache control headers
    response.headers["Cache-Control"] = "no-cache, no-store, must-revalidate"
    response.headers["Pragma"] = "no-cache"
    response.headers["Expires"] = "0"
    
    return response

@app.route("/indexing_status", methods=["GET"])
def get_indexing_status():
    """Return the current indexing status as JSON."""
    return jsonify(indexing_status)

# ===================== MAIN =====================
if __name__ == "__main__":
    if not os.path.exists(DB_FILE) or os.path.getsize(DB_FILE) == 0:
        print("💡 Database file not found or empty. Initializing...")
        init_db()
        conn = sqlite3.connect(DB_FILE)
        
        # Start indexing in a separate thread
        import threading
        indexing_thread = threading.Thread(
            target=build_initial_index,
            args=(ROOT_DIR, conn)
        )
        indexing_thread.daemon = True
        indexing_thread.start()
    else:
        conn = sqlite3.connect(DB_FILE)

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