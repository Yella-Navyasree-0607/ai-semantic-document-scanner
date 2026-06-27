"""
AI SEMANTIC DOCUMENT SCANNER - COMPLETE VERSION
✅ Scans and creates embeddings AT THE SAME TIME
✅ AI Semantic Search (understands meaning)
✅ Opens PDFs at EXACT page using SumatraPDF
✅ Works offline after first run
"""

import os
import tkinter as tk
from tkinter import ttk, messagebox
import threading
import sys
import string
import subprocess
import re

# Import libraries
try:
    import fitz  # PyMuPDF for PDFs
except ImportError:
    os.system("pip install PyMuPDF")
    import fitz

try:
    from docx import Document
except ImportError:
    os.system("pip install python-docx")
    from docx import Document

try:
    import numpy as np
except ImportError:
    os.system("pip install numpy")
    import numpy as np

try:
    from sentence_transformers import SentenceTransformer
    AI_AVAILABLE = True
except ImportError:
    AI_AVAILABLE = False
    print("Run: pip install sentence-transformers")

class AIDocumentScanner:
    def __init__(self, root):
        self.root = root
        self.root.title("AI Document Scanner - Semantic Search")
        self.root.geometry("1300x850")
        self.root.configure(bg='#f0f0f0')
        
        # Data storage
        self.documents = []      # Store document text and metadata
        self.doc_embeddings = [] # Store AI embeddings
        self.scanning = False
        self.total_files = 0
        self.drives = []
        
        # AI Model
        self.model = None
        self.semantic_ready = False
        
        # Find SumatraPDF
        self.sumatra_path = self.find_sumatra()
        
        # Setup UI
        self.setup_ui()
        self.detect_drives()
        
        # Load AI model
        if AI_AVAILABLE:
            self.load_ai_model()
    
    def find_sumatra(self):
        """Find SumatraPDF installation"""
        paths = [
            r"C:\Program Files\SumatraPDF\SumatraPDF.exe",
            r"C:\Program Files (x86)\SumatraPDF\SumatraPDF.exe",
        ]
        for path in paths:
            if os.path.exists(path):
                return path
        return None
    
    def setup_ui(self):
        """Setup user interface"""
        main_frame = tk.Frame(self.root, bg='#f0f0f0')
        main_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=15)
        
        # Title
        title = tk.Label(main_frame, text="🤖 AI POWERED DOCUMENT SCANNER", 
                        font=("Arial", 20, "bold"), fg="#667eea", bg='#f0f0f0')
        title.pack(pady=10)
        
        subtitle = tk.Label(main_frame, 
                          text="Scans & creates AI embeddings simultaneously | Semantic Search | Opens at exact page",
                          font=("Arial", 10), fg="#666", bg='#f0f0f0')
        subtitle.pack()
        
        # Status bars
        status_frame = tk.Frame(main_frame, bg='#f0f0f0')
        status_frame.pack(fill=tk.X, pady=10)
        
        # AI Status
        self.ai_label = tk.Label(status_frame, text="🤖 Loading AI Model...", 
                                  font=("Arial", 10), fg="orange", bg='#f0f0f0')
        self.ai_label.pack(side=tk.LEFT, padx=10)
        
        # Sumatra Status
        if self.sumatra_path:
            sumatra_text = "✅ PDFs open at EXACT page"
            sumatra_color = "green"
        else:
            sumatra_text = "⚠️ Install SumatraPDF for exact page opening"
            sumatra_color = "orange"
        
        sumatra_label = tk.Label(status_frame, text=sumatra_text, 
                                  font=("Arial", 9), fg=sumatra_color, bg='#f0f0f0')
        sumatra_label.pack(side=tk.RIGHT, padx=10)
        
        # Drives
        drives_frame = tk.Frame(main_frame, bg='white', relief=tk.RIDGE, bd=1)
        drives_frame.pack(fill=tk.X, pady=5)
        
        tk.Label(drives_frame, text="📀 Drives:", font=("Arial", 10, "bold"),
                bg='white').pack(side=tk.LEFT, padx=10, pady=5)
        self.drives_label = tk.Label(drives_frame, text="Detecting...", 
                                      font=("Arial", 10), fg="green", bg='white')
        self.drives_label.pack(side=tk.LEFT, padx=5)
        
        # Scan Button
        self.scan_btn = tk.Button(main_frame, text="📁 START SCANNING (One Time)", 
                                  command=self.start_scan, bg="#28a745", fg="white",
                                  font=("Arial", 12, "bold"), padx=30, pady=12)
        self.scan_btn.pack(pady=10)
        
        # Progress Bars
        prog_frame = tk.Frame(main_frame, bg='#f0f0f0')
        prog_frame.pack(fill=tk.X, pady=5)
        
        tk.Label(prog_frame, text="📁 Scan Progress:", bg='#f0f0f0').pack(anchor=tk.W)
        self.scan_progress = ttk.Progressbar(prog_frame, length=800, mode='determinate')
        self.scan_progress.pack(pady=2)
        
        tk.Label(prog_frame, text="🧠 AI Embedding Progress:", bg='#f0f0f0').pack(anchor=tk.W)
        self.embed_progress = ttk.Progressbar(prog_frame, length=800, mode='determinate')
        self.embed_progress.pack(pady=2)
        
        # Status
        self.status_label = tk.Label(main_frame, text="Ready - Click SCAN to start", 
                                     font=("Arial", 10), fg="blue", bg='#f0f0f0')
        self.status_label.pack(pady=5)
        
        # Stats
        stats_frame = tk.Frame(main_frame, bg='#f8f9fa', relief=tk.RIDGE, bd=1)
        stats_frame.pack(fill=tk.X, pady=10)
        
        self.stats_label = tk.Label(stats_frame, text="📊 Documents: 0 | Pages: 0 | Embeddings: 0", 
                                    font=("Arial", 11, "bold"), fg="#667eea", bg='#f8f9fa')
        self.stats_label.pack(side=tk.LEFT, padx=10, pady=8)
        
        self.clear_btn = tk.Button(stats_frame, text="Clear All", 
                                   command=self.clear_all, bg="#dc3545", fg="white",
                                   font=("Arial", 9), padx=15)
        self.clear_btn.pack(side=tk.RIGHT, padx=10)
        
        # Search
        search_frame = tk.LabelFrame(main_frame, text="🔎 SEMANTIC SEARCH", 
                                     font=("Arial", 12, "bold"), bg='white')
        search_frame.pack(fill=tk.X, pady=10)
        
        search_input = tk.Frame(search_frame, bg='white')
        search_input.pack(fill=tk.X, padx=10, pady=10)
        
        self.search_entry = tk.Entry(search_input, font=("Arial", 14))
        self.search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10), ipady=8)
        self.search_entry.bind('<Return>', lambda e: self.search())
        
        self.search_btn = tk.Button(search_input, text="🔍 SEARCH", 
                                    command=self.search, bg="#764ba2", fg="white",
                                    font=("Arial", 11, "bold"), padx=25)
        self.search_btn.pack(side=tk.RIGHT)
        
        # Results
        results_frame = tk.LabelFrame(main_frame, text="📄 RESULTS (Double-click to open)", 
                                      font=("Arial", 12, "bold"), bg='white')
        results_frame.pack(fill=tk.BOTH, expand=True, pady=10)
        
        # Text widget for results (reliable scrolling)
        text_frame = tk.Frame(results_frame, bg='white')
        text_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        self.results_text = tk.Text(text_frame, wrap=tk.WORD, font=("Consolas", 10), 
                                     bg='white', fg='black')
        scrollbar = tk.Scrollbar(text_frame, orient=tk.VERTICAL, command=self.results_text.yview)
        self.results_text.configure(yscrollcommand=scrollbar.set)
        
        self.results_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Configure text tags
        self.results_text.tag_config("title", font=("Arial", 11, "bold"), foreground="#28a745")
        self.results_text.tag_config("preview", font=("Arial", 10), foreground="#333")
        self.results_text.tag_config("meta", font=("Arial", 9), foreground="#888")
        self.results_text.tag_config("error", font=("Arial", 11), foreground="red")
        
        # Bind double-click
        self.results_text.tag_bind("result", "<Double-Button-1>", self.on_result_click)
        
        # Store results
        self.result_items = []
        
        # Bottom status
        bottom = tk.Label(main_frame, text="⚡ Creates embeddings DURING scanning | Semantic search understands meaning", 
                          font=("Arial", 9), fg="gray", bg='#f0f0f0')
        bottom.pack(side=tk.BOTTOM, pady=5)
    
    def detect_drives(self):
        """Detect available drives"""
        self.drives = []
        if sys.platform == 'win32':
            for letter in string.ascii_uppercase:
                drive = f"{letter}:\\"
                if os.path.exists(drive):
                    self.drives.append(drive)
        else:
            self.drives = ['/']
        self.drives_label.config(text=f"{', '.join(self.drives)}")
    
    def load_ai_model(self):
        """Load AI model in background"""
        def load():
            try:
                self.ai_label.config(text="🤖 Downloading/Loading AI Model...", fg="orange")
                self.model = SentenceTransformer('all-MiniLM-L6-v2')
                self.semantic_ready = True
                self.ai_label.config(text="✅ AI Model Ready! Semantic search active", fg="green")
            except Exception as e:
                self.semantic_ready = False
                self.ai_label.config(text=f"❌ AI Error: {str(e)[:30]}", fg="red")
        
        thread = threading.Thread(target=load)
        thread.daemon = True
        thread.start()
    
    def start_scan(self):
        """Start scanning"""
        if self.scanning:
            return
        
        if not self.drives:
            messagebox.showerror("Error", "No drives found!")
            return
        
        response = messagebox.askyesno("Start Scan", 
                                      f"This will scan {len(self.drives)} drive(s).\n\n"
                                      f"✅ Creates AI embeddings DURING scanning\n"
                                      f"⏱️ Time: 5-20 minutes (one time only)\n\n"
                                      f"Continue?")
        
        if not response:
            return
        
        # Reset
        self.documents = []
        self.doc_embeddings = []
        self.result_items = []
        self.results_text.delete(1.0, tk.END)
        
        self.scanning = True
        self.scan_btn.config(state=tk.DISABLED, text="⏳ SCANNING & AI INDEXING...")
        self.search_btn.config(state=tk.DISABLED)
        self.scan_progress['value'] = 0
        self.embed_progress['value'] = 0
        self.scan_progress.config(mode='determinate')
        self.embed_progress.config(mode='determinate')
        
        # Start scanning thread
        thread = threading.Thread(target=self.scan_all_drives)
        thread.daemon = True
        thread.start()
    
    def scan_all_drives(self):
        """Scan all drives"""
        self.total_files = 0
        
        # Count total files first for progress
        for drive in self.drives:
            self.total_files += self.count_files(drive)
        
        if self.total_files == 0:
            self.total_files = 1
        
        self.files_scanned = 0
        
        for drive in self.drives:
            self.update_status(f"Scanning {drive}...")
            self.scan_folder(drive)
        
        self.root.after(0, self.scan_complete)
    
    def count_files(self, folder):
        """Count total files for progress"""
        count = 0
        try:
            for root, dirs, files in os.walk(folder):
                skip = ['Windows', 'System32', 'Program Files', 'Program Files (x86)',
                       '$Recycle.Bin', 'System Volume Information', 'AppData']
                dirs[:] = [d for d in dirs if d not in skip and not d.startswith('.')]
                for file in files:
                    if file.lower().endswith(('.pdf', '.docx')):
                        count += 1
        except:
            pass
        return count
    
    def scan_folder(self, folder):
        """Scan folder recursively"""
        try:
            for root, dirs, files in os.walk(folder):
                skip = ['Windows', 'System32', 'Program Files', 'Program Files (x86)',
                       '$Recycle.Bin', 'System Volume Information', 'AppData', 'tmp', 'temp']
                dirs[:] = [d for d in dirs if d not in skip and not d.startswith('.')]
                
                for file in files:
                    if file.lower().endswith('.pdf'):
                        filepath = os.path.join(root, file)
                        self.process_pdf(filepath)
                        self.files_scanned += 1
                        progress = int((self.files_scanned / self.total_files) * 100)
                        self.root.after(0, lambda p=progress: self.scan_progress.config(value=p))
                    
                    elif file.lower().endswith('.docx'):
                        filepath = os.path.join(root, file)
                        self.process_docx(filepath)
                        self.files_scanned += 1
                        progress = int((self.files_scanned / self.total_files) * 100)
                        self.root.after(0, lambda p=progress: self.scan_progress.config(value=p))
        except:
            pass
    
    def process_pdf(self, filepath):
        """Process PDF - extract text AND create embedding simultaneously"""
        try:
            doc = fitz.open(filepath)
            filename = os.path.basename(filepath)
            folder = os.path.dirname(filepath)
            
            for page_num in range(min(len(doc), 200)):  # Limit to 200 pages
                page = doc[page_num]
                text = page.get_text()
                
                if text and len(text.strip()) > 50:
                    text_short = text[:1500]  # Limit for embedding
                    
                    # Store document
                    doc_index = len(self.documents)
                    self.documents.append({
                        'path': filepath,
                        'name': filename,
                        'folder': folder,
                        'page': page_num + 1,
                        'text': text_short,
                        'type': 'pdf'
                    })
                    
                    # Create embedding IMMEDIATELY (during scan!)
                    if self.semantic_ready and self.model:
                        embedding = self.model.encode(text_short)
                        self.doc_embeddings.append(embedding)
                        
                        # Update embedding progress
                        embed_progress = int((len(self.doc_embeddings) / max(1, len(self.documents))) * 100)
                        self.root.after(0, lambda p=embed_progress: self.embed_progress.config(value=p))
                        self.root.after(0, lambda: self.stats_label.config(
                            text=f"📊 Documents: {len([d for d in self.documents if d.get('page',1)==1])} | Pages: {len(self.documents)} | Embeddings: {len(self.doc_embeddings)}"
                        ))
            
            doc.close()
        except:
            pass
    
    def process_docx(self, filepath):
        """Process Word doc - extract text AND create embedding simultaneously"""
        try:
            doc = Document(filepath)
            filename = os.path.basename(filepath)
            folder = os.path.dirname(filepath)
            
            full_text = []
            for para in doc.paragraphs[:150]:
                if para.text:
                    full_text.append(para.text)
            text = ' '.join(full_text)[:1500]
            
            if text and len(text.strip()) > 50:
                # Store document
                self.documents.append({
                    'path': filepath,
                    'name': filename,
                    'folder': folder,
                    'page': 1,
                    'text': text,
                    'type': 'docx'
                })
                
                # Create embedding IMMEDIATELY (during scan!)
                if self.semantic_ready and self.model:
                    embedding = self.model.encode(text)
                    self.doc_embeddings.append(embedding)
                    
                    # Update embedding progress
                    embed_progress = int((len(self.doc_embeddings) / max(1, len(self.documents))) * 100)
                    self.root.after(0, lambda p=embed_progress: self.embed_progress.config(value=p))
                    self.root.after(0, lambda: self.stats_label.config(
                        text=f"📊 Documents: {len([d for d in self.documents if d.get('page',1)==1])} | Pages: {len(self.documents)} | Embeddings: {len(self.doc_embeddings)}"
                    ))
        except:
            pass
    
    def update_status(self, message):
        self.root.after(0, lambda: self.status_label.config(text=message))
    
    def scan_complete(self):
        """Scan complete"""
        self.scanning = False
        self.scan_btn.config(state=tk.NORMAL, text="📁 START SCANNING (One Time)")
        self.search_btn.config(state=tk.NORMAL)
        
        doc_count = len(set(d['name'] for d in self.documents))
        page_count = len(self.documents)
        
        self.stats_label.config(text=f"📊 Documents: {doc_count} | Pages: {page_count} | Embeddings: {len(self.doc_embeddings)}")
        
        if self.documents:
            self.results_text.insert(tk.END, f"✅ Scan Complete!\n", "title")
            self.results_text.insert(tk.END, f"Found {doc_count} documents with {page_count} pages.\n", "preview")
            self.results_text.insert(tk.END, f"Created {len(self.doc_embeddings)} AI embeddings.\n\n", "preview")
            self.results_text.insert(tk.END, "Type your search query above and click SEARCH.\n", "preview")
            self.status_label.config(text=f"✅ Ready! {doc_count} documents indexed", fg="green")
            self.scan_progress['value'] = 100
            self.embed_progress['value'] = 100
    
    def semantic_search(self, query):
        """AI semantic search using embeddings"""
        if not self.semantic_ready or not self.model or not self.doc_embeddings:
            return None
        
        # Encode query
        query_embedding = self.model.encode(query)
        
        # Calculate similarities
        results = []
        for i, doc_emb in enumerate(self.doc_embeddings):
            similarity = np.dot(query_embedding, doc_emb) / (
                np.linalg.norm(query_embedding) * np.linalg.norm(doc_emb)
            )
            
            if similarity > 0.25:
                doc = self.documents[i]
                results.append({
                    'path': doc['path'],
                    'name': doc['name'],
                    'folder': doc['folder'],
                    'page': doc['page'],
                    'similarity': similarity,
                    'preview': doc['text'][:200].replace('\n', ' '),
                    'type': doc['type']
                })
        
        results.sort(key=lambda x: x['similarity'], reverse=True)
        return results
    
    def exact_search(self, query):
        """Fallback exact keyword search"""
        query_lower = query.lower()
        results = []
        
        for doc in self.documents:
            if query_lower in doc['text'].lower():
                # Find preview
                text_lower = doc['text'].lower()
                index = text_lower.find(query_lower)
                start = max(0, index - 100)
                end = min(len(doc['text']), index + 150)
                preview = doc['text'][start:end].replace('\n', ' ')
                preview = re.sub(r'\s+', ' ', preview)
                
                results.append({
                    'path': doc['path'],
                    'name': doc['name'],
                    'folder': doc['folder'],
                    'page': doc['page'],
                    'similarity': 0,
                    'preview': preview,
                    'type': doc['type']
                })
        
        return results
    
    def search(self):
        """Main search function"""
        query = self.search_entry.get().strip()
        
        if not query:
            messagebox.showwarning("Empty", "Enter search term")
            return
        
        if not self.documents:
            messagebox.showwarning("No Docs", "Please scan first")
            return
        
        # Clear previous results
        self.results_text.delete(1.0, tk.END)
        self.result_items = []
        
        self.status_label.config(text="🔍 Searching...", fg="orange")
        self.root.update()
        
        # Use semantic search if available
        if self.semantic_ready and self.doc_embeddings:
            results = self.semantic_search(query)
            search_type = "AI Semantic"
        else:
            results = self.exact_search(query)
            search_type = "Keyword"
        
        if not results:
            self.results_text.insert(tk.END, f"❌ No results found for '{query}'\n\n", "error")
            self.results_text.insert(tk.END, "Try different words or check spelling.\n", "preview")
            self.status_label.config(text="No results", fg="red")
            return
        
        # Display results
        self.results_text.insert(tk.END, f"🔍 {search_type} Search: Found {len(results)} result(s) for '{query}'\n\n", "title")
        
        for i, result in enumerate(results[:50]):
            start_pos = self.results_text.index(tk.END)
            
            # Relevance score for AI results
            if search_type == "AI Semantic":
                score_text = f" [Relevance: {result['similarity']*100:.1f}%]"
            else:
                score_text = ""
            
            # Document name and page
            self.results_text.insert(tk.END, f"📄 {result['name']}  |  Page {result['page']}{score_text}\n", "title")
            
            # Preview
            preview = result['preview'][:250]
            if len(result['preview']) > 250:
                preview += "..."
            self.results_text.insert(tk.END, f"   {preview}\n", "preview")
            
            # Folder
            folder_short = result['folder'] if len(result['folder']) < 60 else "..." + result['folder'][-57:]
            self.results_text.insert(tk.END, f"   📂 {folder_short}\n\n", "meta")
            
            end_pos = self.results_text.index(tk.END)
            
            # Store for click
            self.result_items.append({
                'start': start_pos,
                'end': end_pos,
                'path': result['path'],
                'page': result['page'],
                'type': result['type'],
                'name': result['name']
            })
            
            # Tag for click
            self.results_text.tag_add("result", start_pos, end_pos)
        
        self.status_label.config(text=f"✅ Found {len(results)} results", fg="green")
    
    def on_result_click(self, event):
        """Handle click on result"""
        index = self.results_text.index(f"@{event.x},{event.y}")
        
        for item in self.result_items:
            if self.results_text.compare(index, ">=", item['start']) and \
               self.results_text.compare(index, "<=", item['end']):
                self.open_document(item)
                break
    
    def open_document(self, item):
        """Open document at exact page"""
        filepath = item['path']
        page = item['page']
        
        if not os.path.exists(filepath):
            messagebox.showerror("Error", "File not found")
            return
        
        if item['type'] == 'pdf':
            # Use SumatraPDF for exact page opening
            if self.sumatra_path and os.path.exists(self.sumatra_path):
                try:
                    subprocess.Popen([self.sumatra_path, "-page", str(page), filepath])
                    messagebox.showinfo("Opened", f"Opened: {item['name']}\n\nPage {page}")
                    return
                except:
                    pass
            
            # Fallback
            os.startfile(filepath)
            messagebox.showinfo("Opened", f"Opened: {item['name']}\n\nPlease go to page {page}")
        else:
            os.startfile(filepath)
            messagebox.showinfo("Opened", f"Opened: {item['name']}")
    
    def clear_all(self):
        """Clear all data"""
        if not self.documents:
            messagebox.showinfo("No Data", "Nothing to clear")
            return
        
        if messagebox.askyesno("Clear", f"Delete {len(self.documents)} pages?"):
            self.documents = []
            self.doc_embeddings = []
            self.result_items = []
            self.results_text.delete(1.0, tk.END)
            self.search_entry.delete(0, tk.END)
            self.stats_label.config(text="📊 Documents: 0 | Pages: 0 | Embeddings: 0")
            self.scan_progress['value'] = 0
            self.embed_progress['value'] = 0
            self.status_label.config(text="Cleared. Scan again.", fg="blue")

def main():
    root = tk.Tk()
    app = AIDocumentScanner(root)
    root.mainloop()

if __name__ == "__main__":
    main()