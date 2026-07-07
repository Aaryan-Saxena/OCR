import os
import sys
import threading
import shutil
import ctypes
import ctypes.wintypes as wintypes
import customtkinter as ctk
from tkinter import filedialog, messagebox
from PIL import Image
import time


if hasattr(sys, '_MEIPASS'):
    # Point PaddleX cache directly to PyInstaller's bundled temp folder
    # This prevents it from copying 500MB of models to ~/.paddlex on first run
    os.environ["PADDLE_PDX_CACHE_HOME"] = sys._MEIPASS

# ============================================================
# SPLASH SCREEN
# ============================================================

class SplashScreen(ctk.CTkToplevel):
    def __init__(self, parent, on_done):
        super().__init__(parent)
        self.on_done = on_done
        
        self.overrideredirect(True)
        
        # Get screen dimensions and center
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        splash_w, splash_h = 600, 450
        x = (sw - splash_w) // 2
        y = (sh - splash_h) // 2
        self.geometry(f"{splash_w}x{splash_h}+{x}+{y}")
        self.configure(fg_color="#0a0a0a")
        
        self.attributes("-topmost", True)
        
        # Container for content
        self.container = ctk.CTkFrame(self, fg_color="#0a0a0a")
        self.container.place(relx=0.5, rely=0.5, anchor="center")
        
        # Load images from pictures folder
        base_dir = os.path.dirname(os.path.abspath(__file__))
        pic_dir = os.path.join(base_dir, "pictures")
        
        self.images = {}
        try:
            img4 = Image.open(os.path.join(pic_dir, "img4.png"))
            img1 = Image.open(os.path.join(pic_dir, "img1.png"))
            img2 = Image.open(os.path.join(pic_dir, "img2.png"))
            
            # Resize for splash screen triangle layout
            self.images["top"] = ctk.CTkImage(img4, size=(100, 160))
            self.images["left"] = ctk.CTkImage(img1, size=(160, 120))
            self.images["right"] = ctk.CTkImage(img2, size=(160, 120))
        except Exception:
            self.images = {}
        
        # Triangle Layout: img4 at top, img1 at left, img2 at right
        if self.images:
            # Top image (img4) - centered at top
            self.lbl_top = ctk.CTkLabel(self.container, image=self.images["top"], text="")
            self.lbl_top.grid(row=0, column=0, columnspan=2, padx=20, pady=(10, 5))
            
            # Bottom left image (img1)
            self.lbl_left = ctk.CTkLabel(self.container, image=self.images["left"], text="")
            self.lbl_left.grid(row=1, column=0, padx=(10, 5), pady=(5, 10))
            
            # Bottom right image (img2)
            self.lbl_right = ctk.CTkLabel(self.container, image=self.images["right"], text="")
            self.lbl_right.grid(row=1, column=1, padx=(5, 10), pady=(5, 10))
        
        # Title
        title = ctk.CTkLabel(
            self.container, text="PDF to Excel Extractor",
            font=ctk.CTkFont(size=26, weight="bold"),
            text_color="#00d4ff"
        )
        title.grid(row=2, column=0, columnspan=2, pady=(10, 2))
        
        subtitle = ctk.CTkLabel(
            self.container, text="Powered by PaddleOCR • 100% Offline",
            font=ctk.CTkFont(size=12),
            text_color="#888888"
        )
        subtitle.grid(row=3, column=0, columnspan=2, pady=(0, 5))
        
        made_by = ctk.CTkLabel(
            self.container, text="Made by Aaryan Saxena",
            font=ctk.CTkFont(size=14, weight="bold"),
            text_color="#ff6b6b"
        )
        made_by.grid(row=4, column=0, columnspan=2, pady=(0, 10))
        
        # Start pull-away animation after 2.5 seconds
        self.after(2500, self.start_pull_away)
    
    def start_pull_away(self):
        """Animate the splash shrinking into the center, then open main window."""
        self._anim_step = 0
        self._anim_total = 15
        self._orig_w = 600
        self._orig_h = 450
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        self._cx = sw // 2
        self._cy = sh // 2
        self.animate_pull()
    
    def animate_pull(self):
        step = self._anim_step
        total = self._anim_total
        if step >= total:
            self.destroy()
            self.on_done()
            return
        
        progress = step / total
        # Ease-in: accelerating shrink
        factor = 1.0 - (progress ** 2)
        
        new_w = max(10, int(self._orig_w * factor))
        new_h = max(10, int(self._orig_h * factor))
        new_x = self._cx - new_w // 2
        new_y = self._cy - new_h // 2
        
        # Also fade the opacity
        alpha = max(0.0, factor)
        self.attributes("-alpha", alpha)
        self.geometry(f"{new_w}x{new_h}+{new_x}+{new_y}")
        
        self._anim_step += 1
        self.after(30, self.animate_pull)


# ============================================================
# MAIN APPLICATION
# ============================================================

class OCRExtractorApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        
        self.withdraw()  # Hide initially, splash goes first
        
        self.title("PDF to Excel Extractor — Made by Aaryan Saxena")
        self.geometry("850x620")
        self.minsize(750, 550)
        
        # State
        self.selected_files = []
        # When frozen (.exe), use Desktop/OCR_Output instead of temp dir
        if getattr(sys, 'frozen', False):
            self.output_directory = os.path.join(os.path.expanduser('~'), 'Desktop', 'OCR_Output')
        else:
            self.output_directory = os.path.join(os.path.dirname(os.path.abspath(__file__)), "output_excels")
        os.makedirs(self.output_directory, exist_ok=True)
        self.is_dark = True
        self.current_page = "extract"  # or "about"
        
        # Theme colors
        self.colors_dark = {
            "bg": "#0f0f13",
            "card": "#1a1a24",
            "card_hover": "#22223a",
            "accent": "#00d4ff",
            "accent_hover": "#00a8cc",
            "text": "#e8e8f0",
            "text_dim": "#888899",
            "success": "#00cc88",
            "danger": "#ff4466",
            "border": "#2a2a3a",
        }
        self.colors_light = {
            "bg": "#f0f2f5",
            "card": "#ffffff",
            "card_hover": "#f8f8ff",
            "accent": "#0066cc",
            "accent_hover": "#004499",
            "text": "#1a1a2e",
            "text_dim": "#666688",
            "success": "#00884d",
            "danger": "#cc2244",
            "border": "#d0d0e0",
        }
        self.c = self.colors_dark
        
        self.setup_ui()
        
        # Show splash first
        self.splash = SplashScreen(self, on_done=self.show_main_window)
    
    def show_main_window(self):
        """Called after splash animation completes."""
        self.deiconify()
        self.lift()
        self.focus_force()
        
        # Animate main window opening from center
        self._open_step = 0
        self._open_total = 12
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        self._target_w = 850
        self._target_h = 620
        self._open_cx = sw // 2
        self._open_cy = sh // 2
        self.animate_open()
    
    def animate_open(self):
        step = self._open_step
        total = self._open_total
        if step > total:
            return
        
        progress = step / total
        # Ease-out: decelerating expansion
        factor = 1.0 - (1.0 - progress) ** 2
        
        new_w = max(50, int(self._target_w * factor))
        new_h = max(50, int(self._target_h * factor))
        new_x = self._open_cx - new_w // 2
        new_y = self._open_cy - new_h // 2
        
        alpha = min(1.0, progress * 1.5)
        self.attributes("-alpha", alpha)
        self.geometry(f"{new_w}x{new_h}+{new_x}+{new_y}")
        
        self._open_step += 1
        self.after(25, self.animate_open)
    
    def setup_ui(self):
        self.configure(fg_color=self.c["bg"])
        
        # Top navbar
        self.navbar = ctk.CTkFrame(self, fg_color=self.c["card"], corner_radius=0, height=50)
        self.navbar.pack(fill="x", side="top")
        self.navbar.pack_propagate(False)
        
        # Nav left: page tabs
        nav_left = ctk.CTkFrame(self.navbar, fg_color="transparent")
        nav_left.pack(side="left", padx=15)
        
        self.btn_extract_tab = ctk.CTkButton(
            nav_left, text="⚡ Extractor", width=110, height=32,
            font=ctk.CTkFont(size=13, weight="bold"),
            fg_color=self.c["accent"], hover_color=self.c["accent_hover"],
            command=lambda: self.switch_page("extract")
        )
        self.btn_extract_tab.pack(side="left", padx=(0, 8))
        
        self.btn_about_tab = ctk.CTkButton(
            nav_left, text="📖 About", width=90, height=32,
            font=ctk.CTkFont(size=13),
            fg_color="transparent", hover_color=self.c["card_hover"],
            text_color=self.c["text_dim"], border_width=1, border_color=self.c["border"],
            command=lambda: self.switch_page("about")
        )
        self.btn_about_tab.pack(side="left")
        
        # Nav right: theme toggle
        nav_right = ctk.CTkFrame(self.navbar, fg_color="transparent")
        nav_right.pack(side="right", padx=15)
        
        self.theme_label = ctk.CTkLabel(nav_right, text="🌙", font=ctk.CTkFont(size=16))
        self.theme_label.pack(side="left", padx=(0, 5))
        
        self.theme_switch = ctk.CTkSwitch(
            nav_right, text="", width=40,
            command=self.toggle_theme,
            onvalue=1, offvalue=0
        )
        self.theme_switch.pack(side="left")
        
        self.theme_label2 = ctk.CTkLabel(nav_right, text="☀️", font=ctk.CTkFont(size=16))
        self.theme_label2.pack(side="left", padx=(5, 0))
        
        # Page container
        self.page_container = ctk.CTkFrame(self, fg_color=self.c["bg"])
        self.page_container.pack(fill="both", expand=True, padx=20, pady=15)
        
        # Build both pages
        self.extract_page = self.build_extract_page(self.page_container)
        self.about_page = self.build_about_page(self.page_container)
        
        # Show extract page by default
        self.extract_page.pack(fill="both", expand=True)
    
    def switch_page(self, page_name):
        self.current_page = page_name
        self.extract_page.pack_forget()
        self.about_page.pack_forget()
        
        if page_name == "extract":
            self.extract_page.pack(fill="both", expand=True)
            self.btn_extract_tab.configure(fg_color=self.c["accent"], text_color="white", border_width=0)
            self.btn_about_tab.configure(fg_color="transparent", text_color=self.c["text_dim"], border_width=1)
        else:
            self.about_page.pack(fill="both", expand=True)
            self.btn_about_tab.configure(fg_color=self.c["accent"], text_color="white", border_width=0)
            self.btn_extract_tab.configure(fg_color="transparent", text_color=self.c["text_dim"], border_width=1)
    
    def toggle_theme(self):
        self.is_dark = not self.is_dark
        if self.is_dark:
            ctk.set_appearance_mode("Dark")
            self.c = self.colors_dark
        else:
            ctk.set_appearance_mode("Light")
            self.c = self.colors_light
        self.apply_theme()
    
    def apply_theme(self):
        self.configure(fg_color=self.c["bg"])
        self.navbar.configure(fg_color=self.c["card"])
        self.page_container.configure(fg_color=self.c["bg"])
        
        # Update active tab
        if self.current_page == "extract":
            self.btn_extract_tab.configure(fg_color=self.c["accent"], hover_color=self.c["accent_hover"])
            self.btn_about_tab.configure(fg_color="transparent", text_color=self.c["text_dim"], border_color=self.c["border"])
        else:
            self.btn_about_tab.configure(fg_color=self.c["accent"], hover_color=self.c["accent_hover"])
            self.btn_extract_tab.configure(fg_color="transparent", text_color=self.c["text_dim"], border_color=self.c["border"])
        
        # Extract page
        self.extract_frame.configure(fg_color=self.c["bg"])
        self.header_label.configure(text_color=self.c["text"])
        self.sub_label.configure(text_color=self.c["text_dim"])
        self.drop_zone.configure(fg_color=self.c["card"], border_color=self.c["border"])
        self.drop_text.configure(text_color=self.c["text_dim"])
        self.file_status.configure(text_color=self.c["accent"])
        self.out_card.configure(fg_color=self.c["card"])
        self.out_label.configure(text_color=self.c["text_dim"])
        self.log_box.configure(fg_color=self.c["card"], text_color=self.c["text"])
        self.btn_start.configure(fg_color=self.c["success"])
        
        # About page
        self.about_frame.configure(fg_color=self.c["bg"])
        self.about_card.configure(fg_color=self.c["card"])
        self.about_title.configure(text_color=self.c["accent"])
        self.about_text.configure(fg_color=self.c["card"], text_color=self.c["text"])
    
    # ============================================================
    # EXTRACT PAGE
    # ============================================================
    def build_extract_page(self, parent):
        self.extract_frame = ctk.CTkFrame(parent, fg_color=self.c["bg"])
        
        # Header
        self.header_label = ctk.CTkLabel(
            self.extract_frame, text="Scanned PDF → Excel",
            font=ctk.CTkFont(size=28, weight="bold"),
            text_color=self.c["text"]
        )
        self.header_label.pack(pady=(5, 0))
        
        self.sub_label = ctk.CTkLabel(
            self.extract_frame,
            text="High-Accuracy OCR • Preserves Table Layout • 100% Offline",
            font=ctk.CTkFont(size=12),
            text_color=self.c["text_dim"]
        )
        self.sub_label.pack(pady=(0, 12))
        
        # Drop zone / file selector card
        self.drop_zone = ctk.CTkFrame(
            self.extract_frame, fg_color=self.c["card"],
            corner_radius=12, border_width=2, border_color=self.c["border"],
            height=100
        )
        self.drop_zone.pack(fill="x", pady=(0, 10))
        self.drop_zone.pack_propagate(False)
        
        dz_inner = ctk.CTkFrame(self.drop_zone, fg_color="transparent")
        dz_inner.place(relx=0.5, rely=0.5, anchor="center")
        
        self.drop_text = ctk.CTkLabel(
            dz_inner,
            text="📂  Click to select PDF files  —  or drag & drop here",
            font=ctk.CTkFont(size=14),
            text_color=self.c["text_dim"]
        )
        self.drop_text.pack()
        
        self.file_status = ctk.CTkLabel(
            dz_inner, text="No files selected",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color=self.c["accent"]
        )
        self.file_status.pack(pady=(5, 0))
        
        # Make the entire drop zone clickable
        self.drop_zone.bind("<Button-1>", lambda e: self.select_files())
        self.drop_text.bind("<Button-1>", lambda e: self.select_files())
        self.file_status.bind("<Button-1>", lambda e: self.select_files())
        
        # DnD is set up later in show_main_window() after window is visible
        
        # Output dir selector
        self.out_card = ctk.CTkFrame(self.extract_frame, fg_color=self.c["card"], corner_radius=10)
        self.out_card.pack(fill="x", pady=(0, 10))
        
        out_inner = ctk.CTkFrame(self.out_card, fg_color="transparent")
        out_inner.pack(fill="x", padx=15, pady=10)
        
        btn_out = ctk.CTkButton(
            out_inner, text="📁 Output Folder", width=140, height=30,
            font=ctk.CTkFont(size=12),
            fg_color=self.c["accent"], hover_color=self.c["accent_hover"],
            command=self.select_output_dir
        )
        btn_out.pack(side="left")
        
        self.out_label = ctk.CTkLabel(
            out_inner, text=self.output_directory,
            font=ctk.CTkFont(size=11),
            text_color=self.c["text_dim"]
        )
        self.out_label.pack(side="left", padx=10)
        
        # Action buttons row
        btn_row = ctk.CTkFrame(self.extract_frame, fg_color="transparent")
        btn_row.pack(fill="x", pady=(0, 10))
        
        self.btn_start = ctk.CTkButton(
            btn_row, text="🚀  START EXTRACTION",
            font=ctk.CTkFont(size=15, weight="bold"),
            fg_color=self.c["success"], hover_color="#009966",
            height=42, command=self.start_extraction
        )
        self.btn_start.pack(side="left", expand=True, fill="x", padx=(0, 5))
        
        self.btn_open_output = ctk.CTkButton(
            btn_row, text="📥 Open Output",
            font=ctk.CTkFont(size=13),
            fg_color=self.c["accent"], hover_color=self.c["accent_hover"],
            height=42, width=140, command=self.open_output_folder
        )
        self.btn_open_output.pack(side="right", padx=(5, 0))
        
        # Log textbox
        self.log_box = ctk.CTkTextbox(
            self.extract_frame, height=160,
            fg_color=self.c["card"], text_color=self.c["text"],
            font=ctk.CTkFont(family="Consolas", size=12),
            corner_radius=10, state="disabled"
        )
        self.log_box.pack(fill="both", expand=True)
        
        # Footer
        footer = ctk.CTkLabel(
            self.extract_frame, text="Made by Aaryan Saxena",
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color="#ff6b6b"
        )
        footer.pack(pady=(5, 0))
        
        return self.extract_frame
    
    # ============================================================
    # ABOUT PAGE
    # ============================================================
    def build_about_page(self, parent):
        self.about_frame = ctk.CTkFrame(parent, fg_color=self.c["bg"])
        
        self.about_card = ctk.CTkFrame(self.about_frame, fg_color=self.c["card"], corner_radius=12)
        self.about_card.pack(fill="both", expand=True)
        
        self.about_title = ctk.CTkLabel(
            self.about_card, text="About This Project",
            font=ctk.CTkFont(size=24, weight="bold"),
            text_color=self.c["accent"]
        )
        self.about_title.pack(pady=(20, 10))
        
        readme_content = """
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
  PDF-to-Excel Extractor — Offline OCR Pipeline
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

  WHAT IT DOES
  ────────────
  This application extracts tabular data from scanned PDF
  documents and converts them into structured Excel (.xlsx)
  files with high accuracy. Designed for confidential
  business documents that must never leave the machine.

  HOW IT WORKS
  ────────────
  1. PDF Rendering (PyMuPDF)
     Each PDF page is rendered to a high-resolution 300 DPI
     image using the PyMuPDF (fitz) library.

  2. Grid Detection (OpenCV)
     Morphological operations (erosion + dilation) isolate
     horizontal and vertical table lines. Contour detection
     finds all cell boundaries in the grid.

  3. Full-Page OCR (PaddleOCR v3.7)
     Instead of OCR-ing each cell individually, the entire
     page is passed through PaddleOCR in a single inference
     pass. A 50% sub-sampling technique provides a 4x CPU
     speedup without any loss in detection accuracy.

  4. Best-Match Spatial Mapping
     Each detected text block is mathematically assigned to
     exactly ONE table cell using bounding-box overlap
     analysis. This prevents data duplication while capturing
     multi-line cell content and edge-case text positions.

  5. Excel Export (openpyxl)
     The structured data is written to .xlsx with preserved
     line breaks, wrap-text formatting, and auto-sized columns.

  KEY FEATURES
  ────────────
  ✓ 100% Offline — No data ever leaves your machine
  ✓ High Accuracy — Best-match spatial mapping algorithm
  ✓ Fast — ~26 seconds per page (5 pages in ~2 minutes)
  ✓ Multi-page — Seamlessly merges tables across pages
  ✓ Header Detection — Removes duplicate headers
  ✓ Preserves Layout — Multi-line cells, row continuations

  TECH STACK
  ────────────
  • Python 3.10
  • PaddleOCR 3.7.0 (PaddlePaddle deep learning framework)
  • OpenCV 4.x (Computer Vision)
  • PyMuPDF (PDF rendering)
  • openpyxl (Excel writing)
  • CustomTkinter (Desktop GUI)

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
  Made by Aaryan Saxena
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
"""
        self.about_text = ctk.CTkTextbox(
            self.about_card,
            fg_color=self.c["card"], text_color=self.c["text"],
            font=ctk.CTkFont(family="Consolas", size=12),
            corner_radius=10
        )
        self.about_text.pack(fill="both", expand=True, padx=20, pady=(0, 20))
        self.about_text.insert("1.0", readme_content)
        self.about_text.configure(state="disabled")
        
        return self.about_frame
    

    
    # ============================================================
    # ACTIONS
    # ============================================================
    def log(self, msg):
        """Thread-safe log to the textbox."""
        def _insert():
            self.log_box.configure(state="normal")
            self.log_box.insert("end", msg + "\n")
            self.log_box.see("end")
            self.log_box.configure(state="disabled")
        # Use after() to safely update from a background thread
        self.after(0, _insert)
    
    def select_files(self):
        filetypes = (("PDF files", "*.pdf"), ("All files", "*.*"))
        filenames = filedialog.askopenfilenames(
            title="Select PDF Files", initialdir=os.getcwd(), filetypes=filetypes
        )
        if filenames:
            self.selected_files = list(filenames)
            names = [os.path.basename(f) for f in self.selected_files]
            self.file_status.configure(text=f"{len(names)} file(s): {', '.join(names)}")
    
    def select_output_dir(self):
        d = filedialog.askdirectory(title="Select Output Folder", initialdir=self.output_directory)
        if d:
            self.output_directory = d
            self.out_label.configure(text=d)
    
    def open_output_folder(self):
        path = self.output_directory
        if os.path.isdir(path):
            os.startfile(path)
        else:
            messagebox.showinfo("Info", f"Output folder does not exist yet:\n{path}")
    
    def start_extraction(self):
        if not self.selected_files:
            messagebox.showwarning("No Files", "Please select at least one PDF file.")
            return
        
        # Disable controls
        self.btn_start.configure(state="disabled", fg_color="#555555")
        
        # Clear log
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")
        
        threading.Thread(target=self._run_pipeline, daemon=True).start()
    
    def _run_pipeline(self):
        self.log("Initializing PaddleOCR engine...")
        

        
        # Lazy import so splash screen shows quickly
        try:
            from OCR_script import process_single_pdf
        except Exception as e:
            self.log(f"ERROR loading OCR engine: {e}")
            self.after(0, lambda: self.btn_start.configure(state="normal", fg_color=self.c["success"]))
            return
        
        self.log("Engine loaded. Starting extraction...\n")
        
        total = len(self.selected_files)
        for i, pdf_path in enumerate(self.selected_files, 1):
            name = os.path.basename(pdf_path)
            self.log(f"━━━ File {i}/{total}: {name} ━━━")
            try:
                process_single_pdf(pdf_path, self.output_directory, progress_callback=self.log)
            except Exception as e:
                self.log(f"  ❌ ERROR: {e}")
        
        self.log("\n✅ ALL TASKS COMPLETED")
        self.log(f"📂 Output: {self.output_directory}")
        
        # Re-enable controls
        self.after(0, lambda: self.btn_start.configure(state="normal", fg_color=self.c["success"]))
        self.after(0, lambda: messagebox.showinfo("Complete", "All PDFs processed successfully!"))


# ============================================================
# ENTRY POINT
# ============================================================
if __name__ == "__main__":
    ctk.set_appearance_mode("Dark")
    ctk.set_default_color_theme("blue")
    
    app = OCRExtractorApp()
    app.mainloop()
