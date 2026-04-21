import os
import sys
import tempfile
import threading
import shutil
import subprocess
from pathlib import Path
from tkinter import filedialog, messagebox, Toplevel, Canvas, simpledialog
import customtkinter as ctk
from PIL import Image, ImageTk, ImageGrab
import pytesseract
from PyPDF2 import PdfReader, PdfWriter
from reportlab.pdfgen import canvas as rcanvas
from reportlab.lib.pagesizes import letter
from pdf2image import convert_from_path
import glob
import re
import pdf2docx
import docx2pdf
import json

try:
    import cv2
    HAVE_CV2 = True
    try:
        cv2.utils.logging.setLogLevel(cv2.utils.logging.LOG_LEVEL_ERROR)
    except Exception:
        pass
except Exception:
    HAVE_CV2 = False

try:
    import numpy as np
    HAVE_NUMPY = True
except Exception:
    HAVE_NUMPY = False

try:
    import pandas as pd
    HAVE_PANDAS = True
except Exception:
    HAVE_PANDAS = False

try:
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    HAVE_MPL = True
except Exception:
    HAVE_MPL = False

try:
    from pdf2docx import Converter as PDF2DOCXConverter
    HAVE_PDF2DOCX = True
except Exception:
    HAVE_PDF2DOCX = False

try:
    from docx2pdf import convert as docx2pdf_convert
    HAVE_DOCX2PDF = True
except Exception:
    HAVE_DOCX2PDF = False

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

APP_TITLE = "Smart PDF Manager"
APP_SIZE = "1000x650"

def run_in_thread(fn):
    def wrapper(*args, **kwargs):
        t = threading.Thread(target=fn, args=args, kwargs=kwargs, daemon=True)
        t.start()
    return wrapper

def show_error(msg):
    messagebox.showerror(APP_TITLE, msg)

def show_info(msg):
    messagebox.showinfo(APP_TITLE, msg)

# ----- Region selector for OCR -----
class RegionSelector:
    def __init__(self, root):
        self.root = root
        self.start_x = self.start_y = 0
        self.cur_rect = None
        self.sel_coords = None

    def select_region(self):
        self.top = Toplevel(self.root)
        self.top.attributes("-fullscreen", True)
        self.top.attributes("-alpha", 0.3)
        self.top.configure(bg='black')
        self.canvas = Canvas(self.top, cursor="cross")
        self.canvas.pack(fill="both", expand=True)
        self.canvas.bind("<ButtonPress-1>", self.on_button_press)
        self.canvas.bind("<B1-Motion>", self.on_move_press)
        self.canvas.bind("<ButtonRelease-1>", self.on_button_release)
        self.top.bind("<Escape>", lambda e: self.top.destroy())
        self.top.grab_set()
        self.root.wait_window(self.top)
        return self.sel_coords

    def on_button_press(self, event):
        self.start_x = self.canvas.canvasx(event.x)
        self.start_y = self.canvas.canvasy(event.y)
        self.cur_rect = self.canvas.create_rectangle(
            self.start_x, self.start_y, self.start_x, self.start_y,
            outline='red', width=2
        )

    def on_move_press(self, event):
        cur_x = self.canvas.canvasx(event.x)
        cur_y = self.canvas.canvasy(event.y)
        self.canvas.coords(self.cur_rect, self.start_x, self.start_y, cur_x, cur_y)

    def on_button_release(self, event):
        end_x = self.canvas.canvasx(event.x)
        end_y = self.canvas.canvasy(event.y)
        x1 = int(min(self.start_x, end_x))
        y1 = int(min(self.start_y, end_y))
        x2 = int(max(self.start_x, end_x))
        y2 = int(max(self.start_y, end_y))
        self.sel_coords = (x1, y1, x2, y2)
        self.top.destroy()

# ----- PDF Utilities -----
def merge_pdfs(file_list, output_path):
    writer = PdfWriter()
    for f in file_list:
        reader = PdfReader(f)
        for page in reader.pages:
            writer.add_page(page)
    with open(output_path, 'wb') as out_f:
        writer.write(out_f)

def split_pdf(input_path, start_page, end_page, output_path):
    reader = PdfReader(input_path)
    writer = PdfWriter()
    num_pages = len(reader.pages)
    start = max(0, start_page - 1)
    end = min(num_pages, end_page)
    for i in range(start, end):
        writer.add_page(reader.pages[i])
    with open(output_path, 'wb') as out_f:
        writer.write(out_f)

def add_pdf_password(input_path, output_path, password):
    reader = PdfReader(input_path)
    writer = PdfWriter()
    for p in reader.pages:
        writer.add_page(p)
    writer.encrypt(password)
    with open(output_path, 'wb') as out_f:
        writer.write(out_f)

def remove_pdf_password(input_path, password, output_path):
    reader = PdfReader(input_path)
    if reader.is_encrypted:
        try:
            res = reader.decrypt(password)
        except Exception:
            res = 0
        if not res:
            raise ValueError('Invalid password or PDF cannot be decrypted.')
    writer = PdfWriter()
    for p in reader.pages:
        writer.add_page(p)
    with open(output_path, 'wb') as out_f:
        writer.write(out_f)

def annotate_pdf_text(input_pdf, output_pdf, text, x=100, y=700, page_no=0, fontsize=12):
    reader = PdfReader(input_pdf)
    writer = PdfWriter()
    # clamp page index
    page_no = max(0, min(page_no, len(reader.pages)-1))
    # create overlay sized to target page
    target_page = reader.pages[page_no]
    pw = float(getattr(target_page.mediabox, 'width', target_page.mediabox.right))
    ph = float(getattr(target_page.mediabox, 'height', target_page.mediabox.top))
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix='.pdf')
    tmp.close()
    c = rcanvas.Canvas(tmp.name, pagesize=(pw, ph))
    c.setFont('Helvetica', fontsize)
    c.drawString(x, y, text)
    c.save()
    annot_reader = PdfReader(tmp.name)
    annot_page = annot_reader.pages[0]
    for i, p in enumerate(reader.pages):
        if i == page_no:
            p.merge_page(annot_page)
        writer.add_page(p)
    with open(output_pdf, 'wb') as out_f:
        writer.write(out_f)
    try:
        os.remove(tmp.name)
    except Exception:
        pass

# ----- Converters -----
def pdf_to_docx(input_pdf, output_docx):
    if not HAVE_PDF2DOCX:
        raise RuntimeError("pdf2docx not installed")
    try:
        # Compatibility shim: newer PyMuPDF removed Rect.get_area; pdf2docx still calls it
        try:
            import fitz  # PyMuPDF
            r = fitz.Rect(0,0,1,1)
            if not hasattr(r, 'get_area'):
                def _get_area(self):
                    try:
                        return float(self.width * self.height)
                    except Exception:
                        # last resort: (x1,y1,x2,y2)
                        return float((self.x1 - self.x0) * (self.y1 - self.y0))
                try:
                    setattr(fitz.Rect, 'get_area', _get_area)
                except Exception:
                    pass
        except Exception:
            pass
        cv = PDF2DOCXConverter(input_pdf)
        cv.convert(output_docx, start=0, end=None)
        cv.close()
    except Exception as e:
        msg = str(e)
        if "get_area" in msg and "Rect" in msg:
            raise RuntimeError(
                "PDF→DOCX failed due to a pdf2docx / PyMuPDF (fitz) version mismatch. "
                "Fix by either upgrading pdf2docx or pinning PyMuPDF to a compatible version.\n"
                "Option A: python -m pip install -U pdf2docx\n"
                "Option B: python -m pip install \"pymupdf==1.20.2\"\n"
                "After installing, restart the app and try again."
            )
        raise

def docx_to_pdf(input_docx, output_pdf):
    if HAVE_DOCX2PDF:
        try:
            # Requires Microsoft Word on Windows
            docx2pdf_convert(input_docx, output_pdf)
            return
        except Exception:
            # Fall back to LibreOffice if Word not available
            pass
    soffice = shutil.which('soffice')
    if not soffice and os.name == 'nt':
        for p in [r"C:\\Program Files\\LibreOffice\\program\\soffice.exe",
                  r"C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe"]:
            if os.path.exists(p):
                soffice = p
                break
    if soffice:
        out_dir = os.path.dirname(os.path.abspath(output_pdf))
        cmd = [soffice, '--headless', '--convert-to', 'pdf', '--outdir', out_dir, input_docx]
        subprocess.run(cmd, check=True)
        generated = os.path.join(out_dir, Path(input_docx).stem + '.pdf')
        if os.path.exists(generated):
            os.replace(generated, output_pdf)
            return
    raise RuntimeError('No available method to convert DOCX to PDF. Install Microsoft Word (for docx2pdf) or LibreOffice and ensure soffice is available.')

def images_to_pdf(image_paths, output_pdf):
    imgs = []
    for p in image_paths:
        im = Image.open(p)
        try:
            rgb = im.convert('RGB')
            imgs.append(rgb.copy())
        finally:
            im.close()
    if not imgs:
        raise RuntimeError('No images provided')
    first, rest = imgs[0], imgs[1:]
    first.save(output_pdf, format='PDF', save_all=True, append_images=rest)

# ----- OCR -----
def ocr_image(image_path):
    img = Image.open(image_path)
    return pytesseract.image_to_string(img)

# ----- GUI Application -----
class SmartPDFApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry(APP_SIZE)

        # Load config (Poppler/Tesseract paths)
        self.config = {}
        try:
            self._load_config()
        except Exception:
            self.config = {}

        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(1, weight=1)

        self.sidebar = ctk.CTkFrame(self, width=200)
        self.sidebar.grid(row=0, column=0, sticky='ns')

        self.logo = ctk.CTkLabel(self.sidebar, text=APP_TITLE, font=('Arial', 16, 'bold'))
        self.logo.pack(pady=12)

        # Sidebar buttons
        ctk.CTkButton(self.sidebar, text='View PDF', command=self.view_pdf_ui).pack(fill='x', padx=12, pady=6)
        ctk.CTkButton(self.sidebar, text='Images → PDF', command=self.images_to_pdf_ui).pack(fill='x', padx=12, pady=6)
        ctk.CTkButton(self.sidebar, text='PDF → Images', command=self.pdf_to_images_ui).pack(fill='x', padx=12, pady=6)
        ctk.CTkButton(self.sidebar, text='Annotate PDF', command=self.annotate_pdf_ui).pack(fill='x', padx=12, pady=6)
        ctk.CTkButton(self.sidebar, text='Protect / Unprotect', command=self.protect_ui).pack(fill='x', padx=12, pady=6)
        ctk.CTkButton(self.sidebar, text='Split PDF', command=self.split_pdf_ui).pack(fill='x', padx=12, pady=6)
        ctk.CTkButton(self.sidebar, text='Merge PDFs', command=self.merge_pdfs_ui).pack(fill='x', padx=12, pady=6)
        ctk.CTkButton(self.sidebar, text='PDF ↔ DOCX', command=self.convert_ui).pack(fill='x', padx=12, pady=6)
        ctk.CTkButton(self.sidebar, text='Visualization', command=self.visualization_tool).pack(fill='x', padx=12, pady=6)

        # Main content
        self.content = ctk.CTkFrame(self)
        self.content.grid(row=0, column=1, sticky='nsew', padx=12, pady=12)
        self.content.grid_rowconfigure(2, weight=1)

        self.status_var = ctk.StringVar(value='Ready')
        self.status = ctk.CTkLabel(self, textvariable=self.status_var, anchor='w')
        self.status.grid(row=1, column=0, columnspan=2, sticky='we', padx=12, pady=6)

        self.preview_label = ctk.CTkLabel(self.content, text='Preview / OCR Output', font=('Arial', 14, 'bold'))
        self.preview_label.pack(pady=(6, 0))

        self.text_box = ctk.CTkTextbox(self.content, width=600, height=400)
        self.text_box.pack(pady=6, padx=6, fill='both', expand=True)
        self.text_box.configure(state='disabled')

        # Detect Poppler path automatically for Windows
        self.poppler_path = None
        if os.name == 'nt':
            cfg_p = None
            if isinstance(self.config, dict):
                cfg_p = self.config.get('poppler_path')
            exe = 'pdftoppm.exe'
            if cfg_p and os.path.exists(os.path.join(cfg_p, exe)):
                self.poppler_path = cfg_p
            else:
                self.poppler_path = self.detect_poppler_path()
                if self.poppler_path and isinstance(self.config, dict):
                    self.config['poppler_path'] = self.poppler_path
                    try:
                        self._save_config()
                    except Exception:
                        pass
            if self.poppler_path:
                os.environ['POPPLER_PATH'] = self.poppler_path

    def set_status(self, msg):
        self.status_var.set(msg)

    # Bring a toplevel window to the front reliably on Windows/Linux/macOS
    def bring_to_front(self, win):
        try:
            try:
                win.transient(self)
            except Exception:
                pass
            win.lift()
            try:
                win.focus_force()
            except Exception:
                pass
            try:
                win.attributes('-topmost', True)
                # drop topmost shortly after so it behaves normally
                win.after(250, lambda: win.attributes('-topmost', False))
            except Exception:
                pass
        except Exception:
            pass

    # ---- PDF↔DOCX compatibility helpers ----
    def _run_pip(self, pip_args, ok_msg):
        def worker():
            self.set_status('Installing...')
            try:
                subprocess.run([sys.executable] + pip_args, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
                self.after(0, lambda: show_info(ok_msg + '\nPlease restart the app.'))
            except Exception as e:
                self.after(0, lambda: show_error(f'Install failed: {e}'))
            finally:
                self.after(0, lambda: self.set_status('Ready'))
        threading.Thread(target=worker, daemon=True).start()

    def check_pdf_docx_compatibility(self):
        try:
            import importlib
            pdf2docx_mod = importlib.import_module('pdf2docx') if HAVE_PDF2DOCX else None
            try:
                fitz = importlib.import_module('fitz')
            except Exception:
                fitz = None
            if not (pdf2docx_mod and fitz):
                return
            try:
                r = fitz.Rect(0,0,1,1)
                has_get_area = hasattr(r, 'get_area')
            except Exception:
                has_get_area = False
            if has_get_area:
                return
            # Offer fix UI
            win = ctk.CTkToplevel(self)
            win.title('Fix PDF↔DOCX Compatibility')
            win.geometry('520x180')
            self.bring_to_front(win)
            lbl = ctk.CTkLabel(win, text='Detected a pdf2docx / PyMuPDF mismatch that may cause\n"Rect has no attribute get_area" during PDF→DOCX.')
            lbl.pack(pady=10)
            btns = ctk.CTkFrame(win)
            btns.pack(pady=10)
            def upgrade_pdf2docx():
                self._run_pip(['-m','pip','install','-U','pdf2docx'], 'Upgraded pdf2docx.')
            def pin_pymupdf():
                self._run_pip(['-m','pip','install','pymupdf==1.20.2'], 'Pinned PyMuPDF to 1.20.2.')
            ctk.CTkButton(btns, text='Upgrade pdf2docx', command=upgrade_pdf2docx).pack(side='left', padx=6)
            ctk.CTkButton(btns, text='Pin PyMuPDF 1.20.2', command=pin_pymupdf).pack(side='left', padx=6)
            ctk.CTkButton(btns, text='Close', command=win.destroy).pack(side='right', padx=6)
        except Exception:
            pass

    # ===== Helpers =====
    def detect_poppler_path(self):
        # Priority: env var, PATH, C:\\poppler\\bin, Program Files, and user's home poppler-*\\Library\\bin
        exe = 'pdftoppm' + ('.exe' if os.name=='nt' else '')
        cand = os.environ.get('POPPLER_PATH')
        if cand and os.path.exists(os.path.join(cand, exe)):
            return cand
        # PATH
        which_pdftoppm = shutil.which('pdftoppm' + ('.exe' if os.name=='nt' else ''))
        if which_pdftoppm:
            pd = os.path.dirname(which_pdftoppm)
            if os.path.exists(os.path.join(pd, exe)):
                return pd
        # C:\\poppler\\bin
        default_path = r"C:\\poppler\\bin"
        if os.path.exists(os.path.join(default_path, exe)):
            return default_path
        # Program Files
        for g in [r"C:\\Program Files\\poppler*\\Library\\bin", r"C:\\Program Files (x86)\\poppler*\\Library\\bin"]:
            matches = sorted(glob.glob(g))
            if matches and os.path.exists(os.path.join(matches[-1], exe)):
                return matches[-1]
        # User home (e.g., C:\\Users\\<name>\\poppler-*/Library/bin)
        try:
            home = str(Path.home())
            g = os.path.join(home, 'poppler-*', 'Library', 'bin')
            matches = sorted(glob.glob(g))
            for m in reversed(matches):
                if os.path.exists(os.path.join(m, exe)):
                    return m
        except Exception:
            pass
        return None

    def ensure_poppler(self):
        exe = 'pdftoppm.exe' if os.name=='nt' else 'pdftoppm'
        if self.poppler_path and os.path.exists(os.path.join(self.poppler_path, exe)):
            return True
        sel = filedialog.askdirectory(title='Locate Poppler bin folder (contains pdftoppm.exe)')
        if sel and os.path.exists(os.path.join(sel, exe)):
            self.poppler_path = sel
            try:
                if isinstance(self.config, dict):
                    self.config['poppler_path'] = self.poppler_path
                    os.environ['POPPLER_PATH'] = self.poppler_path
                    self._save_config()
            except Exception:
                pass
            return True
        show_error('Poppler not found. Install from https://github.com/oschwartz10612/poppler-windows/releases, then select the bin folder.')
        return False

        # ===== Tesseract helpers =====
    def _local_bin_dir(self):
        d = Path(__file__).resolve().parent / 'bin'
        d.mkdir(parents=True, exist_ok=True)
        return d

    # ===== Config helpers =====
    def _config_path(self):
        return Path(__file__).resolve().parent / 'smart_pdf_manager_config.json'

    def _load_config(self):
        p = self._config_path()
        if p.exists():
            with open(p, 'r', encoding='utf-8') as f:
                self.config = json.load(f)
                # Apply env var for Poppler if present
                pp = self.config.get('poppler_path') if isinstance(self.config, dict) else None
                if pp:
                    os.environ['POPPLER_PATH'] = pp
        else:
            self.config = {}

    def _save_config(self):
        try:
            with open(self._config_path(), 'w', encoding='utf-8') as f:
                json.dump(self.config, f, indent=2)
        except Exception:
            pass

    def _is_working_tesseract(self, path):
        try:
            res = subprocess.run([path, '--version'], stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=3)
            return res.returncode == 0
        except Exception:
            return False

    def detect_tesseract_path(self):
        # 1) if already configured
        cur = getattr(pytesseract.pytesseract, 'tesseract_cmd', None)
        if cur and os.path.exists(cur) and self._is_working_tesseract(cur):
            return cur
        # 2) environment variable
        env = os.environ.get('TESSERACT_PATH')
        if env and os.path.exists(env) and self._is_working_tesseract(env):
            return env
        # 3) in PATH
        which = shutil.which('tesseract')
        if which and os.path.exists(which) and self._is_working_tesseract(which):
            return which
        # 4) common Windows locations
        if os.name == 'nt':
            for p in [r"C:\\Program Files\\Tesseract-OCR\\tesseract.exe",
                      r"C:\\Program Files (x86)\\Tesseract-OCR\\tesseract.exe"]:
                if os.path.exists(p) and self._is_working_tesseract(p):
                    return p
        # 5) check local bin alongside this script (portable tesseract)
        try:
            local_exe = self._local_bin_dir() / ('tesseract.exe' if os.name=='nt' else 'tesseract')
            if local_exe.exists() and self._is_working_tesseract(str(local_exe)):
                return str(local_exe)
        except Exception:
            pass
        return None

    def ensure_tesseract(self, interactive=True):
        path = self.detect_tesseract_path()
        if not path and interactive:
            sel = filedialog.askopenfilename(
                title='Locate tesseract executable',
                filetypes=[('Executable','*.exe' if os.name=='nt' else '*')]
            )
            if sel and os.path.exists(sel) and self._is_working_tesseract(sel):
                path = sel
        if not path:
            return False
        # Configure pytesseract and PATH using the detected location directly
        exe_path = Path(path)
        os.environ['PATH'] = str(exe_path.parent) + os.pathsep + os.environ.get('PATH', '')
        pytesseract.pytesseract.tesseract_cmd = str(exe_path)
        return True

        # ===== OCR =====
    @run_in_thread
    def camera_capture(self):
        self.set_status('Selecting region... Press Esc to cancel')
        selector = RegionSelector(self)
        coords = selector.select_region()
        if not coords:
            self.set_status('Selection cancelled')
            return
        x1, y1, x2, y2 = coords
        self.set_status(f'Captured region: {coords}. Running OCR...')
        img = ImageGrab.grab(bbox=(x1, y1, x2, y2))
        tmp = tempfile.mktemp(suffix='.png')
        img.save(tmp)
        try:
            # Ensure tesseract is accessible
            self.ensure_tesseract(interactive=False)
            text = ocr_image(tmp)
        except Exception as e:
            text = f"OCR failed: {e}"
        os.remove(tmp)
        self.text_box.configure(state='normal')
        self.text_box.delete('1.0', 'end')
        self.text_box.insert('1.0', text)
        self.text_box.configure(state='disabled')
        self.set_status('OCR complete')

    # ===== Visualization (Camera) =====
    def visualization_tool(self):
        if not (HAVE_CV2 and HAVE_PANDAS and HAVE_MPL and HAVE_NUMPY):
            missing = []
            if not HAVE_CV2: missing.append('opencv-python')
            if not HAVE_PANDAS: missing.append('pandas')
            if not HAVE_MPL: missing.append('matplotlib')
            if not HAVE_NUMPY: missing.append('numpy')
            show_error('Missing dependencies: ' + ', '.join(missing) + '\nInstall with: pip install ' + ' '.join(missing))
            return
        if not self.ensure_tesseract(interactive=True):
            show_error('Tesseract not found. Please install it and try again.')
            return
        win = ctk.CTkToplevel(self)
        win.title('Visualization')
        win.geometry('900x700')
        self.bring_to_front(win)
        frame_label = ctk.CTkLabel(win, text='Camera/Screenshot Preview')
        frame_label.pack(pady=8)
        btn_frame = ctk.CTkFrame(win)
        btn_frame.pack(fill='x', pady=6)
        status_var = ctk.StringVar(value='Choose: Capture (camera), Screenshot, Open Image, or Open PDF')
        status_lbl = ctk.CTkLabel(win, textvariable=status_var)
        status_lbl.pack(pady=(0,6))

        cap = {'obj': None}
        have_cam = {'val': False}
        if not have_cam['val']:
            status_var.set('Camera not available. Use Screenshot, Open Image, or Open PDF.')
        last_frame = {'img': None}

        def update():
            if not have_cam['val'] or cap['obj'] is None:
                return
            ok, frame = cap['obj'].read()
            if not ok:
                status_var.set('Camera read failed')
                win.after(200, update)
                return
            last_frame['img'] = frame.copy()
            rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
            h, w, _ = rgb.shape
            scale = min(800/w, 600/h)
            if scale < 1:
                rgb = cv2.resize(rgb, (int(w*scale), int(h*scale)))
            pil = Image.fromarray(rgb)
            tk = ImageTk.PhotoImage(pil)
            frame_label.configure(image=tk)
            frame_label.image = tk
            win.after(30, update)

        def process_frame(frame_bgr):
            status_var.set('Processing for table...')
            def worker():
                try:
                    df = self.extract_table_from_image(frame_bgr)
                except Exception as e:
                    self.after(0, lambda: show_error(f'Failed to extract table: {e}'))
                    return
                if df is None or df.empty:
                    self.after(0, lambda: show_error('No table detected or OCR returned no data'))
                    return
                self.after(0, lambda: self.show_visualization_ui(df))
                self.after(0, lambda: status_var.set('Ready'))
            threading.Thread(target=worker, daemon=True).start()

        def start_camera():
            # Try indices 0..3 lazily to avoid errors when no camera
            for idx in range(4):
                c = cv2.VideoCapture(idx)
                if c.isOpened():
                    cap['obj'] = c
                    have_cam['val'] = True
                    status_var.set(f'Camera {idx} opened')
                    update()
                    return True
                else:
                    c.release()
            return False

        def on_close():
            try:
                if have_cam['val'] and cap['obj'] is not None:
                    cap['obj'].release()
            except Exception:
                pass
            win.destroy()

        def on_capture():
            if not have_cam['val']:
                if not start_camera():
                    show_error('No camera found; use Screenshot/Open PDF/Open Image')
                    return
                # Grab a frame immediately for single-shot capture
                ok, frame = cap['obj'].read()
                if not ok:
                    show_error('Failed to read from camera')
                    return
                last_frame['img'] = frame.copy()
                # Also show preview frame
                rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
                pil = Image.fromarray(rgb)
                tkimg = ImageTk.PhotoImage(pil)
                frame_label.configure(image=tkimg)
                frame_label.image = tkimg
            if last_frame['img'] is None:
                show_error('No frame captured yet')
                return
            process_frame(last_frame['img'])

        def on_screenshot():
            status_var.set('Select a region to capture (Esc to cancel)')
            selector = RegionSelector(self)
            coords = selector.select_region()
            if not coords:
                status_var.set('Screenshot cancelled')
                return
            x1, y1, x2, y2 = coords
            pil = ImageGrab.grab(bbox=(x1, y1, x2, y2))
            # Convert PIL RGB to BGR for OpenCV pipeline
            arr = np.array(pil)
            frame_bgr = cv2.cvtColor(arr, cv2.COLOR_RGB2BGR)
            process_frame(frame_bgr)

        def on_open_image():
            f = filedialog.askopenfilename(title='Open Image', filetypes=[('Images','*.png;*.jpg;*.jpeg;*.bmp;*.tif;*.tiff')])
            if not f:
                return
            img = cv2.imread(f)
            if img is None:
                try:
                    pil = Image.open(f).convert('RGB')
                    img = cv2.cvtColor(np.array(pil), cv2.COLOR_RGB2BGR)
                except Exception as e:
                    show_error(f'Failed to open image: {e}')
                    return
            process_frame(img)

        def on_open_pdf():
            f = filedialog.askopenfilename(title='Open PDF', filetypes=[('PDF Files','*.pdf')])
            if not f:
                return
            # Helper to open with system viewer
            def open_with_viewer(path):
                try:
                    if os.name == 'nt':
                        os.startfile(path)
                    elif sys.platform == 'darwin':
                        subprocess.Popen(['open', path])
                    else:
                        subprocess.Popen(['xdg-open', path])
                except Exception:
                    pass
            # Ensure poppler or fallback to screen capture
            poppler_ready = True
            if os.name == 'nt' and not self.poppler_path:
                poppler_ready = self.ensure_poppler()
            if not poppler_ready:
                if messagebox.askyesno(APP_TITLE, 'Poppler not found. Open PDF with your default viewer and capture a screen region instead?'):
                    open_with_viewer(f)
                    selector = RegionSelector(self)
                    coords = selector.select_region()
                    if not coords:
                        status_var.set('Screenshot cancelled')
                        return
                    x1,y1,x2,y2 = coords
                    pil = ImageGrab.grab(bbox=(x1, y1, x2, y2))
                    arr = np.array(pil)
                    frame_bgr = cv2.cvtColor(arr, cv2.COLOR_RGB2BGR)
                    process_frame(frame_bgr)
                else:
                    show_error('Poppler is required for direct PDF rendering. Install Poppler or use Screenshot.')
                return
            # Load pages in background to keep UI responsive
            status_var.set('Rendering PDF pages...')
            def load_pages():
                try:
                    pages = convert_from_path(f, dpi=160, poppler_path=self.poppler_path)
                except Exception as e:
                    self.after(0, lambda: show_error(f'Failed to render PDF: {e}'))
                    return
                def choose_region_on_pdf(pages):
                    # Open lightweight viewer for selection
                    viewer = ctk.CTkToplevel(win)
                    viewer.title(f'Select Region - {os.path.basename(f)}')
                    viewer.geometry('900x700')
                    self.bring_to_front(viewer)
                    cv = Canvas(viewer, bg='black', highlightthickness=0, cursor='tcross')
                    cv.pack(fill='both', expand=True)
                    state = {'page':0,'ratio':1.0,'img':None,'tk':None,'rect':None,'sel':None}
                    nav = ctk.CTkFrame(viewer)
                    nav.pack(side='top', fill='x')
                    page_lbl = ctk.CTkLabel(nav, text=f'Page 1 / {len(pages)}')
                    page_lbl.pack(side='left', padx=6)
                    def render(n):
                        n = max(0, min(n, len(pages)-1))
                        pil = pages[n]
                    vw, vh = max(viewer.winfo_width()-40, 400), max(viewer.winfo_height()-140, 300)
                    iw, ih = pil.size
                    ratio = min(vw/iw, vh/ih, 1.0)
                    disp = pil.resize((int(iw*ratio), int(ih*ratio)), Image.LANCZOS) if ratio < 1.0 else pil
                    tkimg = ImageTk.PhotoImage(disp)
                    # center on canvas
                    cw, ch = vw, vh
                    offx = max(0, (cw - disp.width)//2)
                    offy = max(0, (ch - disp.height)//2)
                    cv.delete('all')
                    cv.config(width=cw, height=ch)
                    cv.create_image(offx, offy, anchor='nw', image=tkimg)
                    state.update({'page':n,'ratio':ratio,'img':pil,'tk':tkimg,'rect':None,'sel':None,'offx':offx,'offy':offy,'disp_w':disp.width,'disp_h':disp.height})
                    page_lbl.configure(text=f'Page {n+1} / {len(pages)}')
                    def prev(): render(state['page']-1)
                    def next(): render(state['page']+1)
                    cprev = ctk.CTkButton(nav, text='⟵ Prev', command=prev)
                    cnext = ctk.CTkButton(nav, text='Next ⟶', command=next)
                    cprev.pack(side='left', padx=6)
                    cnext.pack(side='left', padx=6)
                    start = {'x':0,'y':0}
                    def onp(e):
                        state['sel']=None
                        start['x'], start['y'] = e.x, e.y
                        if state['rect']: cv.delete(state['rect'])
                        state['rect'] = cv.create_rectangle(e.x, e.y, e.x, e.y, outline='red', width=2)
                    def ond(e):
                        if state['rect']:
                            cv.coords(state['rect'], start['x'], start['y'], e.x, e.y)
                    def onr(e):
                        if not state['rect']: return
                        x1, y1, x2, y2 = cv.coords(state['rect'])
                        if abs(x2-x1) < 5 or abs(y2-y1) < 5:
                            cv.delete(state['rect']); state['rect']=None; return
                        state['sel'] = (int(min(x1,x2)), int(min(y1,y2)), int(max(x1,x2)), int(max(y1,y2)))
                    cv.bind('<ButtonPress-1>', onp)
                    cv.bind('<B1-Motion>', ond)
                    cv.bind('<ButtonRelease-1>', onr)
                    def confirm():
                        if not state['sel']:
                            show_error('Select a region first')
                            return
                    x1,y1,x2,y2 = state['sel']
                    r = state['ratio'] if state['ratio'] else 1.0
                    iw, ih = state['img'].size
                    # adjust for centering offsets
                    sx1 = max(0, min(state.get('disp_w', 0), x1 - state.get('offx',0)))
                    sy1 = max(0, min(state.get('disp_h', 0), y1 - state.get('offy',0)))
                    sx2 = max(0, min(state.get('disp_w', 0), x2 - state.get('offx',0)))
                    sy2 = max(0, min(state.get('disp_h', 0), y2 - state.get('offy',0)))
                    if sx2 - sx1 < 2 or sy2 - sy1 < 2:
                        show_error('Selection outside the page image. Please select within the page area.')
                        return
                    ox1, oy1 = int(sx1 / r), int(sy1 / r)
                    ox2, oy2 = int(sx2 / r), int(sy2 / r)
                    ox1, oy1 = max(0, ox1), max(0, oy1)
                    ox2, oy2 = min(iw, ox2), min(ih, oy2)
                    crop = state['img'].crop((ox1, oy1, ox2, oy2))
                    arr = cv2.cvtColor(np.array(crop), cv2.COLOR_RGB2BGR)
                    viewer.destroy()
                    process_frame(arr)
                    ctk.CTkButton(nav, text='Use Selection', command=confirm).pack(side='right', padx=6)
                    viewer.bind('<Configure>', lambda e: render(state['page']))
                    render(0)
                    status_var.set('Ready')
                self.after(0, lambda: choose_region_on_pdf(pages))
            threading.Thread(target=load_pages, daemon=True).start()
            choose_region_on_pdf()

        cap_btn = ctk.CTkButton(btn_frame, text='Capture', command=on_capture)
        shot_btn = ctk.CTkButton(btn_frame, text='Screenshot', command=on_screenshot)
        open_btn = ctk.CTkButton(btn_frame, text='Open Image', command=on_open_image)
        open_pdf_btn = ctk.CTkButton(btn_frame, text='Open PDF', command=on_open_pdf)
        close_btn = ctk.CTkButton(btn_frame, text='Close', command=on_close)
        cap_btn.pack(side='left', padx=6)
        shot_btn.pack(side='left', padx=6)
        open_btn.pack(side='left', padx=6)
        open_pdf_btn.pack(side='left', padx=6)
        close_btn.pack(side='right', padx=6)

        win.protocol('WM_DELETE_WINDOW', on_close)
        update()

    def extract_table_from_image(self, frame_bgr):
        try:
            # Try grid-based extraction first (works well on bordered tables)
            df_grid = self._extract_table_with_grid(frame_bgr)
            if df_grid is not None and not df_grid.empty:
                return df_grid
        except Exception:
            pass
        # Fallback to OCR layout/stream parsing
        try:
            return self._extract_table_with_ocr(frame_bgr)
        except Exception:
            return None

    # ---------- Data cleaning helpers for visualization ----------
    def _clean_numeric_series(self, s):
        try:
            if s.dtype != object:
                return s
            ss = s.astype(str).str.strip()
            # handle parentheses negatives
            neg = ss.str.contains(r"^\(.*\)$")
            ss = ss.str.replace(r"[()]+", "", regex=True)
            # remove currency and percent symbols and spaces
            ss = ss.str.replace(r"[₹$€£%]", "", regex=True)
            # remove thousands separators
            ss = ss.str.replace(",", "", regex=False)
            # keep digits, dot, minus only (best effort)
            ss = ss.str.replace(r"[^0-9\.-]", "", regex=True)
            # empty -> NaN
            ss = ss.replace({"": None})
            out = pd.to_numeric(ss, errors='coerce')
            try:
                out.loc[neg] = -out.loc[neg].abs()
            except Exception:
                pass
            return out
        except Exception:
            return s

    def _coerce_numeric_df(self, df):
        df = df.copy()
        for c in list(df.columns):
            try:
                cleaned = self._clean_numeric_series(df[c])
                # consider it numeric if >=60% non-null after conversion
                if isinstance(cleaned, pd.Series) and cleaned.notna().mean() >= 0.6:
                    df[c] = cleaned
            except Exception:
                continue
        return df

    def _infer_column_types(self, df):
        df2 = self._coerce_numeric_df(df)
        numeric_cols = []
        categorical_cols = []
        for c in df2.columns:
            try:
                if pd.api.types.is_numeric_dtype(df2[c]):
                    numeric_cols.append(c)
                    # allow low-cardinality numeric also as categorical
                    try:
                        if df2[c].nunique(dropna=True) <= 20:
                            categorical_cols.append(c)
                    except Exception:
                        pass
                else:
                    categorical_cols.append(c)
            except Exception:
                categorical_cols.append(c)
        # Ensure uniqueness of categorical list (preserve order)
        seen = set(); cat_unique = []
        for c in categorical_cols:
            if c not in seen:
                seen.add(c); cat_unique.append(c)
        return df2, cat_unique, numeric_cols

    def _normalize_category_series(self, s):
        try:
            return s.astype(str).str.strip().str.replace(r"\s+", " ", regex=True).str.title()
        except Exception:
            return s

    def _extract_table_with_grid(self, frame_bgr):
        if not (HAVE_PANDAS and HAVE_NUMPY):
            return None
        img = frame_bgr.copy()
        gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
        # binarize and invert
        bw = cv2.adaptiveThreshold(~gray, 255, cv2.ADAPTIVE_THRESH_MEAN_C,
                                   cv2.THRESH_BINARY, 15, -2)
        h, w = bw.shape
        # extract horizontal lines
        horiz = bw.copy()
        hsize = max(10, w // 30)
        hkernel = cv2.getStructuringElement(cv2.MORPH_RECT, (hsize, 1))
        horiz = cv2.erode(horiz, hkernel)
        horiz = cv2.dilate(horiz, hkernel)
        # extract vertical lines
        vert = bw.copy()
        vsize = max(10, h // 30)
        vkernel = cv2.getStructuringElement(cv2.MORPH_RECT, (1, vsize))
        vert = cv2.erode(vert, vkernel)
        vert = cv2.dilate(vert, vkernel)
        # combine to get grid intersections
        grid = cv2.addWeighted(horiz, 0.5, vert, 0.5, 0.0)
        # find contours (cells)
        contours, _ = cv2.findContours(grid, cv2.RETR_TREE, cv2.CHAIN_APPROX_SIMPLE)
        boxes = []
        for c in contours:
            x, y, ww, hh = cv2.boundingRect(c)
            if ww < 30 or hh < 20:  # filter tiny
                continue
            # discard huge outer border by aspect
            if ww > w*0.98 and hh > h*0.98:
                continue
            boxes.append((x, y, x+ww, y+hh))
        if len(boxes) < 4:
            return None
        # sort boxes into rows
        boxes = sorted(boxes, key=lambda b: (b[1], b[0]))
        rows = []
        cur = []
        last_y = None
        y_tol = max(10, h // 80)
        for b in boxes:
            y_mid = (b[1] + b[3]) // 2
            if last_y is None or abs(y_mid - last_y) <= y_tol:
                cur.append(b)
                last_y = y_mid if last_y is None else (last_y + y_mid)//2
            else:
                rows.append(sorted(cur, key=lambda bb: bb[0]))
                cur = [b]
                last_y = y_mid
        if cur:
            rows.append(sorted(cur, key=lambda bb: bb[0]))
        # Choose the most common column count
        col_counts = [len(r) for r in rows]
        if not col_counts:
            return None
        target_cols = max(set(col_counts), key=col_counts.count)
        # Keep only rows matching target column count
        norm_rows = [r for r in rows if len(r) == target_cols]
        if len(norm_rows) < 2:
            return None
        # OCR each cell
        self.ensure_tesseract(interactive=False)
        table = []
        for r in norm_rows:
            cells = []
            for (x1,y1,x2,y2) in r:
                pad = 2
                x1p, y1p = max(0, x1-pad), max(0, y1-pad)
                x2p, y2p = min(w-1, x2+pad), min(h-1, y2+pad)
                crop = gray[y1p:y2p, x1p:x2p]
                crop = cv2.threshold(crop, 0, 255, cv2.THRESH_BINARY+cv2.THRESH_OTSU)[1]
                pil = Image.fromarray(crop)
                txt = pytesseract.image_to_string(pil, config='--psm 7')
                txt = txt.strip()
                cells.append(txt)
            table.append(cells)
        if not table:
            return None
        header = table[0]
        # Make header safe and unique
        cols, seen = [], {}
        for i, c in enumerate(header):
            name = c if c else f'col_{i+1}'
            if name in seen:
                seen[name] += 1
                name = f"{name}_{seen[name]}"
            else:
                seen[name] = 1
            cols.append(name)
        data_rows = table[1:] if len(table) > 1 else table
        return pd.DataFrame(data_rows, columns=cols)

    def _extract_table_with_ocr(self, frame_bgr):
        # Original OCR-based fallback (improved)
        if not (HAVE_PANDAS and HAVE_NUMPY):
            return None
        # Ensure tesseract is set up
        self.ensure_tesseract(interactive=False)
        gray = cv2.cvtColor(frame_bgr, cv2.COLOR_BGR2GRAY)
        gray = cv2.bilateralFilter(gray, 9, 75, 75)
        thr = cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
                                    cv2.THRESH_BINARY, 31, 2)
        pre = cv2.bitwise_not(thr) if thr.mean() < 127 else thr
        pil = Image.fromarray(pre)
        data = None
        try:
            data = pytesseract.image_to_data(
                pil,
                output_type=pytesseract.Output.DATAFRAME,
                config='--psm 6'
            )
        except Exception:
            data = None
        if data is not None:
            df = data.copy()
            for c in ['conf','top','left','height']:
                if c in df.columns:
                    df[c] = pd.to_numeric(df[c], errors='coerce')
            if 'conf' in df.columns:
                df = df[df['conf'] > 0]
            if 'text' in df.columns:
                df = df[df['text'].notna()]
                df['text'] = df['text'].astype(str).str.strip()
                df = df[df['text'] != '']
            need = [c for c in ['top','left'] if c in df.columns]
            if need:
                df = df.dropna(subset=need)
            built_from_data = None
            if not df.empty and set(['top','left']).issubset(df.columns):
                df = df.sort_values(by='top')
                heights = df['height'].median() if 'height' in df.columns and df['height'].notna().any() else 20
                row_thresh = max(10, int(0.6 * heights))
                rows = []
                current = []
                last_top = None
                for _, r in df.iterrows():
                    t = int(r['top'])
                    if last_top is None or abs(t - last_top) <= row_thresh:
                        current.append(r)
                        last_top = t if last_top is None else int((last_top + t)/2)
                    else:
                        if current:
                            rows.append(current)
                        current = [r]
                        last_top = t
                if current:
                    rows.append(current)
                col_centers = []
                tol = 28  # tighter to separate adjacent columns
                for group in rows:
                    for r in sorted(group, key=lambda x: int(x['left'])):
                        x = int(r['left'])
                        placed = False
                        for i, c in enumerate(col_centers):
                            if abs(x - c) <= tol:
                                col_centers[i] = int((col_centers[i] + x)/2)
                                placed = True
                                break
                        if not placed:
                            col_centers.append(x)
                col_centers = sorted(col_centers)
                table = []
                for group in rows:
                    cells = [''] * max(1, len(col_centers))
                    words = sorted(group, key=lambda x: int(x['left']))
                    for _, wr in pd.DataFrame(words).iterrows():
                        x = int(wr['left'])
                        idx = int(np.argmin([abs(x - c) for c in col_centers])) if col_centers else 0
                        cells[idx] = (cells[idx] + ' ' + str(wr['text']).strip()).strip()
                    table.append(cells)
                header = None
                for row in table:
                    if any(cell.strip() for cell in row):
                        header = [c if c else f'col_{i+1}' for i, c in enumerate(row)]
                        break
                if header is not None:
                    data_rows = [r for r in table[1:] if any(c.strip() for c in r)]
                    if not data_rows:
                        data_rows = table[1:] if len(table) > 1 else [table[0]]
                    built_from_data = pd.DataFrame(data_rows, columns=header)
            # If the structured approach produced only 1 column, fall back to line-based splitting
            if built_from_data is not None and built_from_data.shape[1] > 1:
                return built_from_data
        # Plain text delimiter-based fallback (also used when only one column was detected)
        txt = pytesseract.image_to_string(pil, config='--psm 6')
        if not txt or not txt.strip():
            return None
        lines = [l for l in [s.strip() for s in txt.splitlines()] if l]
        # try splitting by multiple spaces first (columns are typically aligned)
        rows = [re.split(r'\s{2,}', l) for l in lines]
        # if that yields a single column overall, try tabs or commas
        if max((len(r) for r in rows), default=1) <= 1:
            if any('\t' in l for l in lines):
                rows = [l.split('\t') for l in lines]
            else:
                rows = [re.split(r'\s*,\s*', l) for l in lines]
        if not rows:
            return None
        maxc = max((len(r) for r in rows), default=0)
        rows = [r + ['']*(maxc-len(r)) for r in rows]
        header = rows[0]
        data_rows = rows[1:] if len(rows) > 1 else rows
        cols, seen = [], {}
        for i, c in enumerate(header):
            name = c if c else f'col_{i+1}'
            if name in seen:
                seen[name] += 1
                name = f"{name}_{seen[name]}"
            else:
                seen[name] = 1
            cols.append(name)
        return pd.DataFrame(data_rows, columns=cols)

    def show_visualization_ui(self, df: 'pd.DataFrame'):
        win = ctk.CTkToplevel(self)
        win.title('Graph Visualization')
        win.geometry('950x720')
        self.bring_to_front(win)
        top = ctk.CTkFrame(win)
        top.pack(side='top', fill='x', pady=6)
        # Infer types and clean numerics
        df, categorical_cols, numeric_cols = self._infer_column_types(df)
        # Defaults: first categorical for X, first numeric for Y
        default_x = categorical_cols[0] if categorical_cols else (df.columns[0] if len(df.columns)>0 else '')
        default_y = numeric_cols[0] if numeric_cols else (df.columns[1] if len(df.columns)>1 else '')
        chart_var = ctk.StringVar(value='Bar')
        x_var = ctk.StringVar(value=default_x)
        y_var = ctk.StringVar(value=default_y)
        x2_var = ctk.StringVar(value='(None)')
        agg_var = ctk.StringVar(value='sum')
        topn_var = ctk.StringVar(value='10')
        # Controls
        ctype = ctk.CTkOptionMenu(top, values=['Bar','Line','Pie'], variable=chart_var)
        xmenu = ctk.CTkOptionMenu(top, values=categorical_cols if categorical_cols else list(df.columns), variable=x_var)
        x2_values = ['(None)'] + (categorical_cols if categorical_cols else list(df.columns))
        x2menu = ctk.CTkOptionMenu(top, values=x2_values, variable=x2_var)
        ymenu = ctk.CTkOptionMenu(top, values=numeric_cols if numeric_cols else list(df.columns), variable=y_var)
        aggmenu = ctk.CTkOptionMenu(top, values=['sum','mean','count'], variable=agg_var)
        topn_entry = ctk.CTkEntry(top, placeholder_text='Top N (for Bar/Pie)', width=120, textvariable=topn_var)
        ctype.pack(side='left', padx=6)
        xmenu.pack(side='left', padx=6)
        x2menu.pack(side='left', padx=6)
        ymenu.pack(side='left', padx=6)
        aggmenu.pack(side='left', padx=6)
        topn_entry.pack(side='left', padx=6)
        fig = Figure(figsize=(8.6,5.6), dpi=100)
        ax = fig.add_subplot(111)
        canvas = FigureCanvasTkAgg(fig, master=win)
        canvas.get_tk_widget().pack(fill='both', expand=True)

        def preview_data():
            import tkinter as tk
            from tkinter import ttk
            tw = ctk.CTkToplevel(win)
            tw.title('Data Preview (first 100 rows)')
            tw.geometry('900x500')
            self.bring_to_front(tw)
            frame = tk.Frame(tw)
            frame.pack(fill='both', expand=True)
            tv = ttk.Treeview(frame, columns=list(df.columns), show='headings')
            for c in df.columns:
                tv.heading(c, text=str(c))
                tv.column(c, width=150, anchor='w')
            for _, row in df.head(100).iterrows():
                tv.insert('', 'end', values=[str(row.get(c, '')) for c in df.columns])
            vsb = ttk.Scrollbar(frame, orient='vertical', command=tv.yview)
            tv.configure(yscrollcommand=vsb.set)
            tv.pack(side='left', fill='both', expand=True)
            vsb.pack(side='right', fill='y')

        def plot():
            ax.clear()
            kind = chart_var.get().lower()
            xc = x_var.get()
            yc = y_var.get()
            x2c = x2_var.get()
            if xc not in df.columns or yc not in df.columns:
                show_error('Select valid X and Y columns')
                return
            x_raw = df[xc]
            y = df[yc]
            # normalize categories (e.g., 'south ' -> 'South')
            x = self._normalize_category_series(x_raw)
            # combine second category if provided
            if x2c and x2c != '(None)' and x2c in df.columns:
                x2 = self._normalize_category_series(df[x2c])
                x = (x.astype(str) + ' / ' + x2.astype(str))
            ynum = pd.to_numeric(y, errors='coerce')
            # Prepare data (group by for bar/pie)
            if kind in ('bar','pie'):
                if agg_var.get() == 'count':
                    s = y.groupby(x).count()
                elif agg_var.get() == 'mean':
                    s = ynum.groupby(x).mean()
                else:
                    s = ynum.groupby(x).sum()
                s = s.sort_values(ascending=False)
                try:
                    n = int(topn_var.get()) if topn_var.get().strip() else 10
                except Exception:
                    n = 10
                if n > 0:
                    s = s.head(n)
                if kind == 'pie':
                    ax.pie(s.values, labels=[str(i) for i in s.index], autopct='%1.1f%%')
                    ax.set_title(f'Pie ({agg_var.get()} of {yc} by {xc})')
                else:
                    ax.bar([str(i) for i in s.index], s.values)
                    ax.set_title(f'Bar ({agg_var.get()} of {yc} by {xc})')
                    ax.set_xlabel(xc); ax.set_ylabel(yc)
                    for tick in ax.get_xticklabels():
                        tick.set_rotation(45); tick.set_ha('right')
            else:
                # line: plot raw order; if x is numeric/date-like we could sort, but keep input order
                ax.plot([str(i) for i in x], ynum, marker='o')
                ax.set_xlabel(xc); ax.set_ylabel(yc); ax.set_title(f'Line: {yc} vs {xc}')
                ax.grid(True, alpha=0.3)
            try:
                from matplotlib.ticker import FuncFormatter
                ax.yaxis.set_major_formatter(FuncFormatter(lambda v, pos: f"{v:,.0f}"))
            except Exception:
                pass
            fig.tight_layout()
            canvas.draw()

        btns = ctk.CTkFrame(top)
        btns.pack(side='left', padx=6)
        ctk.CTkButton(btns, text='Preview Data', command=preview_data).pack(side='left', padx=4)
        ctk.CTkButton(btns, text='Plot', command=plot).pack(side='left', padx=4)
        plot()
        plot()

    # ===== PDF Viewing =====
    def view_pdf_ui(self):
        f = filedialog.askopenfilename(title='Select PDF', filetypes=[('PDF Files', '*.pdf')])
        if not f:
            return
        self.set_status('Rendering PDF...')
        try:
            if os.name == 'nt' and not self.poppler_path:
                if not self.ensure_poppler():
                    self.set_status('Poppler missing')
                    return
            pages = convert_from_path(f, dpi=120, poppler_path=self.poppler_path)
        except Exception as e:
            # Try once more after letting user locate Poppler
            if os.name == 'nt' and self.ensure_poppler():
                try:
                    pages = convert_from_path(f, dpi=120, poppler_path=self.poppler_path)
                except Exception as e2:
                    show_error(f"Failed to open PDF: {e2}")
                    self.set_status('Error')
                    return
            else:
                show_error(f"Failed to open PDF: {e}")
                self.set_status('Error')
                return
        self.set_status('PDF Loaded')
        viewer = ctk.CTkToplevel(self)
        viewer.title(f"Viewing: {os.path.basename(f)}")
        viewer.geometry("900x700")
        self.bring_to_front(viewer)
        nav_frame = ctk.CTkFrame(viewer)
        nav_frame.pack(side="top", fill="x", pady=6)
        # Canvas for display and region selection
        canvas = Canvas(viewer, bg='black', highlightthickness=0, cursor='tcross')
        canvas.pack(fill='both', expand=True)
        current_page = [0]
        display = {'img': None, 'tk': None, 'ratio': 1.0, 'rect': None, 'sel': None}
        page_label = ctk.CTkLabel(nav_frame, text=f"Page 1 / {len(pages)}", font=('Arial', 13))
        def render(page_no):
            pil = pages[page_no]
            vw, vh = max(viewer.winfo_width()-40, 400), max(viewer.winfo_height()-120, 300)
            iw, ih = pil.size
            ratio = min(vw/iw, vh/ih, 1.0)
            disp = pil.resize((int(iw*ratio), int(ih*ratio)), Image.LANCZOS) if ratio < 1.0 else pil
            tk = ImageTk.PhotoImage(disp)
            # center on canvas
            cw, ch = vw, vh
            offx = max(0, (cw - disp.width)//2)
            offy = max(0, (ch - disp.height)//2)
            canvas.delete('all')
            canvas.config(width=cw, height=ch)
            canvas.create_image(offx, offy, anchor='nw', image=tk)
            display.update({'img': pil, 'tk': tk, 'ratio': ratio, 'rect': None, 'sel': None, 'offx': offx, 'offy': offy, 'disp_w': disp.width, 'disp_h': disp.height})
            page_label.configure(text=f"Page {page_no+1} / {len(pages)}")
        def show_page(n):
            if 0 <= n < len(pages):
                current_page[0] = n
                render(n)
        def next_page(): show_page(current_page[0]+1)
        def prev_page(): show_page(current_page[0]-1)
        # Mouse selection handlers
        start = {'x':0,'y':0}
        def on_press(e):
            display['sel']=None
            start['x'], start['y'] = e.x, e.y
            if display['rect']: canvas.delete(display['rect'])
            display['rect'] = canvas.create_rectangle(e.x, e.y, e.x, e.y, outline='red', width=2)
        def on_drag(e):
            if display['rect']:
                canvas.coords(display['rect'], start['x'], start['y'], e.x, e.y)
        def on_release(e):
            if not display['rect']: return
            x1, y1, x2, y2 = canvas.coords(display['rect'])
            if abs(x2-x1) < 5 or abs(y2-y1) < 5:
                canvas.delete(display['rect']); display['rect']=None; return
            display['sel'] = (int(min(x1,x2)), int(min(y1,y2)), int(max(x1,x2)), int(max(y1,y2)))
        canvas.bind('<ButtonPress-1>', on_press)
        canvas.bind('<B1-Motion>', on_drag)
        canvas.bind('<ButtonRelease-1>', on_release)
        # Controls
        prev_btn = ctk.CTkButton(nav_frame, text='⟵ Prev', command=prev_page)
        next_btn = ctk.CTkButton(nav_frame, text='Next ⟶', command=next_page)
        def save_full():
            out = filedialog.asksaveasfilename(title='Save page as image', defaultextension='.png', filetypes=[('PNG','*.png')])
            if not out: return
            pages[current_page[0]].save(out)
            show_info(f'Saved {out}')
        def save_region():
            if not display['sel']:
                show_error('No region selected. Drag to select on the page.'); return
            x1,y1,x2,y2 = display['sel']
            r = display['ratio'] if display['ratio'] else 1.0
            iw, ih = display['img'].size
            sx1 = max(0, min(display.get('disp_w',0), x1 - display.get('offx',0)))
            sy1 = max(0, min(display.get('disp_h',0), y1 - display.get('offy',0)))
            sx2 = max(0, min(display.get('disp_w',0), x2 - display.get('offx',0)))
            sy2 = max(0, min(display.get('disp_h',0), y2 - display.get('offy',0)))
            if sx2 - sx1 < 2 or sy2 - sy1 < 2:
                show_error('Selection outside the page image. Please select within the page area.'); return
            ox1, oy1 = int(sx1 / r), int(sy1 / r)
            ox2, oy2 = int(sx2 / r), int(sy2 / r)
            ox1, oy1 = max(0, ox1), max(0, oy1)
            ox2, oy2 = min(iw, ox2), min(ih, oy2)
            crop = display['img'].crop((ox1, oy1, ox2, oy2))
            out = filedialog.asksaveasfilename(title='Save selection as image', defaultextension='.png', filetypes=[('PNG','*.png')])
            if not out: return
            crop.save(out)
            show_info(f'Saved {out}')
        full_btn = ctk.CTkButton(nav_frame, text='Save Page PNG', command=save_full)
        region_btn = ctk.CTkButton(nav_frame, text='Save Region PNG', command=save_region)
        prev_btn.pack(side='left', padx=6)
        page_label.pack(side='left', padx=6)
        next_btn.pack(side='left', padx=6)
        region_btn.pack(side='right', padx=6)
        full_btn.pack(side='right', padx=6)
        # Initial render and resize behavior
        viewer.bind('<Configure>', lambda e: render(current_page[0]))
        render(0)

    # ===== Button UI Methods =====
    def merge_pdfs_ui(self):
        files = filedialog.askopenfilenames(title="Select PDFs to merge", filetypes=[("PDF files","*.pdf")])
        if not files: return
        out = filedialog.asksaveasfilename(title="Save merged PDF as", defaultextension=".pdf", filetypes=[("PDF files","*.pdf")])
        if not out: return
        try:
            merge_pdfs(files, out)
            show_info(f"Merged PDF saved to {out}")
        except Exception as e:
            show_error(f"Failed to merge PDFs: {e}")

    def split_pdf_ui(self):
        f = filedialog.askopenfilename(title="Select PDF to split", filetypes=[("PDF files","*.pdf")])
        if not f: return
        try:
            start_s = simpledialog.askstring("Start Page", "Enter start page:")
            end_s = simpledialog.askstring("End Page", "Enter end page:")
            start = int(start_s)
            end = int(end_s)
        except Exception:
            show_error("Invalid page numbers")
            return
        # Validate range against total pages
        try:
            total = len(PdfReader(f).pages)
        except Exception:
            total = None
        if total is not None:
            if start < 1 or end < start or end > total:
                show_error(f"Page range must be between 1 and {total} and start ≤ end")
                return
        out = filedialog.asksaveasfilename(title="Save split PDF as", defaultextension=".pdf", filetypes=[("PDF files","*.pdf")])
        if not out: return
        try:
            split_pdf(f, start, end, out)
            show_info(f"Split PDF saved to {out}")
        except Exception as e:
            show_error(f"Failed to split PDF: {e}")

    def annotate_pdf_ui(self):
        # 1) pick PDF and text
        f = filedialog.askopenfilename(title="Select PDF to annotate", filetypes=[("PDF files","*.pdf")])
        if not f:
            return
        text = simpledialog.askstring("Annotation Text", "Enter text to annotate:")
        if not text:
            return
        # 2) render pages and let user click a position
        try:
            if os.name == 'nt' and not self.poppler_path:
                if not self.ensure_poppler():
                    show_error('Poppler missing')
                    return
            pages = convert_from_path(f, dpi=150, poppler_path=self.poppler_path)
        except Exception as e:
            show_error(f"Failed to open PDF: {e}")
            return
        viewer = ctk.CTkToplevel(self)
        viewer.title(f"Annotate: {os.path.basename(f)}")
        viewer.geometry('900x700')
        self.bring_to_front(viewer)
        nav = ctk.CTkFrame(viewer)
        nav.pack(side='top', fill='x', pady=6)
        info_var = ctk.StringVar(value='Click on the page to place the text. Use Prev/Next to change page.')
        ctk.CTkLabel(nav, textvariable=info_var).pack(side='left', padx=6)
        canvas = Canvas(viewer, bg='black', highlightthickness=0, cursor='tcross')
        canvas.pack(fill='both', expand=True)
        state = {'page':0,'ratio':1.0,'pil':None,'tk':None,'click':None}
        page_lbl = ctk.CTkLabel(nav, text=f"Page 1 / {len(pages)}")
        page_lbl.pack(side='right', padx=6)
        def render(n):
            n = max(0, min(n, len(pages)-1))
            pil = pages[n]
            vw, vh = max(viewer.winfo_width()-40, 400), max(viewer.winfo_height()-140, 300)
            iw, ih = pil.size
            ratio = min(vw/iw, vh/ih, 1.0)
            disp = pil.resize((int(iw*ratio), int(ih*ratio)), Image.LANCZOS) if ratio < 1.0 else pil
            tkimg = ImageTk.PhotoImage(disp)
            # center on canvas
            cw, ch = vw, vh
            offx = max(0, (cw - disp.width)//2)
            offy = max(0, (ch - disp.height)//2)
            canvas.delete('all')
            canvas.config(width=cw, height=ch)
            canvas.create_image(offx, offy, anchor='nw', image=tkimg)
            state.update({'page':n,'ratio':ratio,'pil':pil,'tk':tkimg,'click':None,'offx':offx,'offy':offy,'disp_w':disp.width,'disp_h':disp.height})
            page_lbl.configure(text=f"Page {n+1} / {len(pages)}")
        def prev(): render(state['page']-1)
        def next_(): render(state['page']+1)
        def on_click(e):
            # Only accept clicks inside the displayed page image
            offx, offy = state.get('offx',0), state.get('offy',0)
            dw, dh = state.get('disp_w',0), state.get('disp_h',0)
            if not (offx <= e.x <= offx+dw and offy <= e.y <= offy+dh):
                return
            canvas.delete('mark')
            r = 4
            canvas.create_oval(e.x-r, e.y-r, e.x+r, e.y+r, outline='yellow', fill='yellow', tags='mark')
            state['click'] = (e.x, e.y)
        canvas.bind('<Button-1>', on_click)
        ctk.CTkButton(nav, text='⟵ Prev', command=prev).pack(side='right', padx=6)
        ctk.CTkButton(nav, text='Next ⟶', command=next_).pack(side='right', padx=6)
        def place_here():
            if not state['click']:
                show_error('Click a position on the page to place the text.')
                return
            # Map display coords -> original image coords -> PDF coords
            x_disp, y_disp = state['click']
            r = state['ratio'] if state['ratio'] else 1.0
            iw, ih = state['pil'].size
            # adjust for centering offsets
            ox, oy = int((x_disp - state.get('offx',0)) / r), int((y_disp - state.get('offy',0)) / r)
            ox, oy = max(0, min(iw-1, ox)), max(0, min(ih-1, oy))
            # Convert to PDF points proportionally
            try:
                # read target PDF page size
                reader = PdfReader(f)
                pg = reader.pages[state['page']]
                pw = float(getattr(pg.mediabox, 'width', pg.mediabox.right))
                ph = float(getattr(pg.mediabox, 'height', pg.mediabox.top))
            except Exception:
                # fallback to image proportions (approx)
                pw = float(iw)
                ph = float(ih)
            x_pdf = ox / float(iw) * pw
            y_pdf = (ih - oy) / float(ih) * ph  # flip Y
            out = filedialog.asksaveasfilename(title='Save annotated PDF as', defaultextension='.pdf', filetypes=[('PDF files','*.pdf')])
            if not out:
                return
            try:
                annotate_pdf_text(f, out, text, x=x_pdf, y=y_pdf, page_no=state['page'], fontsize=12)
                show_info(f"Annotated PDF saved to {out}")
                viewer.destroy()
            except Exception as e:
                show_error(f"Failed to annotate PDF: {e}")
        ctk.CTkButton(nav, text='Place Text Here', command=place_here).pack(side='right', padx=6)
        viewer.bind('<Configure>', lambda e: render(state['page']))
        render(0)

    def protect_ui(self):
        f = filedialog.askopenfilename(title="Select PDF", filetypes=[("PDF files","*.pdf")])
        if not f: return
        action = simpledialog.askstring("Action", "Type 'add' to add password or 'remove' to remove password:")
        if action not in ['add','remove']: return
        out = filedialog.asksaveasfilename(title="Save PDF as", defaultextension=".pdf", filetypes=[("PDF files","*.pdf")])
        if not out: return
        password = simpledialog.askstring("Password", "Enter password:")
        try:
            if action=='add':
                add_pdf_password(f, out, password)
            else:
                remove_pdf_password(f, password, out)
            show_info(f"PDF saved to {out}")
        except Exception as e:
            show_error(f"Failed to protect/unprotect PDF: {e}")

    def convert_ui(self):
        choice = simpledialog.askstring("Convert", "Type 'pdf2docx' or 'docx2pdf':")
        if choice=='pdf2docx':
            f = filedialog.askopenfilename(title="Select PDF", filetypes=[("PDF files","*.pdf")])
            if not f: return
            out = filedialog.asksaveasfilename(title="Save DOCX as", defaultextension=".docx", filetypes=[("Word files","*.docx")])
            if not out: return
            try: pdf_to_docx(f,out); show_info(f"Saved to {out}")
            except Exception as e: show_error(f"Failed: {e}")
        elif choice=='docx2pdf':
            f = filedialog.askopenfilename(title="Select DOCX", filetypes=[("Word files","*.docx")])
            if not f: return
            out = filedialog.asksaveasfilename(title="Save PDF as", defaultextension=".pdf", filetypes=[("PDF files","*.pdf")])
            if not out: return
            try: docx_to_pdf(f,out); show_info(f"Saved to {out}")
            except Exception as e: show_error(f"Failed: {e}")
        else: show_error("Invalid choice")

    def images_to_pdf_ui(self):
        files = filedialog.askopenfilenames(title="Select Images", filetypes=[("Image files","*.png;*.jpg;*.jpeg")])
        if not files: return
        out = filedialog.asksaveasfilename(title="Save PDF as", defaultextension=".pdf", filetypes=[("PDF files","*.pdf")])
        if not out: return
        try:
            images_to_pdf(files, out)
            show_info(f"PDF saved to {out}")
        except Exception as e:
            show_error(f"Failed to convert images to PDF: {e}")

    def pdf_to_images_ui(self):
        f = filedialog.askopenfilename(title='Select PDF', filetypes=[('PDF Files','*.pdf')])
        if not f:
            return
        # Ensure this app keeps focus after system dialogs
        try:
            self.lift(); self.focus_force()
        except Exception:
            pass
        outdir = filedialog.askdirectory(title='Select output folder for images')
        if not outdir:
            return
        try:
            if os.name == 'nt' and not self.poppler_path:
                if not self.ensure_poppler():
                    show_error('Poppler missing')
                    return
            pages = convert_from_path(f, dpi=150, poppler_path=self.poppler_path)
            base = Path(f).stem
            for i, p in enumerate(pages, 1):
                outp = os.path.join(outdir, f'{base}_page_{i}.png')
                p.save(outp)
            show_info(f'Saved {len(pages)} images to {outdir}')
        except Exception as e:
            show_error(f'Failed to convert PDF to images: {e}')

if __name__ == '__main__':
    app = SmartPDFApp()
    app.mainloop()
