import io, os, ctypes
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import cv2
import numpy as np
from PIL import Image, ImageTk
import pytesseract
from pypdf import PdfReader, PdfWriter

try:
    ctypes.windll.shcore.SetProcessDpiAwareness(1)   # crisp UI on Windows 11
except Exception:
    pass

# ---------- Tesseract ----------
for _p in (r"C:\Program Files\Tesseract-OCR\tesseract.exe",
           r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"):
    if os.path.exists(_p):
        pytesseract.pytesseract.tesseract_cmd = _p
        break


def ocr_lang():
    try:
        langs = pytesseract.get_languages(config="")
    except Exception:
        return None
    use = [l for l in ("eng", "mal") if l in langs]
    return "+".join(use) if use else None


# ---------- Image processing ----------
def order_pts(pts):
    s = pts.sum(axis=1)
    d = np.diff(pts, axis=1).ravel()
    return np.array([pts[np.argmin(s)], pts[np.argmin(d)],
                     pts[np.argmax(s)], pts[np.argmax(d)]], dtype="float32")


def auto_crop(pil):
    img = np.array(pil)
    h, w = img.shape[:2]
    gray = cv2.cvtColor(img, cv2.COLOR_RGB2GRAY)
    blur = cv2.GaussianBlur(gray, (5, 5), 0)
    _, th = cv2.threshold(blur, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    border = np.concatenate([th[0, :], th[-1, :], th[:, 0], th[:, -1]])
    if border.mean() > 127:
        th = 255 - th
    th = cv2.morphologyEx(th, cv2.MORPH_CLOSE, np.ones((15, 15), np.uint8))
    cnts, _ = cv2.findContours(th, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    if not cnts:
        return pil
    c = max(cnts, key=cv2.contourArea)
    if cv2.contourArea(c) < 0.15 * h * w:
        return pil
    box = order_pts(cv2.boxPoints(cv2.minAreaRect(c)))
    tl, tr, br, bl = box
    W = int(max(np.linalg.norm(br - bl), np.linalg.norm(tr - tl)))
    H = int(max(np.linalg.norm(tr - br), np.linalg.norm(tl - bl)))
    if W < 50 or H < 50:
        return pil
    dst = np.array([[0, 0], [W - 1, 0], [W - 1, H - 1], [0, H - 1]], dtype="float32")
    M = cv2.getPerspectiveTransform(box, dst)
    return Image.fromarray(cv2.warpPerspective(img, M, (W, H), flags=cv2.INTER_CUBIC,
                                               borderMode=cv2.BORDER_REPLICATE))


_LUT = np.clip((np.arange(256) - 40) * 255.0 / (215 - 40), 0, 255).astype("uint8")


def whiten(pil):
    img = np.array(pil.convert("RGB"))
    h, w = img.shape[:2]
    out = np.empty_like(img)
    for i in range(3):
        ch = img[:, :, i]
        small = cv2.resize(ch, None, fx=0.25, fy=0.25, interpolation=cv2.INTER_AREA)
        small = cv2.dilate(small, np.ones((5, 5), np.uint8))
        small = cv2.medianBlur(small, 21)
        bg = cv2.resize(small, (w, h), interpolation=cv2.INTER_LINEAR)
        out[:, :, i] = cv2.divide(ch, bg, scale=255)
    return Image.fromarray(cv2.LUT(out, _LUT))


def stack_pages(a, b, vertical=True):
    if vertical:
        w = max(a.width, b.width)
        a = a.resize((w, int(a.height * w / a.width)))
        b = b.resize((w, int(b.height * w / b.width)))
        c = Image.new("RGB", (w, a.height + b.height), "white")
        c.paste(a, (0, 0)); c.paste(b, (0, a.height))
    else:
        h = max(a.height, b.height)
        a = a.resize((int(a.width * h / a.height), h))
        b = b.resize((int(b.width * h / b.height), h))
        c = Image.new("RGB", (a.width + b.width, h), "white")
        c.paste(a, (0, 0)); c.paste(b, (a.width, 0))
    return c


# ---------- WIA scanning ----------
PNG_FORMAT = "{B96B3CAF-0728-11D3-9D7B-0000F81EF32E}"
PAPER_EMPTY = -2145320957   # 0x80210003


def list_scanners():
    import win32com.client
    dm = win32com.client.Dispatch("WIA.DeviceManager")
    res = []
    for i in range(1, dm.DeviceInfos.Count + 1):
        info = dm.DeviceInfos.Item(i)
        if info.Type == 1:
            res.append((info.Properties("Name").Value, info))
    return res


def _set(owner, pid, val):
    try:
        owner.Properties(str(pid)).Value = val
    except Exception:
        pass


def _set_max(item, pid, val):
    """Set an extent, clamped to what the scanner supports."""
    try:
        p = item.Properties(str(pid))
        try:
            mx = p.SubTypeMax
            if mx and val > mx:
                val = mx
        except Exception:
            pass
        p.Value = val
    except Exception:
        pass


def wia_scan_pages(info, source, dpi, mode, size_in):
    """Generator: yields one PIL image per scanned page."""
    dev = info.Connect()
    item = dev.Items(1)
    handling = {"Flatbed": 2, "Feeder (one side)": 1, "Duplex (both sides)": 5}[source]
    _set(dev, 3088, handling)                        # document handling
    if source != "Flatbed":
        _set(dev, 3096, 0)                           # all pages
    _set(item, 6147, dpi); _set(item, 6148, dpi)     # resolution
    _set(item, 4103, {"color": 3, "gray": 2, "bw": 0}[mode])
    if size_in:   # None = scanner default (full area / auto size)
        _set(item, 6149, 0); _set(item, 6150, 0)
        _set_max(item, 6151, int(size_in[0] * dpi))
        _set_max(item, 6152, int(size_in[1] * dpi))
    count = 0
    while True:
        try:
            f = item.Transfer(PNG_FORMAT)
        except Exception as e:
            if getattr(e, "hresult", None) == PAPER_EMPTY and count > 0:
                return
            if getattr(e, "hresult", None) == PAPER_EMPTY:
                raise RuntimeError("Feeder-il paper illa.")
            raise
        img = Image.open(io.BytesIO(bytes(f.FileData.BinaryData))).convert("RGB")
        img.load()
        count += 1
        yield img
        if source == "Flatbed":
            return


# ---------- UI ----------
BG = "#f3f3f3"
CELL_W = 190


class App(tk.Tk):
    PAGE_SIZES = {"US Legal (8.5x14 in)": (8.5, 14), "A4 (8.27x11.69 in)": (8.27, 11.69),
                  "US Letter (8.5x11 in)": (8.5, 11), "A3 (11.69x16.54 in)": (11.69, 16.54),
                  "A5 (5.83x8.27 in)": (5.83, 8.27), "A6 (4.13x5.83 in)": (4.13, 5.83),
                  "B5 (6.93x9.84 in)": (6.93, 9.84),
                  "Auto (scanner default)": None, "Custom size...": "custom"}
    MODES = {"24-bit Color": "color", "8-bit Gray": "gray", "Black & White": "bw"}

    def __init__(self):
        super().__init__()
        self.title("Smart Scanner")
        self.geometry("1250x760")
        self.configure(bg=BG)
        self.option_add("*Font", ("Segoe UI", 10))
        self.pages, self.selected, self.anchor = [], set(), None
        self.cells, self.cache, self.scanners = [], {}, []

        self.v_crop = tk.BooleanVar(value=True)
        self.v_white = tk.BooleanVar(value=False)
        self.v_ocr = tk.BooleanVar(value=True)

        self.build_toolbar()
        body = tk.Frame(self, bg=BG); body.pack(fill="both", expand=True)
        self.build_sidebar(body)
        self.build_grid(body)
        self.status = tk.Label(self, text="Ready", anchor="w", bg="#e8e8e8", padx=8)
        self.status.pack(fill="x", side="bottom")

        self.bind("<Delete>", lambda e: self.delete())
        self.bind("<Control-a>", lambda e: self.select_all())
        self.bind_all("<MouseWheel>", lambda e: self.canvas.yview_scroll(-int(e.delta / 120), "units"))
        self.after(200, self.find_scanners)

    # ----- layout -----
    def build_toolbar(self):
        bar = tk.Frame(self, bg="white", bd=0, highlightthickness=1, highlightbackground="#d0d0d0")
        bar.pack(fill="x")

        def tb(icon, text, cmd):
            b = tk.Button(bar, text=f"{icon}\n{text}", command=cmd, relief="flat", bg="white",
                          activebackground="#dbeafe", width=9, pady=4, font=("Segoe UI", 9))
            b.pack(side="left", padx=1, pady=3)

        def sep():
            tk.Frame(bar, width=1, bg="#d0d0d0").pack(side="left", fill="y", padx=4, pady=6)

        tb("📷", "Scan", self.scan)
        tb("📂", "Import", self.import_images)
        sep()
        tb("📄", "Save PDF", self.save_pdf_dialog)
        tb("🖼", "Save Images", self.save_images_dialog)
        tb("📝", "Save Text", self.save_text)
        sep()
        tb("⬜", "White BG", self.white_all)
        tb("✂", "Auto Crop", self.crop_selected)
        tb("⟳", "Rotate", self.rotate)
        tb("🔗", "Merge 2→1", self.merge_two)
        sep()
        tb("⬆", "Move Up", lambda: self.move(-1))
        tb("⬇", "Move Down", lambda: self.move(1))
        tb("🔍", "Preview", self.open_viewer)
        sep()
        tb("❌", "Delete", self.delete)
        tb("🧹", "Clear", self.clear)

    def build_sidebar(self, parent):
        sb = tk.Frame(parent, bg=BG, width=250); sb.pack(side="left", fill="y", padx=10, pady=8)
        sb.pack_propagate(False)

        def lab(t):
            tk.Label(sb, text=t, bg=BG, anchor="w").pack(fill="x", pady=(10, 1))

        def combo(values, default=0):
            c = ttk.Combobox(sb, values=values, state="readonly")
            c.current(default); c.pack(fill="x"); return c

        lab("Device:")
        self.c_dev = combo(["(searching...)"])
        lab("Paper source:")
        self.c_src = combo(["Flatbed", "Feeder (one side)", "Duplex (both sides)"], 2)
        lab("Page size:")
        self.c_size = combo(list(self.PAGE_SIZES))
        self.c_size.bind("<<ComboboxSelected>>", lambda e: self.toggle_custom())
        self.custom_fr = tk.Frame(sb, bg=BG)
        self.e_w = ttk.Entry(self.custom_fr, width=7); self.e_w.insert(0, "210")
        self.e_h = ttk.Entry(self.custom_fr, width=7); self.e_h.insert(0, "297")
        self.c_unit = ttk.Combobox(self.custom_fr, values=["mm", "inch"], width=5, state="readonly")
        self.c_unit.current(0)
        tk.Label(self.custom_fr, text="W", bg=BG).pack(side="left")
        self.e_w.pack(side="left", padx=2)
        tk.Label(self.custom_fr, text="H", bg=BG).pack(side="left")
        self.e_h.pack(side="left", padx=2)
        self.c_unit.pack(side="left", padx=2)
        lab("Resolution:")
        self.c_dpi = combo(["100 dpi", "150 dpi", "200 dpi", "300 dpi", "400 dpi", "600 dpi"], 3)
        lab("Bit depth:")
        self.c_mode = combo(list(self.MODES))

        tk.Label(sb, text="After scan:", bg=BG, anchor="w", font=("Segoe UI", 10, "bold")).pack(fill="x", pady=(18, 2))
        for t, v in (("Auto crop paper", self.v_crop), ("Make background white", self.v_white),
                     ("OCR (searchable PDF)", self.v_ocr)):
            tk.Checkbutton(sb, text=t, variable=v, bg=BG, anchor="w", activebackground=BG).pack(fill="x")

        tk.Button(sb, text="▶  Scan", command=self.scan, bg="#2563eb", fg="white", relief="flat",
                  font=("Segoe UI", 12, "bold"), pady=8, activebackground="#1d4ed8",
                  activeforeground="white").pack(fill="x", pady=22)

    def build_grid(self, parent):
        wrap = tk.Frame(parent, bg="white", highlightthickness=1, highlightbackground="#d0d0d0")
        wrap.pack(side="left", fill="both", expand=True, padx=(0, 8), pady=8)
        self.canvas = tk.Canvas(wrap, bg="white", highlightthickness=0)
        vs = ttk.Scrollbar(wrap, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=vs.set)
        vs.pack(side="right", fill="y"); self.canvas.pack(side="left", fill="both", expand=True)
        self.inner = tk.Frame(self.canvas, bg="white")
        self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.bind("<Configure>", lambda e: self.layout())
        self.canvas.bind("<Button-1>", lambda e: self.set_sel(set()))

    # ----- helpers -----
    def busy(self, msg):
        self.status.config(text=msg); self.config(cursor="watch"); self.update()

    def idle(self, msg=None):
        self.config(cursor="")
        self.status.config(text=msg or f"{len(self.pages)} page(s)")

    def thumb(self, img):
        k = id(img)
        if k not in self.cache:
            t = img.copy(); t.thumbnail((CELL_W - 30, 230))
            self.cache[k] = (img, ImageTk.PhotoImage(t))
        return self.cache[k][1]

    def refresh(self):
        live = {id(p) for p in self.pages}
        self.cache = {k: v for k, v in self.cache.items() if k in live}
        for c in self.cells:
            c.destroy()
        self.cells = []
        for i, p in enumerate(self.pages):
            f = tk.Frame(self.inner, bg="white", padx=4, pady=4)
            im = tk.Label(f, image=self.thumb(p), bg="white", bd=1, relief="solid")
            im.pack()
            tk.Label(f, text=str(i + 1), bg="white", fg="#555").pack()
            for w in (f, im):
                w.bind("<Button-1>", lambda e, i=i: self.click(e, i))
                w.bind("<Double-Button-1>", lambda e, i=i: self.open_viewer(i))
            self.cells.append(f)
        self.paint(); self.layout(); self.idle()

    def paint(self):
        for i, f in enumerate(self.cells):
            f.config(bg="#3b82f6" if i in self.selected else "white")
            for ch in f.winfo_children()[1:]:
                ch.config(bg="#3b82f6" if i in self.selected else "white",
                          fg="white" if i in self.selected else "#555")

    def layout(self):
        cols = max(1, self.canvas.winfo_width() // CELL_W)
        for i, f in enumerate(self.cells):
            f.grid(row=i // cols, column=i % cols, padx=6, pady=6)
        self.inner.update_idletasks()
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def set_sel(self, s):
        self.selected = s; self.paint()

    def click(self, e, i):
        if e.state & 0x4:                      # Ctrl
            self.selected ^= {i}; self.anchor = i
        elif e.state & 0x1 and self.anchor is not None:   # Shift
            a, b = sorted((self.anchor, i)); self.selected = set(range(a, b + 1))
        else:
            self.selected = {i}; self.anchor = i
        self.paint()

    def select_all(self):
        self.set_sel(set(range(len(self.pages))))

    def targets(self):
        return sorted(self.selected) if self.selected else list(range(len(self.pages)))

    def add_page(self, img):
        if self.v_crop.get():
            img = auto_crop(img)
        if self.v_white.get():
            img = whiten(img)
        self.pages.append(img)
        self.refresh()

    # ----- scanning / import -----
    def find_scanners(self):
        try:
            self.scanners = list_scanners()
        except Exception:
            self.scanners = []
        names = [n for n, _ in self.scanners] or ["(no scanner found)"]
        self.c_dev.config(values=names); self.c_dev.current(0)

    def toggle_custom(self):
        if self.PAGE_SIZES[self.c_size.get()] == "custom":
            self.custom_fr.pack(fill="x", pady=(4, 0), after=self.c_size)
        else:
            self.custom_fr.pack_forget()

    def get_size(self):
        size = self.PAGE_SIZES[self.c_size.get()]
        if size == "custom":
            w, h = float(self.e_w.get()), float(self.e_h.get())
            if self.c_unit.get() == "mm":
                w, h = w / 25.4, h / 25.4
            return (w, h)
        return size

    def scan(self):
        if not self.scanners:
            self.find_scanners()
        if not self.scanners:
            messagebox.showerror("Scanner", "Scanner kandilla. USB connect cheythu driver install aanennu check cheyyuka.")
            return
        info = self.scanners[self.c_dev.current()][1]
        src = self.c_src.get()
        dpi = int(self.c_dpi.get().split()[0])
        mode = self.MODES[self.c_mode.get()]
        try:
            size = self.get_size()
        except ValueError:
            messagebox.showerror("Page size", "Custom size-il number mathram type cheyyuka (e.g. 210 and 297).")
            return
        try:
            while True:
                self.busy("Scanning...")
                n = 0
                for img in wia_scan_pages(info, src, dpi, mode, size):
                    n += 1
                    self.busy(f"Processing page {n}...")
                    self.add_page(img)
                if src != "Flatbed" or not messagebox.askyesno("Scan", "Next page scan cheyyano?"):
                    break
        except Exception as e:
            messagebox.showerror("Scan error", str(e))
        self.idle()

    def import_images(self):
        files = filedialog.askopenfilenames(filetypes=[("Images", "*.png *.jpg *.jpeg *.bmp *.tif *.tiff")])
        for f in files:
            self.busy(f"Loading {os.path.basename(f)}")
            self.add_page(Image.open(f).convert("RGB"))
        self.idle()

    # ----- edit -----
    def white_all(self):
        idx = self.targets()
        for n, i in enumerate(idx):
            self.busy(f"White background {n+1}/{len(idx)}")
            self.pages[i] = whiten(self.pages[i])
        self.refresh()

    def crop_selected(self):
        for i in self.targets():
            self.pages[i] = auto_crop(self.pages[i])
        self.refresh()

    def rotate(self):
        for i in self.targets():
            self.pages[i] = self.pages[i].rotate(-90, expand=True)
        self.refresh()

    def delete(self):
        for i in sorted(self.selected, reverse=True):
            del self.pages[i]
        self.selected = set(); self.refresh()

    def clear(self):
        if self.pages and messagebox.askyesno("Clear", "Ella pageum delete cheyyano?"):
            self.pages = []; self.selected = set(); self.refresh()

    def move(self, d):
        s = sorted(self.selected)
        if not s or (d < 0 and s[0] == 0) or (d > 0 and s[-1] == len(self.pages) - 1):
            return
        for i in (s if d < 0 else reversed(s)):
            self.pages[i], self.pages[i + d] = self.pages[i + d], self.pages[i]
        self.selected = {i + d for i in s}
        self.refresh()

    def merge_two(self):
        s = sorted(self.selected)
        if len(s) != 2:
            messagebox.showinfo("Merge", "Randu page select cheyyuka (Ctrl + click).")
            return
        ans = messagebox.askyesnocancel("Merge 2 → 1", "Yes = Top-Bottom\nNo = Side-by-side")
        if ans is None:
            return
        self.pages[s[0]] = stack_pages(self.pages[s[0]], self.pages[s[1]], ans)
        del self.pages[s[1]]
        self.selected = {s[0]}; self.refresh()

    def open_viewer(self, i=None):
        if i is None or not isinstance(i, int):
            s = sorted(self.selected)
            if not s:
                return
            i = s[0]
        top = tk.Toplevel(self); top.title(f"Page {i+1}")
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        p = self.pages[i]
        r = min(sw * 0.8 / p.width, sh * 0.8 / p.height, 1.0)
        ph = ImageTk.PhotoImage(p.resize((int(p.width * r), int(p.height * r))))
        lb = tk.Label(top, image=ph); lb.image = ph; lb.pack()

    # ----- save -----
    def need_pages(self):
        if not self.pages:
            messagebox.showinfo("Save", "Pages onnum illa.")
            return False
        return True

    def save_pdf_dialog(self):
        if not self.need_pages():
            return
        path = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF", "*.pdf")])
        if not path:
            return
        try:
            writer = PdfWriter()
            lang = ocr_lang() if self.v_ocr.get() else None
            if self.v_ocr.get() and not lang:
                messagebox.showwarning("OCR", "Tesseract kandilla. OCR illaathe save cheyyunnu.")
            for i, p in enumerate(self.pages):
                self.busy(f"Saving page {i+1}/{len(self.pages)}" + (" (OCR)" if lang else ""))
                if lang:
                    data = pytesseract.image_to_pdf_or_hocr(p, extension="pdf", lang=lang)
                else:
                    buf = io.BytesIO(); p.save(buf, "PDF", resolution=200); data = buf.getvalue()
                writer.add_page(PdfReader(io.BytesIO(data)).pages[0])
            with open(path, "wb") as f:
                writer.write(f)
            self.idle("Saved: " + path)
        except Exception as e:
            self.idle(); messagebox.showerror("Save error", str(e))

    def save_images_dialog(self):
        if not self.need_pages():
            return
        path = filedialog.asksaveasfilename(defaultextension=".jpg",
                                            filetypes=[("JPEG", "*.jpg"), ("PNG", "*.png")])
        if not path:
            return
        base, ext = os.path.splitext(path)
        for i, p in enumerate(self.pages):
            name = path if len(self.pages) == 1 else f"{base}_{i+1:03d}{ext}"
            p.save(name, quality=92)
        self.idle("Saved images")

    def save_text(self):
        if not self.need_pages():
            return
        lang = ocr_lang()
        if not lang:
            messagebox.showerror("OCR", "Tesseract install cheyyuka.")
            return
        path = filedialog.asksaveasfilename(defaultextension=".txt", filetypes=[("Text", "*.txt")])
        if not path:
            return
        out = []
        for i, p in enumerate(self.pages):
            self.busy(f"OCR {i+1}/{len(self.pages)}")
            out.append(pytesseract.image_to_string(p, lang=lang))
        with open(path, "w", encoding="utf-8") as f:
            f.write("\n\f\n".join(out))
        self.idle("Saved text")


if __name__ == "__main__":
    App().mainloop()
