# neo_qa_console.py
"""
Neo QA Console 💎
Light Futuristic Glass theme with animated teal-silver shimmer background,
frosted central panel, glowing teal buttons and progress popups.

Run:
    python neo_qa_console.py

Requires:
    pip install ttkbootstrap pillow pandas openpyxl DrissionPage
"""
import os
import sys
import time
import json
import ast
import re
import threading
import traceback
from datetime import datetime
from tkinter import filedialog, scrolledtext, messagebox
import ttkbootstrap as ttk
from ttkbootstrap.constants import *
from PIL import Image, ImageTk, ImageDraw, ImageFilter, ImageFont
import pandas as pd

# --------------------------------------------
# CONFIG / THEME
# -------------------------
DEFAULT_START_FOLDER = os.path.expanduser("~")
LOG_FONT = ("Consolas", 12)
SHIMMER_FPS = 60
SHIMMER_SPEED = 0.8

BG_TEAL = (17, 137, 139)
BG_SILVER = (234, 238, 241)
PANEL_RGBA = (245, 250, 252, 220)
BUTTON_BG = "#0fb8c6"
BUTTON_ACTIVE = "#0ad1d8"
ACCENT_TEXT = "#08323a"
LOG_BG = "#f6fbfc"
LOG_TEXT = "#023233"

CHECK_WORDS = [
    "&amp", "&lt", "&nbsp", "&quot", "&deg", "&#", "</", "&reg", "<br",
    "<sup", "&apos", "&plus", "&gt;", "<frame>", "<span>", "<style>",
    "<p>", "<footer>", "\u2009", "\xa0", "background:", "border:", "font-size:", "color:"
]

log_lock = threading.Lock()
output_box = None

def insert_log(text: str, tag: str = None):
    global output_box
    if output_box is None:
        print(text, end="")
        return
    try:
        with log_lock:
            output_box.configure(state="normal")
            output_box.insert("end", text)
            if tag:
                try:
                    output_box.tag_add(tag, "end-1c linestart", "end-1c")
                except Exception:
                    pass
            output_box.see("end")
            output_box.configure(state="disabled")
    except Exception:
        print(text, end="")

# -------------------------
# Animated shimmer
# -------------------------
class ShimmerBackground:
    def __init__(self, root, canvas, width, height):
        self.root = root
        self.canvas = canvas
        self.width = max(800, width)
        self.height = max(600, height)
        self.phase = 0.0
        self.photo = None
        self.canvas_img_id = None
        self._running = False
        self._lock = threading.Lock()
        self._generate_frame()
        self.start()

    def _generate_gradient(self, w, h, phase):
        base = Image.new("RGB", (w, h), BG_SILVER)
        draw = ImageDraw.Draw(base)
        for y in range(h):
            t = y / (h - 1)
            r = int(BG_SILVER[0] * (1 - t) + BG_TEAL[0] * t * 0.22)
            g = int(BG_SILVER[1] * (1 - t) + BG_TEAL[1] * t * 0.22)
            b = int(BG_SILVER[2] * (1 - t) + BG_TEAL[2] * t * 0.22)
            draw.line([(0, y), (w, y)], fill=(r, g, b))
        band = Image.new("RGBA", (w, h), (0,0,0,0))
        band_draw = ImageDraw.Draw(band)
        cx = int(w * (0.5 + 0.25 * (0.6 * (phase % 1.0))))
        cy = int(h * 0.4)
        rx = int(w * 0.95)
        ry = int(h * 0.55)
        band_color = (12, 200, 195, 60)
        band_draw.ellipse((cx-rx, cy-ry, cx+rx, cy+ry), fill=band_color)
        band = band.filter(ImageFilter.GaussianBlur(radius=40))
        out = Image.alpha_composite(base.convert("RGBA"), band)
        return out.convert("RGB")

    def _generate_frame(self):
        w = self.width
        h = self.height
        img = self._generate_gradient(w, h, self.phase)
        self.photo = ImageTk.PhotoImage(img)
        with self._lock:
            if self.canvas_img_id is None:
                self.canvas_img_id = self.canvas.create_image(0, 0, anchor="nw", image=self.photo)
            else:
                self.canvas.itemconfigure(self.canvas_img_id, image=self.photo)

    def start(self):
        if self._running:
            return
        self._running = True
        self._tick()

    def stop(self):
        self._running = False

    def _tick(self):
        if not self._running:
            return
        self.phase += SHIMMER_SPEED / SHIMMER_FPS
        self._generate_frame()
        self.root.after(int(1000 / SHIMMER_FPS), self._tick)

    def resize(self, width, height):
        self.width = max(800, width)
        self.height = max(600, height)
        self._generate_frame()

# -------------------------
# Junk helper
# -------------------------
def contains_check_words(cell) -> bool:
    if pd.isna(cell):
        return False
    s = str(cell)
    return any(word in s for word in CHECK_WORDS)

# -------------------------
# Merge / Junk / Website
# -------------------------
def merge_excel_files_with_progress(file_list, output_path, progress_cb=None):
    start = time.time()
    dfs = []
    total = len(file_list)
    processed = 0
    for fp in file_list:
        try:
            df = pd.read_excel(fp, engine="openpyxl", keep_default_na=False)
            dfs.append(df)
            insert_log(f"  ✓ Read {os.path.basename(fp)}\n")
        except Exception as e:
            insert_log(f"  ⚠️ Failed reading {os.path.basename(fp)}: {e}\n", "warning")
        processed += 1
        if progress_cb:
            elapsed = time.time() - start
            avg = elapsed / processed if processed else 0.0
            remaining = total - processed
            eta = int(remaining * avg)
            progress_cb(processed, total, time.strftime("%H:%M:%S", time.gmtime(eta)))
    if not dfs:
        raise RuntimeError("No readable Excel files found.")
    merged = pd.concat(dfs, ignore_index=True)
    merged.to_excel(output_path, index=False, engine="openpyxl")
    insert_log(f"✅ Merged file saved: {output_path}\n")

def merge_json_files_with_progress(file_list, output_path, progress_cb=None):
    start = time.time()
    merged = []
    total = len(file_list)
    processed = 0
    for fp in file_list:
        try:
            with open(fp, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, list):
                merged.extend(data)
            else:
                merged.append(data)
            insert_log(f"  ✓ Read {os.path.basename(fp)}\n")
        except Exception as e:
            insert_log(f"  ⚠️ Failed reading {os.path.basename(fp)}: {e}\n", "warning")
        processed += 1
        if progress_cb:
            elapsed = time.time() - start
            avg = elapsed / processed if processed else 0.0
            remaining = total - processed
            eta = int(remaining * avg)
            progress_cb(processed, total, time.strftime("%H:%M:%S", time.gmtime(eta)))
    with open(output_path, "w", encoding="utf-8") as out:
        json.dump(merged, out, indent=2, ensure_ascii=False)
    insert_log(f"✅ JSON merged -> {output_path}\n")

def junk_character_check_with_progress(input_file, output_file, progress_cb=None):
    try:
        from openpyxl import load_workbook
        from openpyxl.styles import PatternFill
    except Exception:
        raise RuntimeError("openpyxl is required for junk_character_check")
    df = pd.read_excel(input_file, engine="openpyxl")
    total = len(df)
    start = time.time()
    df['Junk_Character_Found'] = False
    for i, row in df.iterrows():
        found = False
        for v in row:
            if contains_check_words(v):
                found = True
                break
        df.at[i, 'Junk_Character_Found'] = found
        if progress_cb:
            processed = i + 1
            elapsed = time.time() - start
            avg = elapsed / processed if processed else 0.0
            remaining = total - processed
            eta = int(remaining * avg)
            progress_cb(processed, total, time.strftime("%H:%M:%S", time.gmtime(eta)))
    df.to_excel(output_file, index=False, engine="openpyxl")
    wb = load_workbook(output_file)
    ws = wb.active
    red_fill = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")
    for row_idx, row in df.iterrows():
        for col_idx, cell_value in enumerate(row):
            try:
                if contains_check_words(cell_value):
                    ws.cell(row=row_idx + 2, column=col_idx + 1).fill = red_fill
            except Exception:
                pass
    wb.save(output_file)
    insert_log(f"✅ Junk check saved -> {output_file}\n")

def website_value_check_with_progress(input_file, url_col, value_col, output_file, wait_time=0, progress_cb=None):
    import unicodedata
    import time as _t
    from DrissionPage import ChromiumPage, ChromiumOptions

    df = pd.read_excel(input_file, engine="openpyxl")
    total = len(df)
    start = time.time()
    results = []

    options = ChromiumOptions().auto_port()
    options.headless(False)  # set True for headless
    options.incognito(True)
    options.set_argument("--no-sandbox")
    options.set_argument("--disable-setuid-sandbox")
    options.set_argument("--disable-web-security")
    options.set_argument("--ignore-certificate-errors")
    options.set_argument("--start-maximized")
    page = ChromiumPage(addr_or_opts=options)

    def normalize_browser(text):
        if isinstance(text, float):
            if text.is_integer():
                text = str(int(text))
            else:
                text = str(text)
            return text
        if isinstance(text, int):
            return str(text)
        if not isinstance(text, str):
            return ""
        text = text.strip().lower()
        text = unicodedata.normalize("NFKD", text)
        text = re.sub(r"\s+", " ", text)
        return text

    def normalize_excel(text):
        if isinstance(text, float):
            if text.is_integer():
                text = str(int(text))
            else:
                text = str(text)
            return text
        if isinstance(text, int):
            return str(text)
        if not isinstance(text, str):
            return ""
        text = text.strip().lower()
        text = unicodedata.normalize("NFKD", text)
        return text

    for idx, row in df.iterrows():
        url = str(row.get(url_col, "")).strip()
        value = normalize_excel(row.get(value_col, ""))

        if not url:
            status = "⚠️ Blank URL"
        elif not value:
            status = "⚠️ Blank Value"
        else:
            try:
                page.clear_cache()
                page.get(url)
                _t.sleep(wait_time)
                html_data = page.html
                page_text = normalize_browser(html_data)
                if not page_text:
                    status = "❌ Could not fetch page"
                elif value in page_text:
                    status = "✅ Found"
                else:
                    status = "❌ Not Found"
            except Exception as e:
                status = f"❌ Error: {e}"

        results.append({
            "row": idx + 1,
            "url_checked": url,
            "value_searched": row.get(value_col, ""),
            "status": status
        })
        insert_log(f"Row {idx+1}: {status}\n")

        if progress_cb:
            processed = idx + 1
            elapsed = time.time() - start
            avg = elapsed / processed if processed else 0.0
            remaining = total - processed
            eta = int(remaining * avg)
            progress_cb(processed, total, time.strftime("%H:%M:%S", time.gmtime(eta)))

    try:
        page.close()
    except Exception:
        pass

    pd.DataFrame(results).to_excel(output_file, index=False, engine="openpyxl")
    insert_log(f"✅ Website check report saved -> {output_file}\n")

# -------------------------
# Run popup
# -------------------------
class RunPopup:
    def __init__(self, parent, title, task_fn, task_args=(), allow_cancel=False):
        self.parent = parent
        self.task_fn = task_fn
        self.task_args = task_args
        self.top = ttk.Toplevel(parent)
        self.top.title(title)
        self.top.transient(parent)
        self.top.grab_set()
        self.top.geometry("560x220")
        self.top.resizable(False, False)

        ttk.Label(self.top, text=title, font=("Consolas", 14, "bold"), foreground=ACCENT_TEXT).pack(pady=(10,6))
        self.progress_var = ttk.DoubleVar(value=0.0)
        self.progress = ttk.Progressbar(self.top, variable=self.progress_var, maximum=100, bootstyle="success")
        self.progress.pack(fill="x", padx=20, pady=8)
        self.stats_label = ttk.Label(self.top, text="Progress: 0 / 0    ETA: 00:00:00", font=("Consolas", 11))
        self.stats_label.pack(pady=(4,6))
        self.status = ttk.Label(self.top, text="Status: Waiting to start...", font=("Consolas", 10))
        self.status.pack(padx=20, fill="x")

        btn_frame = ttk.Frame(self.top)
        btn_frame.pack(pady=10)
        self.cancel_requested = False
        if allow_cancel:
            self.cancel_btn = ttk.Button(btn_frame, text="Cancel", command=self._on_cancel, bootstyle="danger-outline")
            self.cancel_btn.pack(side="left", padx=6)
        self.close_btn = ttk.Button(btn_frame, text="Close", command=self._on_close, state="disabled")
        self.close_btn.pack(side="left", padx=6)

        self._start_time = None
        self._total = 0
        self._processed = 0
        threading.Thread(target=self._run_task_thread, daemon=True).start()

    def _on_cancel(self):
        self.cancel_requested = True
        insert_log("⚠️ Cancel requested by user.\n", "warning")
        self.status.configure(text="Status: Cancel requested...")

    def _on_close(self):
        try:
            self.top.destroy()
        except Exception:
            pass

    def progress_cb(self, processed, total, eta_str):
        self._processed = processed
        self._total = total
        pct = int((processed/total)*100) if total else 0
        def upd():
            self.progress_var.set(pct)
            self.stats_label.configure(text=f"Progress: {processed} / {total}    ETA: {eta_str}")
            self.status.configure(text=f"Status: Running... {pct}%")
        self.top.after(1, upd)

    def _run_task_thread(self):
        try:
            self._start_time = time.time()
            try:
                self.task_fn(*self.task_args, progress_cb=self.progress_cb)
            except TypeError:
                try:
                    self.task_fn(*self.task_args, self.progress_cb)
                except TypeError:
                    self.task_fn(*self.task_args)
            elapsed = int(time.time() - self._start_time)
            elapsed_str = time.strftime("%H:%M:%S", time.gmtime(elapsed))
            insert_log(f"✅ Task completed in {elapsed_str}.\n")
            def finish_ui():
                self.progress_var.set(100)
                self.stats_label.configure(text=f"Progress: {self._total} / {self._total}    ETA: 00:00:00")
                self.status.configure(text=f"Status: Completed in {elapsed_str}")
                self.close_btn.configure(state="normal")
            self.top.after(10, finish_ui)
        except Exception as e:
            insert_log(f"❌ Task failed: {e}\n{traceback.format_exc()}\n", "error")
            def fail_ui():
                self.status.configure(text=f"Status: Failed: {e}")
                self.close_btn.configure(state="normal")
            self.top.after(10, fail_ui)

# -------------------------
# Popup helpers (no ICS)
# -------------------------
def popup_for_merge_excel():
    files = filedialog.askopenfilenames(
        title="Select Excel files to merge",
        initialdir=DEFAULT_START_FOLDER,
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    if not files:
        return
    default_out = os.path.join(os.path.dirname(files[0]), "merged_output.xlsx")
    out = filedialog.asksaveasfilename(
        title="Save merged Excel as",
        defaultextension=".xlsx",
        initialfile=os.path.basename(default_out),
        initialdir=os.path.dirname(files[0]),
        filetypes=[("Excel", "*.xlsx")]
    )
    if not out:
        return
    insert_log(f"📁 Starting Excel merge: {len(files)} files -> {out}\n")
    RunPopup(root, "Merging Excel Files", merge_excel_files_with_progress, task_args=(files, out))

def popup_for_merge_json():
    files = filedialog.askopenfilenames(
        title="Select JSON files to merge",
        initialdir=DEFAULT_START_FOLDER,
        filetypes=[("JSON files", "*.json")]
    )
    if not files:
        return
    default_out = os.path.join(os.path.dirname(files[0]), "merged_json.json")
    out = filedialog.asksaveasfilename(
        title="Save merged JSON as",
        defaultextension=".json",
        initialfile=os.path.basename(default_out),
        initialdir=os.path.dirname(files[0]),
        filetypes=[("JSON", "*.json")]
    )
    if not out:
        return
    insert_log(f"📁 Starting JSON merge: {len(files)} files -> {out}\n")
    RunPopup(root, "Merging JSON Files", merge_json_files_with_progress, task_args=(files, out))

def popup_for_junk_check():
    file = filedialog.askopenfilename(
        title="Select Excel file for Junk Character Check",
        initialdir=DEFAULT_START_FOLDER,
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    if not file:
        return
    default_out = os.path.splitext(file)[0] + "_checked.xlsx"
    out = filedialog.asksaveasfilename(
        title="Save checked file as",
        defaultextension=".xlsx",
        initialfile=os.path.basename(default_out),
        initialdir=os.path.dirname(file),
        filetypes=[("Excel", "*.xlsx")]
    )
    if not out:
        return
    insert_log(f"🔎 Starting Junk Character Check -> {out}\n")
    RunPopup(root, "Junk Character Check", junk_character_check_with_progress, task_args=(file, out))

def popup_for_website_check():
    file = filedialog.askopenfilename(
        title="Select Excel file with URLs",
        initialdir=DEFAULT_START_FOLDER,
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    if not file:
        return
    dialog = ttk.Toplevel(root)
    dialog.title("Website Check - Columns")
    dialog.transient(root)
    dialog.grab_set()

    ttk.Label(dialog, text="URL Column Name:", font=("Consolas", 11)).grid(row=0, column=0, padx=8, pady=8, sticky="e")
    url_entry = ttk.Entry(dialog, width=28)
    url_entry.grid(row=0, column=1, padx=8, pady=8)

    ttk.Label(dialog, text="Value Column Name:", font=("Consolas", 11)).grid(row=1, column=0, padx=8, pady=8, sticky="e")
    val_entry = ttk.Entry(dialog, width=28)
    val_entry.grid(row=1, column=1, padx=8, pady=8)

    ttk.Label(dialog, text="Wait seconds (per page):", font=("Consolas", 11)).grid(row=2, column=0, padx=8, pady=8, sticky="e")
    wait_entry = ttk.Entry(dialog, width=8)
    wait_entry.insert(0, "0")
    wait_entry.grid(row=2, column=1, padx=8, pady=8, sticky="w")

    def on_start():
        u = url_entry.get().strip()
        v = val_entry.get().strip()
        try:
            w = int(wait_entry.get().strip())
        except Exception:
            w = 0
        if not u or not v:
            messagebox.showerror("Columns required", "Please provide both URL and Value column names.")
            return
        dialog.destroy()
        default_out = os.path.splitext(file)[0] + "_webcheck.xlsx"
        out = filedialog.asksaveasfilename(
            title="Save website check as",
            defaultextension=".xlsx",
            initialfile=os.path.basename(default_out),
            initialdir=os.path.dirname(file),
            filetypes=[("Excel", "*.xlsx")]
        )
        if not out:
            return
        insert_log(f"🌐 Starting Website Value Check -> {out}\n")
        RunPopup(root, "Website Value Check", website_value_check_with_progress, task_args=(file, u, v, out, w))

    ttk.Button(dialog, text="Start", command=on_start).grid(row=3, column=0, columnspan=2, pady=10)

# -------------------------
# Main UI (ICS button removed)
# -------------------------
root = ttk.Window(themename="journal")
root.title("Neo QA Console 💎")
root.state("zoomed")
root.minsize(1000, 700)

canvas = ttk.Canvas(root, highlightthickness=0)
canvas.pack(fill="both", expand=True)
shimmer = ShimmerBackground(root, canvas, root.winfo_screenwidth(), root.winfo_screenheight())

def create_panel_image(w, h):
    img = Image.new("RGBA", (w, h), (255,255,255,0))
    draw = ImageDraw.Draw(img)
    radius = 18
    rect_color = PANEL_RGBA
    x0, y0, x1, y1 = 0, 0, w, h
    draw.rounded_rectangle([x0, y0, x1, y1], radius=radius, fill=rect_color, outline=(200,220,220,180), width=2)
    overlay = img.filter(ImageFilter.GaussianBlur(6))
    return overlay

panel_w = int(root.winfo_screenwidth() * 0.78)
panel_h = int(root.winfo_screenheight() * 0.78)
panel_img = create_panel_image(panel_w, panel_h)
panel_photo = ImageTk.PhotoImage(panel_img)
panel_window = canvas.create_image(root.winfo_width()//2, root.winfo_height()//2, image=panel_photo)

content_frame = ttk.Frame(root)
frame_bg = "#f7fbfc"
content_frame.configure(style="Neo.TFrame", padding=(18, 14))
canvas.create_window(root.winfo_width()//2, root.winfo_height()//2, window=content_frame, width=panel_w-36, height=panel_h-36)

style = ttk.Style()
style.configure("Neo.TFrame", background=frame_bg)
style.configure("Neo.Title.TLabel", font=("Consolas", 26, "bold"), foreground="#063235", background=frame_bg)
style.configure("Neo.Sub.TLabel", font=("Consolas", 11), foreground="#095050", background=frame_bg)
style.configure("Neo.H1.TLabel", font=("Consolas", 16, "bold"), foreground=ACCENT_TEXT, background=frame_bg)
style.configure("Neo.TButton", font=("Consolas", 12, "bold"), foreground="white", background=BUTTON_BG)
style.map("Neo.TButton", background=[("active", BUTTON_ACTIVE)], foreground=[("active", "white")])

title = ttk.Label(content_frame, text="Neo QA Console 💎", style="Neo.Title.TLabel")
title.pack(pady=(6,4))
subtitle = ttk.Label(content_frame, text="Unified Intelligence QA System — Clean • Fast • Intelligent", style="Neo.Sub.TLabel")
subtitle.pack(pady=(0,12))

buttons_frame = ttk.Frame(content_frame, style="Neo.TFrame")
buttons_frame.pack(pady=(6,12))

btn_specs = [
    ("Merge Excel Files", popup_for_merge_excel),
    ("Merge JSON Files", popup_for_merge_json),
    ("Junk Character Check", popup_for_junk_check),
    ("Website Value Check", popup_for_website_check)
]

for i, (label, cmd) in enumerate(btn_specs):
    b = ttk.Button(buttons_frame, text=label, style="Neo.TButton", width=22, command=cmd)
    b.grid(row=i//3, column=i%3, padx=12, pady=10)

sep = ttk.Separator(content_frame, orient="horizontal")
sep.pack(fill="x", padx=4, pady=(12,6))
logs_label = ttk.Label(content_frame, text="Output / Logs:", style="Neo.H1.TLabel")
logs_label.pack(pady=(2,6))

output_box = scrolledtext.ScrolledText(
    content_frame,
    width=120,
    height=14,
    font=LOG_FONT,
    bg=LOG_BG,
    fg=LOG_TEXT,
    insertbackground=LOG_TEXT,
    relief="flat",
    bd=0
)
output_box.pack(padx=6, pady=(4,10), fill="both", expand=True)
output_box.tag_config("error", foreground="#b33a3a")
output_box.tag_config("warning", foreground="#b37700")
output_box.tag_config("success", foreground="#0b7b72")

footer = ttk.Label(
    content_frame,
    text="Developed by Megh Prajapati • Neo QA Console",
    font=("Helvetica", 9, "italic"),
    background=frame_bg,
    foreground="#0a3b38"
)
footer.pack(pady=(6,4))

insert_log("✅ Neo QA Console ready. Choose a QA check to begin.\n\n", "success")

def on_resize(event):
    w = max(800, root.winfo_width())
    h = max(600, root.winfo_height())
    shimmer.resize(w, h)
    panel_width = int(w * 0.78)
    panel_height = int(h * 0.78)
    x = (w - panel_width) // 2
    y = (h - panel_height) // 2
    try:
        canvas.coords(panel_window, x + panel_width//2, y + panel_height//2)
    except Exception:
        pass

root.bind("<Configure>", on_resize)

def finalize_layout():
    global panel_w, panel_h, panel_img, panel_photo, panel_window
    w = root.winfo_width()
    h = root.winfo_height()
    panel_w = int(w * 0.78)
    panel_h = int(h * 0.78)
    panel_img = create_panel_image(panel_w, panel_h)
    panel_photo = ImageTk.PhotoImage(panel_img)
    try:
        canvas.itemconfigure(panel_window, image=panel_photo)
    except Exception:
        panel_window = canvas.create_image(w//2, h//2, image=panel_photo)
    canvas.coords(panel_window, w//2, h//2)
    try:
        canvas.delete("content_win")
    except Exception:
        pass
    canvas.create_window(w//2, h//2, window=content_frame, width=panel_w-48, height=panel_h-48, tags="content_win")

root.after(250, finalize_layout)
root.mainloop()
