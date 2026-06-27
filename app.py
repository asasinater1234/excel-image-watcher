"""
Excel Image Toolkit
====================
A desktop GUI app that combines two tools:

  1. Insert Images  - for each row, looks for a sub-folder named after the
                       product's CATEGORY, then for an image file inside it
                       named after the PRODUCT, and embeds it into the sheet.
                       e.g. category "Arduino", product "Uno R3"
                            -> looks for  <image folder>/Arduino/Uno R3.*
                       If CATEGORY is left empty for a row, it skips the
                       category folder entirely and looks directly for
                       <image folder>/Uno R3.* instead.

  2. Extract Images  - pulls images already embedded in an Excel sheet back
                       out, saving each one into a folder named after its
                       CATEGORY column, as a file named after its PRODUCT
                       column.
                       e.g. category "Arduino", product "Uno R3"
                            -> saves to  <output folder>/Arduino/Uno R3.*
                       If CATEGORY is empty for a row, the image is saved
                       directly into the output folder (no sub-folder),
                       named after the PRODUCT column only.

Run:
    python app.py

(See README.md for first-time setup.)
"""

import os
import io
import re
import sys
import queue
import threading
import traceback

import tkinter as tk
from tkinter import filedialog, messagebox

import ttkbootstrap as tb
from ttkbootstrap.constants import *

from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from PIL import Image as PILImage


SUPPORTED_EXTENSIONS = [".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp"]
APP_TITLE = "Excel Image Toolkit"

HINT_BG = "#eef3fb"
HINT_BORDER = "#c9d9ef"
HINT_TITLE_FG = "#1f4e8c"
HINT_BODY_FG = "#34495e"


# ----------------------------------------------------------------------
# Shared helpers
# ----------------------------------------------------------------------

def col_letter_to_index(letter):
    """Convert a column letter (e.g. 'B') to a 1-based index."""
    letter = letter.upper().strip()
    if not letter or not letter.isalpha():
        raise ValueError(f"'{letter}' is not a valid column letter")
    result = 0
    for char in letter:
        result = result * 26 + (ord(char) - ord('A') + 1)
    return result


def normalize(name):
    """Normalize spacing/hyphens/case for flexible name matching."""
    name = re.sub(r'\s+', ' ', str(name)).strip()
    name = re.sub(r'\s*-\s*', '-', name)
    return name.lower()

def normalize_category(name):
    """Remove leading numbers like 11. or 12- before matching."""
    name = str(name).strip()

    # Remove prefixes such as:
    # 11.Battery
    # 11 Battery
    # 11-Battery
    name = re.sub(r'^\d+\s*[\.\-_]?\s*', '', name)

    return normalize(name)

def sanitize_filename(name):
    """Strip characters that aren't safe to use in a filename or folder name."""
    name = str(name).strip()
    name = re.sub(r'[\\/:*?"<>|]', '_', name)
    name = re.sub(r'\s+', ' ', name)
    return name


# ----------------------------------------------------------------------
# INSERT IMAGES logic
# ----------------------------------------------------------------------

def find_category_folder(category, image_folder):
    """Find a sub-folder whose name matches category, ignoring numbering prefixes."""
    try:
        entries = os.listdir(image_folder)
    except Exception:
        return None

    normalized_category = normalize_category(category)

    for entry in entries:
        full = os.path.join(image_folder, entry)

        if os.path.isdir(full):
            if normalize_category(entry) == normalized_category:
                return full

    return None

def find_image_in_folder(product_name, folder):
    """Find an image file inside `folder` whose name matches `product_name`."""
    try:
        all_files = os.listdir(folder)
    except Exception:
        return None
    normalized_product = normalize(product_name)
    for filename in all_files:
        base, ext = os.path.splitext(filename)
        if ext.lower() not in SUPPORTED_EXTENSIONS:
            continue
        if normalize(base) == normalized_product:
            return os.path.join(folder, filename)
    return None


def find_image(product_name, category, image_folder):
    """
    Look for <image_folder>/<category>/<product_name>.<ext>.
    If category is empty/blank, instead looks directly for
    <image_folder>/<product_name>.<ext> (no sub-folder involved).
    Returns (path, None) on success, or (None, reason) on failure where
    reason is "category_not_found" or "image_not_found".
    """
    category = (category or "").strip()

    if not category:
        # No category given -> look directly in image_folder by product name
        image_path = find_image_in_folder(product_name, image_folder)
        if not image_path:
            return None, "image_not_found"
        return image_path, None

    category_folder = find_category_folder(category, image_folder)
    if not category_folder:
        return None, "category_not_found"
    image_path = find_image_in_folder(product_name, category_folder)
    if not image_path:
        return None, "image_not_found"
    return image_path, None


def resize_image(image_path, max_width=100, max_height=100):
    img = PILImage.open(image_path)
    img.thumbnail((max_width, max_height), PILImage.LANCZOS)

    base, ext = os.path.splitext(image_path)
    ext = ext.lower()

    if ext in (".jpg", ".jpeg"):
        fmt = "JPEG"
        temp_ext = ".jpg"
        img = img.convert("RGB")
    elif ext == ".png":
        fmt = "PNG"
        temp_ext = ".png"
    else:
        img = img.convert("RGBA")
        fmt = "PNG"
        temp_ext = ".png"

    temp_path = base + "_resized_tmp" + temp_ext
    img.save(temp_path, fmt)
    return temp_path


def process_order_sheet(excel_path, name_col, category_col, image_col, image_folder,
                         max_size=100, log=print):
    """
    For each row: read product name + category, look for
    <image_folder>/<category>/<product name>.<ext>, and embed it into image_col.
    Saves to a new *_output.xlsx file (original is never modified).
    """
    wb = load_workbook(excel_path)
    ws = wb.active

    name_col_idx = col_letter_to_index(name_col)
    category_col_idx = col_letter_to_index(category_col)
    col_letter_to_index(image_col)  # validate it's a real column letter

    ws.column_dimensions[image_col.upper()].width = 15

    matched = 0
    not_found = []
    temp_files = []

    base, ext = os.path.splitext(excel_path)
    output_path = base + "_output.xlsx"

    log(f"Processing: {os.path.basename(excel_path)}")
    log(f"Output file will be: {os.path.basename(output_path)}")
    log("-" * 40)

    for row in ws.iter_rows(min_row=2):
        name_cell = row[name_col_idx - 1]
        category_cell = row[category_col_idx - 1]
        product_name = name_cell.value
        category = category_cell.value

        if not product_name:
            continue
        product_name = str(product_name).strip()
        category = str(category).strip() if category else ""

        image_path, reason = find_image(product_name, category, image_folder)

        if image_path:
            temp_path = resize_image(image_path, max_size, max_size)
            temp_files.append(temp_path)
            ws.row_dimensions[name_cell.row].height = max(80, max_size * 0.8)

            xl_img = XLImage(temp_path)
            cell_address = f"{image_col.upper()}{name_cell.row}"
            ws.add_image(xl_img, cell_address)

            label = product_name if not category else f"{category} / {product_name}"
            log(f"  \u2713 {label}")
            matched += 1
        elif reason == "category_not_found":
            log(f"  \u2717 {category} / {product_name}  (no folder named '{category}' found)")
            not_found.append(f"{product_name} (folder '{category}' not found)")
        else:
            if category:
                log(f"  \u2717 {category} / {product_name}  (no image named '{product_name}' in '{category}' folder)")
                not_found.append(f"{product_name} (no matching image in '{category}')")
            else:
                log(f"  \u2717 {product_name}  (no image named '{product_name}' found in image folder)")
                not_found.append(f"{product_name} (no matching image in image folder)")

    try:
        wb.save(output_path)
    except PermissionError:
        for f in temp_files:
            try:
                os.remove(f)
            except Exception:
                pass
        raise RuntimeError(
            "Could not save the output file. Make sure it isn't already open in Excel."
        )

    for f in temp_files:
        try:
            os.remove(f)
        except Exception:
            pass

    log("-" * 40)
    log(f"Done. {matched} image(s) inserted.")
    log(f"Saved as: {output_path}")

    if not_found:
        log(f"\nMissing images ({len(not_found)}):")
        for name in not_found:
            log(f"  - {name}")

    return output_path, matched, not_found


# ----------------------------------------------------------------------
# EXTRACT IMAGES logic
# ----------------------------------------------------------------------

def get_anchor_position(image):
    anchor = image.anchor
    if hasattr(anchor, '_from') and anchor._from is not None:
        return anchor._from.row + 1, anchor._from.col + 1
    if isinstance(anchor, str):
        from openpyxl.utils.cell import coordinate_from_string
        from openpyxl.utils import column_index_from_string
        col_letter, row = coordinate_from_string(anchor)
        return row, column_index_from_string(col_letter)
    return None, None


def get_image_bytes_and_ext(image):
    data = image._data()
    pil_img = PILImage.open(io.BytesIO(data))
    fmt = (pil_img.format or "PNG").lower()
    ext = "jpg" if fmt == "jpeg" else fmt
    return data, ext


def extract_images(excel_path, name_col, category_col, output_folder, log=print):
    """
    For each embedded image, read its row's product name + category, and
    save it as <output_folder>/<category>/<product name>.<ext>.
    """
    wb = load_workbook(excel_path)
    ws = wb.active

    name_col_idx = col_letter_to_index(name_col)
    category_col_idx = col_letter_to_index(category_col)
    os.makedirs(output_folder, exist_ok=True)

    images = list(ws._images)
    if not images:
        log("No embedded images found in this sheet.")
        return 0, []

    log(f"Found {len(images)} image(s) in the sheet.")
    log(f"Saving to: {output_folder}")
    log("-" * 40)

    saved = 0
    skipped = []
    used_names = {}

    for image in images:
        row, col = get_anchor_position(image)
        if row is None:
            skipped.append("(unknown position)")
            continue

        name_cell = ws.cell(row=row, column=name_col_idx)
        category_cell = ws.cell(row=row, column=category_col_idx)
        product_name = name_cell.value
        category = category_cell.value

        if not product_name:
            skipped.append(f"Row {row} (no name in column {name_col.upper()})")
            continue

        category = str(category).strip() if category else ""

        base_name = sanitize_filename(product_name)

        if category:
            category_folder_name = sanitize_filename(category)
            category_path = os.path.join(output_folder, category_folder_name)
            os.makedirs(category_path, exist_ok=True)
        else:
            # No category -> save directly into the output folder, no sub-folder
            category_folder_name = ""
            category_path = output_folder

        try:
            data, ext = get_image_bytes_and_ext(image)
        except Exception as e:
            skipped.append(f"Row {row} - {product_name} (couldn't read image: {e})")
            continue

        key = (category_folder_name, base_name)
        count = used_names.get(key, 0)
        used_names[key] = count + 1
        filename = f"{base_name}.{ext}" if count == 0 else f"{base_name}_{count}.{ext}"

        out_path = os.path.join(category_path, filename)
        with open(out_path, "wb") as f:
            f.write(data)

        label = product_name if not category else f"{category} / {product_name}"
        dest = filename if not category else f"{category_folder_name}/{filename}"
        log(f"  \u2713 {label}  ->  {dest}")
        saved += 1

    log("-" * 40)
    log(f"Done. {saved} image(s) saved.")

    if skipped:
        log(f"\nSkipped ({len(skipped)}):")
        for s in skipped:
            log(f"  - {s}")

    return saved, skipped


# ----------------------------------------------------------------------
# GUI
# ----------------------------------------------------------------------

class BaseTab(tb.Frame):
    """Shared layout helpers used by both tabs."""

    def __init__(self, parent):
        super().__init__(parent, padding=20)
        self.running = False
        self.log_queue = queue.Queue()

    # ---- layout helpers -------------------------------------------------

    def add_step_header(self, number, text):
        row = tb.Frame(self)
        row.pack(fill=X, pady=(2, 8))
        badge = tb.Label(row, text=str(number), bootstyle="inverse-primary",
                          font=("Segoe UI", 10, "bold"), width=2, anchor="center")
        badge.pack(side=LEFT, padx=(0, 8))
        tb.Label(row, text=text, font=("Segoe UI", 11, "bold")).pack(side=LEFT)
        return row

    def add_path_row(self, label_text, is_folder=False, filetypes=None):
        row = tb.Frame(self)
        row.pack(fill=X, pady=(0, 4))
        tb.Label(row, text=label_text, width=16).pack(side=LEFT)
        var = tk.StringVar()
        tb.Entry(row, textvariable=var).pack(side=LEFT, fill=X, expand=YES, padx=(0, 8))

        def browse():
            if is_folder:
                path = filedialog.askdirectory()
            else:
                path = filedialog.askopenfilename(
                    filetypes=filetypes or [("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")]
                )
            if path:
                var.set(path)

        tb.Button(row, text="Browse...", command=browse, bootstyle="secondary-outline").pack(side=LEFT)
        return var

    def add_path_row_with_hint(self, label_text, hint, is_folder=False, filetypes=None):
        var = self.add_path_row(label_text, is_folder=is_folder, filetypes=filetypes)
        hint_row = tb.Frame(self)
        hint_row.pack(fill=X, pady=(0, 12))
        tb.Label(hint_row, text="", width=16).pack(side=LEFT)
        tb.Label(hint_row, text=hint, bootstyle="secondary", font=("Segoe UI", 8)).pack(side=LEFT, anchor=W)
        return var

    def add_column_field(self, parent, label_text, default, example_text):
        col = tb.Frame(parent)
        col.pack(side=LEFT, padx=(0, 28))
        tb.Label(col, text=label_text, font=("Segoe UI", 9, "bold")).pack(anchor=W)
        var = tk.StringVar(value=default)
        tb.Entry(col, textvariable=var, width=8).pack(anchor=W, pady=(4, 2))
        tb.Label(col, text=example_text, bootstyle="secondary", font=("Segoe UI", 8),
                 wraplength=160, justify="left").pack(anchor=W)
        return var

    def add_hint_box(self, title, body_lines):
        frame = tk.Frame(self, bg=HINT_BG, highlightbackground=HINT_BORDER, highlightthickness=1)
        frame.pack(fill=X, pady=(4, 18))
        tk.Label(frame, text=title, bg=HINT_BG, fg=HINT_TITLE_FG,
                 font=("Segoe UI", 9, "bold"), anchor="w", justify="left").pack(
            fill=X, padx=14, pady=(10, 4))
        body = "\n".join(body_lines)
        tk.Label(frame, text=body, bg=HINT_BG, fg=HINT_BODY_FG,
                 font=("Consolas", 9), anchor="w", justify="left").pack(
            fill=X, padx=14, pady=(0, 10))
        return frame

    def add_log_box(self):
        frame = tb.Labelframe(self, text="Activity log", padding=8)
        frame.pack(fill=BOTH, expand=YES, pady=(6, 0))

        text = tk.Text(frame, height=10, wrap="word", state="disabled",
                        bg="#f8f9fa", relief="flat", padx=8, pady=8, font=("Consolas", 9))
        scroll = tb.Scrollbar(frame, command=text.yview, bootstyle="round")
        text.configure(yscrollcommand=scroll.set)
        scroll.pack(side=RIGHT, fill=Y)
        text.pack(fill=BOTH, expand=YES)
        return text

    # ---- logging / threading ---------------------------------------------

    def log(self, msg):
        self.log_queue.put(str(msg))

    def clear_log(self, text_widget):
        text_widget.configure(state="normal")
        text_widget.delete("1.0", END)
        text_widget.configure(state="disabled")

    def poll_log(self, text_widget):
        try:
            while True:
                msg = self.log_queue.get_nowait()
                text_widget.configure(state="normal")
                text_widget.insert(END, msg + "\n")
                text_widget.see(END)
                text_widget.configure(state="disabled")
        except queue.Empty:
            pass
        self.after(120, lambda: self.poll_log(text_widget))

    def run_in_thread(self, target, on_done):
        if self.running:
            return
        self.running = True

        def wrapper():
            try:
                result = target()
                self.after(0, lambda: on_done(None, result))
            except Exception as e:
                err_text = f"{e}\n\n{traceback.format_exc()}"
                self.after(0, lambda: on_done(e, err_text))
            finally:
                self.running = False

        threading.Thread(target=wrapper, daemon=True).start()


class InsertTab(BaseTab):
    def __init__(self, parent):
        super().__init__(parent)
        self.output_path = None

        tb.Label(self, text="Insert product images into an Excel sheet",
                 font=("Segoe UI", 13, "bold")).pack(anchor=W, pady=(0, 2))
        tb.Label(self, text="Looks for each product's image inside a category sub-folder, "
                             "and embeds it into the sheet.",
                 bootstyle="secondary").pack(anchor=W, pady=(0, 16))

        # Step 1
        self.add_step_header(1, "Choose your files")
        self.excel_var = self.add_path_row_with_hint(
            "Excel file:", "The sheet you want to add images to.")
        self.image_folder_var = self.add_path_row_with_hint(
            "Image folder:", "The main folder that contains one sub-folder per category.",
            is_folder=True)

        # Step 2
        self.add_step_header(2, "Tell us which columns to use")
        cols_row = tb.Frame(self)
        cols_row.pack(fill=X, pady=(0, 4))
        self.name_col_var = self.add_column_field(
            cols_row, "Product column", "A", 'e.g. "Uno R3"')
        self.category_col_var = self.add_column_field(
            cols_row, "Category column", "B", 'e.g. "Arduino"')
        self.image_col_var = self.add_column_field(
            cols_row, "Put picture in", "C", "Column where the\npicture will appear")

        self.add_hint_box(
            "How matching works",
            [
                "Category = Arduino, Product = Uno R3   ->   looks for:",
                "  <image folder>/Arduino/Uno R3.png  (or .jpg, .gif, .bmp, .webp)",
                "If a row's Category is left blank, it looks directly for:",
                "  <image folder>/Uno R3.png  (no category folder needed)",
            ],
        )

        # Step 3
        self.add_step_header(3, "Run it")
        size_row = tb.Frame(self)
        size_row.pack(fill=X, pady=(0, 12))
        tb.Label(size_row, text="Picture size (px):", width=16).pack(side=LEFT)
        self.size_var = tk.StringVar(value="100")
        tb.Entry(size_row, textvariable=self.size_var, width=6).pack(side=LEFT)

        action_row = tb.Frame(self)
        action_row.pack(fill=X)
        self.run_btn = tb.Button(action_row, text="\u25b6  Insert Images", bootstyle="success",
                                  command=self.start)
        self.run_btn.pack(side=LEFT)
        self.progress = tb.Progressbar(action_row, mode="indeterminate", bootstyle="success")
        self.progress.pack(side=LEFT, fill=X, expand=YES, padx=(12, 8))
        self.open_btn = tb.Button(action_row, text="Open Output Folder", bootstyle="secondary-outline",
                                   command=self.open_output, state="disabled")
        self.open_btn.pack(side=LEFT)

        self.text_widget = self.add_log_box()
        self.after(100, lambda: self.poll_log(self.text_widget))

    def start(self):
        excel_path = self.excel_var.get().strip()
        image_folder = self.image_folder_var.get().strip()
        name_col = self.name_col_var.get().strip()
        category_col = self.category_col_var.get().strip()
        image_col = self.image_col_var.get().strip()
        size_str = self.size_var.get().strip()

        if not excel_path or not os.path.isfile(excel_path):
            messagebox.showerror("Missing file", "Please choose a valid Excel file.")
            return
        if not image_folder or not os.path.isdir(image_folder):
            messagebox.showerror("Missing folder", "Please choose a valid image folder.")
            return
        if not name_col or not category_col or not image_col:
            messagebox.showerror("Missing column", "Please fill in all three column letters.")
            return
        try:
            max_size = int(size_str)
            if max_size <= 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("Invalid size", "Picture size must be a positive whole number.")
            return

        self.clear_log(self.text_widget)
        self.run_btn.configure(state="disabled")
        self.open_btn.configure(state="disabled")
        self.progress.start(12)

        def task():
            return process_order_sheet(excel_path, name_col, category_col, image_col,
                                        image_folder, max_size, log=self.log)

        def done(error, result):
            self.progress.stop()
            self.run_btn.configure(state="normal")
            if error:
                self.log(f"\nERROR: {error}")
                messagebox.showerror("Something went wrong", str(error))
            else:
                output_path, matched, not_found = result
                self.output_path = output_path
                self.open_btn.configure(state="normal")
                summary = f"{matched} image(s) inserted.\nSaved as:\n{output_path}"
                if not_found:
                    summary += f"\n\n{len(not_found)} product(s) had no matching image."
                messagebox.showinfo("Done", summary)

        self.run_in_thread(task, done)

    def open_output(self):
        if self.output_path and os.path.exists(self.output_path):
            os.startfile(os.path.dirname(self.output_path))


class ExtractTab(BaseTab):
    def __init__(self, parent):
        super().__init__(parent)
        self.output_folder = None

        tb.Label(self, text="Extract embedded images out of an Excel sheet",
                 font=("Segoe UI", 13, "bold")).pack(anchor=W, pady=(0, 2))
        tb.Label(self, text="Saves each embedded image into a category folder, "
                             "named after the product.",
                 bootstyle="secondary").pack(anchor=W, pady=(0, 16))

        # Step 1
        self.add_step_header(1, "Choose your files")
        self.excel_var = self.add_path_row_with_hint(
            "Excel file:", "The sheet that has the embedded images.")
        self.output_folder_var = self.add_path_row_with_hint(
            "Save images to:", "A main folder - a sub-folder will be created per category.",
            is_folder=True)

        # Step 2
        self.add_step_header(2, "Tell us which columns to use")
        cols_row = tb.Frame(self)
        cols_row.pack(fill=X, pady=(0, 4))
        self.name_col_var = self.add_column_field(
            cols_row, "Product column", "A", 'e.g. "Uno R3"')
        self.category_col_var = self.add_column_field(
            cols_row, "Category column", "B", 'e.g. "Arduino"')

        self.add_hint_box(
            "Where files will be saved",
            [
                "Category = Arduino, Product = Uno R3   ->   saves to:",
                "  <output folder>/Arduino/Uno R3.png",
                "If a row's Category is left blank, it saves directly to:",
                "  <output folder>/Uno R3.png  (no category folder created)",
            ],
        )

        # Step 3
        self.add_step_header(3, "Run it")
        action_row = tb.Frame(self)
        action_row.pack(fill=X, pady=(0, 0))
        self.run_btn = tb.Button(action_row, text="\u25b6  Extract Images", bootstyle="success",
                                  command=self.start)
        self.run_btn.pack(side=LEFT)
        self.progress = tb.Progressbar(action_row, mode="indeterminate", bootstyle="success")
        self.progress.pack(side=LEFT, fill=X, expand=YES, padx=(12, 8))
        self.open_btn = tb.Button(action_row, text="Open Output Folder", bootstyle="secondary-outline",
                                   command=self.open_output, state="disabled")
        self.open_btn.pack(side=LEFT)

        self.text_widget = self.add_log_box()
        self.after(100, lambda: self.poll_log(self.text_widget))

    def start(self):
        excel_path = self.excel_var.get().strip()
        output_folder = self.output_folder_var.get().strip()
        name_col = self.name_col_var.get().strip()
        category_col = self.category_col_var.get().strip()

        if not excel_path or not os.path.isfile(excel_path):
            messagebox.showerror("Missing file", "Please choose a valid Excel file.")
            return
        if not output_folder:
            messagebox.showerror("Missing folder", "Please choose where to save the images.")
            return
        if not name_col or not category_col:
            messagebox.showerror("Missing column", "Please fill in both column letters.")
            return

        self.clear_log(self.text_widget)
        self.run_btn.configure(state="disabled")
        self.open_btn.configure(state="disabled")
        self.progress.start(12)

        def task():
            return extract_images(excel_path, name_col, category_col, output_folder, log=self.log)

        def done(error, result):
            self.progress.stop()
            self.run_btn.configure(state="normal")
            if error:
                self.log(f"\nERROR: {error}")
                messagebox.showerror("Something went wrong", str(error))
            else:
                saved, skipped = result
                self.output_folder = output_folder
                self.open_btn.configure(state="normal")
                summary = f"{saved} image(s) saved to:\n{output_folder}"
                if skipped:
                    summary += f"\n\n{len(skipped)} image(s) were skipped."
                messagebox.showinfo("Done", summary)

        self.run_in_thread(task, done)

    def open_output(self):
        if self.output_folder and os.path.exists(self.output_folder):
            os.startfile(self.output_folder)


class App(tb.Window):
    def __init__(self):
        super().__init__(themename="flatly")
        self.title(APP_TITLE)
        self.geometry("820x760")
        self.minsize(720, 620)

        header = tb.Frame(self, padding=(20, 18, 20, 8))
        header.pack(fill=X)
        tb.Label(header, text=APP_TITLE, font=("Segoe UI", 18, "bold")).pack(anchor=W)
        tb.Label(
            header,
            text="Organize product images by category, insert them into your sheet, "
                 "or pull them back out.",
            bootstyle="secondary",
        ).pack(anchor=W)

        notebook = tb.Notebook(self, bootstyle="primary")
        notebook.pack(fill=BOTH, expand=YES, padx=16, pady=(0, 16))

        notebook.add(InsertTab(notebook), text="  Insert Images  ")
        notebook.add(ExtractTab(notebook), text="  Extract Images  ")


def main():
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
