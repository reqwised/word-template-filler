"""
Word Template Filler
=====================
Aplikasi GUI untuk mengisi variabel {{...}} pada satu atau lebih dokumen
Word (.docx) sekaligus, lalu menghasilkan dokumen baru dengan variabel
yang sudah terisi.

Alur:
1. Upload satu atau beberapa dokumen .docx yang berisi placeholder {{Nama Variabel}}.
2. Klik "Scan Variabel" -> aplikasi membaca semua dokumen dan membuat
   form (label + input) untuk tiap variabel unik yang ditemukan.
3. Isi semua nilai, pilih folder output, klik "Generate Dokumen".
4. Aplikasi membuat salinan tiap dokumen dengan semua placeholder
   sudah diganti nilai yang diisi.

Dependency: pip install python-docx
"""

import os
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox
from docx import Document

# ---------------------------------------------------------------------------
# Tema warna (dark theme)
# ---------------------------------------------------------------------------
BG = "#1e1e1e"
BG_PANEL = "#252526"
BG_CARD = "#2d2d30"
FG = "#e8e8e8"
FG_MUTED = "#9a9a9a"
ACCENT = "#4f9eed"
ACCENT_HOVER = "#6bb0f7"
DANGER = "#e5534b"
DANGER_HOVER = "#f0736c"
BORDER = "#3a3a3d"
ENTRY_BG = "#333336"

FONT_TITLE = ("Segoe UI", 15, "bold")
FONT_SUBTITLE = ("Segoe UI", 9)
FONT_LABEL = ("Segoe UI", 10)
FONT_LABEL_BOLD = ("Segoe UI", 10, "bold")
FONT_BUTTON = ("Segoe UI", 10)

PLACEHOLDER_RE = re.compile(r"\{\{\s*(.*?)\s*\}\}")


# ---------------------------------------------------------------------------
# Core logic: scan & replace placeholder di file .docx
# ---------------------------------------------------------------------------
def iter_all_paragraphs(doc):
    """Yield semua paragraph di body, tabel (termasuk tabel bersarang),
    header, dan footer."""

    def from_tables(tables):
        for table in tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        yield p
                    yield from from_tables(cell.tables)

    for p in doc.paragraphs:
        yield p
    yield from from_tables(doc.tables)

    for section in doc.sections:
        for part in (section.header, section.footer):
            for p in part.paragraphs:
                yield p
            yield from from_tables(part.tables)


def scan_placeholders(path):
    """Kembalikan list nama variabel unik (urut kemunculan) dalam 1 file."""
    doc = Document(path)
    found = []
    for p in iter_all_paragraphs(doc):
        for m in PLACEHOLDER_RE.finditer(p.text):
            name = m.group(1).strip()
            if name and name not in found:
                found.append(name)
    return found


def replace_in_paragraph(paragraph, mapping):
    """Ganti semua {{variabel}} dalam satu paragraph, walau placeholder-nya
    terpecah jadi beberapa run oleh Word."""
    full_text = "".join(run.text for run in paragraph.runs)
    if "{{" not in full_text:
        return

    def repl(m):
        key = m.group(1).strip()
        return mapping.get(key, m.group(0))  # biarkan apa adanya kalau tak ada nilainya

    new_text = PLACEHOLDER_RE.sub(repl, full_text)
    if new_text != full_text and paragraph.runs:
        # Semua teks baru ditaruh di run pertama (format run pertama dipakai),
        # run sisanya dikosongkan. Ini trade-off standar untuk placeholder
        # yang bisa terpecah lintas-run.
        paragraph.runs[0].text = new_text
        for r in paragraph.runs[1:]:
            r.text = ""


def fill_document(path, mapping, out_path):
    doc = Document(path)
    for p in iter_all_paragraphs(doc):
        replace_in_paragraph(p, mapping)
    doc.save(out_path)


# ---------------------------------------------------------------------------
# Widget helper
# ---------------------------------------------------------------------------
def make_button(parent, text, command, bg=ACCENT, hover=ACCENT_HOVER, fg="#ffffff", width=None):
    btn = tk.Button(
        parent, text=text, command=command, bg=bg, fg=fg,
        activebackground=hover, activeforeground=fg,
        font=FONT_BUTTON, bd=0, relief="flat", cursor="hand2",
        padx=14, pady=7, width=width,
    )
    btn.bind("<Enter>", lambda e: btn.config(bg=hover))
    btn.bind("<Leave>", lambda e: btn.config(bg=bg))
    return btn


class ScrollableFrame(tk.Frame):
    """Frame dengan vertical scrollbar untuk daftar variabel yang panjang."""

    def __init__(self, parent, **kwargs):
        super().__init__(parent, bg=BG_PANEL, **kwargs)
        self.canvas = tk.Canvas(self, bg=BG_PANEL, highlightthickness=0, height=1)
        self.scrollbar = tk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = tk.Frame(self.canvas, bg=BG_PANEL)

        self.inner.bind(
            "<Configure>",
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")),
        )
        self._window = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.bind("<Configure>", self._resize_inner)
        self.canvas.configure(yscrollcommand=self.scrollbar.set)

        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y")

        self.canvas.bind("<Enter>", lambda e: self.canvas.bind_all("<MouseWheel>", self._on_mousewheel))
        self.canvas.bind("<Leave>", lambda e: self.canvas.unbind_all("<MouseWheel>"))

    def fit_height(self, max_height=280):
        """Sesuaikan tinggi canvas dengan tinggi konten, dibatasi max_height.
        Kalau konten lebih pendek dari max_height, canvas ikut mengecil
        (hug content); kalau lebih panjang, scrollbar aktif."""
        self.inner.update_idletasks()
        content_height = self.inner.winfo_reqheight()
        self.canvas.config(height=min(content_height, max_height))

    def _resize_inner(self, event):
        self.canvas.itemconfig(self._window, width=event.width)

    def _on_mousewheel(self, event):
        self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")


# ---------------------------------------------------------------------------
# Aplikasi utama
# ---------------------------------------------------------------------------
class TemplateFillerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Word Template Filler")
        self.root.configure(bg=BG)

        self.doc_paths = []        # list path dokumen yang diupload
        self.variable_names = []   # list nama variabel unik hasil scan
        self.entry_widgets = {}    # nama_variabel -> tk.Entry
        self.output_dir = tk.StringVar(value="")
        self.filename_pattern = tk.StringVar(value="{original}_hasil")

        self._build_header()
        self._build_document_section()
        self._build_variable_section()
        self._build_output_section()
        self._build_status_bar()

        self._autosize()

    def _autosize(self):
        """Reset window geometry ke ukuran natural (hug content)."""
        self.root.update_idletasks()
        self.root.geometry("")

    # -- Header -------------------------------------------------------
    def _build_header(self):
        header = tk.Frame(self.root, bg=BG, pady=16, padx=20)
        header.pack(fill="x")
        tk.Label(header, text="Word Template Filler", font=FONT_TITLE, bg=BG, fg=FG).pack(anchor="w")
        tk.Label(
            header,
            text="Upload dokumen Word berisi {{variabel}}, isi nilainya, lalu generate dokumen baru.",
            font=FONT_SUBTITLE, bg=BG, fg=FG_MUTED,
        ).pack(anchor="w", pady=(2, 0))

    # -- Section 1: daftar dokumen ------------------------------------
    def _build_document_section(self):
        card = tk.Frame(self.root, bg=BG_PANEL, padx=16, pady=14)
        card.pack(fill="x", padx=20, pady=(0, 12))

        top = tk.Frame(card, bg=BG_PANEL)
        top.pack(fill="x")
        tk.Label(top, text="1. Dokumen Template", font=FONT_LABEL_BOLD, bg=BG_PANEL, fg=FG).pack(side="left")

        btn_row = tk.Frame(top, bg=BG_PANEL)
        btn_row.pack(side="right")
        make_button(btn_row, "+ Tambah Dokumen", self.add_documents).pack(side="left", padx=(0, 6))
        make_button(btn_row, "Hapus Terpilih", self.remove_selected_document, bg=DANGER, hover=DANGER_HOVER).pack(side="left")

        list_frame = tk.Frame(card, bg=BG_PANEL)
        list_frame.pack(fill="x", pady=(10, 0))
        self.doc_listbox = tk.Listbox(
            list_frame, height=5, bg=BG_CARD, fg=FG, selectbackground=ACCENT,
            selectforeground="#ffffff", bd=0, highlightthickness=1,
            highlightbackground=BORDER, font=FONT_LABEL, selectmode="extended",
        )
        self.doc_listbox.pack(side="left", fill="both", expand=True)
        scrollbar = tk.Scrollbar(list_frame, command=self.doc_listbox.yview)
        scrollbar.pack(side="right", fill="y")
        self.doc_listbox.config(yscrollcommand=scrollbar.set)

        make_button(card, "Scan Variabel", self.scan_documents).pack(anchor="w", pady=(10, 0))

    def add_documents(self):
        paths = filedialog.askopenfilenames(
            title="Pilih dokumen Word", filetypes=[("Word Documents", "*.docx")]
        )
        for p in paths:
            if p not in self.doc_paths:
                self.doc_paths.append(p)
                self.doc_listbox.insert("end", os.path.basename(p))
        self.set_status(f"{len(self.doc_paths)} dokumen dipilih.")

    def remove_selected_document(self):
        selected = list(self.doc_listbox.curselection())
        for index in reversed(selected):
            self.doc_listbox.delete(index)
            del self.doc_paths[index]
        self.set_status(f"{len(self.doc_paths)} dokumen dipilih.")

    # -- Section 2: variabel dinamis -----------------------------------
    def _build_variable_section(self):
        card = tk.Frame(self.root, bg=BG_PANEL, padx=16, pady=14)
        card.pack(fill="x", padx=20, pady=(0, 12))

        tk.Label(card, text="2. Isi Variabel", font=FONT_LABEL_BOLD, bg=BG_PANEL, fg=FG).pack(anchor="w")

        self.var_placeholder_label = tk.Label(
            card, text="Belum ada variabel. Upload dokumen lalu klik \"Scan Variabel\".",
            font=FONT_SUBTITLE, bg=BG_PANEL, fg=FG_MUTED,
        )
        self.var_placeholder_label.pack(anchor="w", pady=(8, 8))

        self.scroll_area = ScrollableFrame(card)
        self.scroll_area.pack(fill="both", expand=True)

    def scan_documents(self):
        if not self.doc_paths:
            messagebox.showwarning("Tidak ada dokumen", "Tambahkan minimal satu dokumen .docx terlebih dahulu.")
            return

        merged = []
        errors = []
        for path in self.doc_paths:
            try:
                for name in scan_placeholders(path):
                    if name not in merged:
                        merged.append(name)
            except Exception as e:
                errors.append(f"{os.path.basename(path)}: {e}")

        if errors:
            messagebox.showerror("Gagal membaca sebagian dokumen", "\n".join(errors))

        self.variable_names = merged
        self._rebuild_variable_form()

        if merged:
            self.set_status(f"{len(merged)} variabel ditemukan dari {len(self.doc_paths)} dokumen.")
        else:
            self.set_status("Tidak ada variabel {{...}} ditemukan di dokumen yang dipilih.")

    def _rebuild_variable_form(self):
        for child in self.scroll_area.inner.winfo_children():
            child.destroy()
        self.entry_widgets = {}

        if not self.variable_names:
            self.var_placeholder_label.config(
                text="Tidak ada variabel {{...}} ditemukan di dokumen yang dipilih."
            )
            self.var_placeholder_label.pack(anchor="w", pady=(8, 8))
            self.scroll_area.fit_height(max_height=0)
            self._autosize()
            return

        self.var_placeholder_label.pack_forget()

        for name in self.variable_names:
            row = tk.Frame(self.scroll_area.inner, bg=BG_PANEL, pady=6)
            row.pack(fill="x", padx=2)

            label = tk.Label(row, text=name, font=FONT_LABEL, bg=BG_PANEL, fg=FG, width=24, anchor="w")
            label.pack(side="left")

            entry = tk.Entry(
                row, bg=ENTRY_BG, fg=FG, insertbackground=FG, bd=0,
                relief="flat", font=FONT_LABEL, highlightthickness=1,
                highlightbackground=BORDER, highlightcolor=ACCENT,
            )
            entry.pack(side="left", fill="x", expand=True, ipady=5, padx=(8, 0))
            self.entry_widgets[name] = entry

        self.scroll_area.fit_height(max_height=280)
        self._autosize()

    # -- Section 3: output & generate -----------------------------------
    def _build_output_section(self):
        card = tk.Frame(self.root, bg=BG_PANEL, padx=16, pady=14)
        card.pack(fill="x", padx=20, pady=(0, 12))

        tk.Label(card, text="3. Output", font=FONT_LABEL_BOLD, bg=BG_PANEL, fg=FG).pack(anchor="w")

        row = tk.Frame(card, bg=BG_PANEL)
        row.pack(fill="x", pady=(8, 0))

        self.output_entry = tk.Entry(
            row, textvariable=self.output_dir, bg=ENTRY_BG, fg=FG,
            insertbackground=FG, bd=0, relief="flat", font=FONT_LABEL,
            highlightthickness=1, highlightbackground=BORDER, highlightcolor=ACCENT,
            state="readonly", readonlybackground=ENTRY_BG,
        )
        self.output_entry.pack(side="left", fill="x", expand=True, ipady=5)
        make_button(row, "Pilih Folder", self.choose_output_dir).pack(side="left", padx=(8, 0))

        tk.Label(
            card, text="Nama File Hasil", font=FONT_LABEL, bg=BG_PANEL, fg=FG,
        ).pack(anchor="w", pady=(12, 0))

        filename_row = tk.Frame(card, bg=BG_PANEL)
        filename_row.pack(fill="x", pady=(4, 0))
        self.filename_entry = tk.Entry(
            filename_row, textvariable=self.filename_pattern, bg=ENTRY_BG, fg=FG,
            insertbackground=FG, bd=0, relief="flat", font=FONT_LABEL,
            highlightthickness=1, highlightbackground=BORDER, highlightcolor=ACCENT,
        )
        self.filename_entry.pack(fill="x", ipady=5)

        tk.Label(
            card,
            text="Gunakan {original} untuk nama file asli dan {n} untuk nomor urut. "
                 "Ekstensi .docx ditambahkan otomatis.",
            font=FONT_SUBTITLE, bg=BG_PANEL, fg=FG_MUTED, anchor="w", justify="left",
        ).pack(anchor="w", pady=(4, 0))

        make_button(card, "Generate Dokumen", self.generate_documents, width=20).pack(anchor="w", pady=(14, 0))

    def choose_output_dir(self):
        folder = filedialog.askdirectory(title="Pilih folder output")
        if folder:
            self.output_dir.set(folder)

    def generate_documents(self):
        if not self.doc_paths:
            messagebox.showwarning("Tidak ada dokumen", "Tambahkan dan scan dokumen terlebih dahulu.")
            return
        if not self.variable_names:
            messagebox.showwarning("Belum di-scan", "Klik \"Scan Variabel\" terlebih dahulu.")
            return
        if not self.output_dir.get():
            messagebox.showwarning("Folder output belum dipilih", "Pilih folder output terlebih dahulu.")
            return

        mapping = {name: entry.get() for name, entry in self.entry_widgets.items()}
        empty = [name for name, value in mapping.items() if not value.strip()]
        if empty:
            proceed = messagebox.askyesno(
                "Ada variabel kosong",
                "Variabel berikut belum diisi:\n- " + "\n- ".join(empty) +
                "\n\nLanjutkan? (placeholder yang kosong akan diganti string kosong)",
            )
            if not proceed:
                return

        self.set_status("Memproses dokumen...")
        self.root.config(cursor="watch")
        self.root.update_idletasks()
        threading.Thread(target=self._generate_worker, args=(mapping,), daemon=True).start()

    def _generate_worker(self, mapping):
        out_dir = self.output_dir.get()
        pattern = self.filename_pattern.get().strip() or "{original}_hasil"
        results = []
        errors = []
        used_names = set()

        for i, path in enumerate(self.doc_paths, start=1):
            base = os.path.basename(path)
            name, ext = os.path.splitext(base)
            try:
                filename = pattern.format(original=name, n=i)
            except (KeyError, IndexError):
                filename = f"{name}_hasil"

            filename = re.sub(r'[\\/:*?"<>|]', "_", filename).strip() or f"{name}_hasil"

            # hindari file saling menimpa kalau pola menghasilkan nama yang sama
            candidate = filename
            counter = 2
            while candidate in used_names:
                candidate = f"{filename} ({counter})"
                counter += 1
            used_names.add(candidate)

            out_path = os.path.join(out_dir, f"{candidate}{ext}")
            try:
                fill_document(path, mapping, out_path)
                results.append(out_path)
            except Exception as e:
                errors.append(f"{base}: {e}")

        self.root.after(0, self._on_generate_done, results, errors)

    def _on_generate_done(self, results, errors):
        self.root.config(cursor="")
        if errors:
            messagebox.showerror("Sebagian dokumen gagal dibuat", "\n".join(errors))
        if results:
            messagebox.showinfo(
                "Selesai",
                f"{len(results)} dokumen berhasil dibuat di:\n{self.output_dir.get()}",
            )
            self.set_status(f"{len(results)} dokumen berhasil dibuat.")
        else:
            self.set_status("Tidak ada dokumen yang berhasil dibuat.")

    # -- Status bar -----------------------------------------------------
    def _build_status_bar(self):
        self.status_var = tk.StringVar(value="Siap.")
        bar = tk.Frame(self.root, bg=BG_PANEL, height=28)
        bar.pack(fill="x", side="bottom")
        tk.Label(
            bar, textvariable=self.status_var, bg=BG_PANEL, fg=FG_MUTED,
            font=FONT_SUBTITLE, anchor="w", padx=12, pady=4,
        ).pack(fill="x")

    def set_status(self, text):
        self.status_var.set(text)


def main():
    root = tk.Tk()
    app = TemplateFillerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()