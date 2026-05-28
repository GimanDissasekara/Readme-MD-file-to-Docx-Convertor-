"""
Markdown → DOCX Converter
A clean Tkinter UI app that converts .md files to .docx using python-docx.

Requirements:
    pip install python-docx

Usage:
    python md_to_docx_converter.py
"""

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import threading
import os
import re

# ── Dependency check ──────────────────────────────────────────────────────────
try:
    from docx import Document
    from docx.shared import Pt, RGBColor, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False


# ── Markdown → DOCX conversion engine ────────────────────────────────────────

def convert_md_to_docx(md_path: str, docx_path: str) -> None:
    """Parse a Markdown file and write a styled .docx document."""
    if not DOCX_AVAILABLE:
        raise ImportError("python-docx is not installed.\nRun: pip install python-docx")

    doc = Document()

    # ── Page margins ──────────────────────────────────────────────────────────
    for section in doc.sections:
        section.top_margin    = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin   = Inches(1.25)
        section.right_margin  = Inches(1.25)

    # ── Built-in style tweaks ─────────────────────────────────────────────────
    _style_headings(doc)

    with open(md_path, encoding="utf-8") as f:
        lines = f.readlines()

    in_code_block  = False
    code_lines     = []
    in_table       = False
    table_rows     = []

    for raw_line in lines:
        line = raw_line.rstrip("\n")

        # ── Fenced code block ─────────────────────────────────────────────────
        if line.startswith("```"):
            if not in_code_block:
                in_code_block = True
                code_lines = []
            else:
                in_code_block = False
                _add_code_block(doc, code_lines)
                code_lines = []
            continue

        if in_code_block:
            code_lines.append(line)
            continue

        # ── Table detection (lines containing |) ──────────────────────────────
        if "|" in line and line.strip().startswith("|"):
            if not in_table:
                in_table = True
                table_rows = []
            # skip separator rows like |---|---|
            if not re.match(r"^\s*\|[\s\-:]+\|", line):
                cells = [c.strip() for c in line.strip().strip("|").split("|")]
                table_rows.append(cells)
            continue
        else:
            if in_table:
                _add_table(doc, table_rows)
                table_rows = []
                in_table = False

        stripped = line.strip()

        # ── Blank line ────────────────────────────────────────────────────────
        if not stripped:
            doc.add_paragraph()
            continue

        # ── Headings ──────────────────────────────────────────────────────────
        heading_match = re.match(r"^(#{1,6})\s+(.+)", stripped)
        if heading_match:
            level = len(heading_match.group(1))
            text  = heading_match.group(2)
            doc.add_heading(text, level=min(level, 4))
            continue

        # ── Horizontal rule ───────────────────────────────────────────────────
        if re.match(r"^[-*_]{3,}$", stripped):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after  = Pt(4)
            run = p.add_run("─" * 60)
            run.font.color.rgb = RGBColor(0xCC, 0xCC, 0xCC)
            continue

        # ── Blockquote ────────────────────────────────────────────────────────
        if stripped.startswith(">"):
            text = stripped.lstrip("> ").strip()
            p = doc.add_paragraph(style="Normal")
            p.paragraph_format.left_indent  = Inches(0.4)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after  = Pt(2)
            run = p.add_run(text)
            run.font.italic = True
            run.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
            continue

        # ── Unordered list ────────────────────────────────────────────────────
        ul_match = re.match(r"^(\s*)[-*+]\s+(.+)", line)
        if ul_match:
            indent = len(ul_match.group(1)) // 2
            text   = ul_match.group(2)
            style  = "List Bullet" if indent == 0 else "List Bullet 2"
            p = doc.add_paragraph(style=style)
            _add_inline(p, text)
            continue

        # ── Ordered list ──────────────────────────────────────────────────────
        ol_match = re.match(r"^(\s*)\d+[.)]\s+(.+)", line)
        if ol_match:
            indent = len(ol_match.group(1)) // 2
            text   = ol_match.group(2)
            style  = "List Number" if indent == 0 else "List Number 2"
            p = doc.add_paragraph(style=style)
            _add_inline(p, text)
            continue

        # ── Normal paragraph ──────────────────────────────────────────────────
        p = doc.add_paragraph(style="Normal")
        _add_inline(p, stripped)

    # flush trailing table / code block
    if in_table and table_rows:
        _add_table(doc, table_rows)
    if in_code_block and code_lines:
        _add_code_block(doc, code_lines)

    doc.save(docx_path)


# ── Helpers ───────────────────────────────────────────────────────────────────

def _style_headings(doc):
    """Apply consistent fonts and colours to heading styles."""
    palette = {
        1: (0x1A, 0x1A, 0x2E),
        2: (0x16, 0x21, 0x3E),
        3: (0x0F, 0x3D, 0x66),
        4: (0x1B, 0x4F, 0x72),
    }
    sizes = {1: 26, 2: 20, 3: 16, 4: 14}
    for level, rgb in palette.items():
        style = doc.styles[f"Heading {level}"]
        style.font.color.rgb = RGBColor(*rgb)
        style.font.size = Pt(sizes[level])
        style.font.bold = True


def _add_code_block(doc, lines):
    """Add a monospaced, shaded code block paragraph for each line."""
    for line in lines:
        p = doc.add_paragraph(style="Normal")
        p.paragraph_format.left_indent  = Inches(0.3)
        p.paragraph_format.right_indent = Inches(0.3)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after  = Pt(1)
        run = p.add_run(line if line else " ")
        run.font.name = "Courier New"
        run.font.size = Pt(9)
        run.font.color.rgb = RGBColor(0x24, 0x24, 0x24)


def _add_table(doc, rows):
    """Render a Markdown table as a Word table."""
    if not rows:
        return
    cols = max(len(r) for r in rows)
    table = doc.add_table(rows=len(rows), cols=cols)
    table.style = "Table Grid"
    for r_idx, row in enumerate(rows):
        for c_idx, cell_text in enumerate(row):
            if c_idx >= cols:
                break
            cell = table.cell(r_idx, c_idx)
            cell.text = cell_text
            if r_idx == 0:
                for run in cell.paragraphs[0].runs:
                    run.font.bold = True


def _add_inline(paragraph, text: str):
    """
    Parse inline Markdown and add styled runs to *paragraph*.
    Handles: **bold**, *italic*, `code`, [link](url).
    """
    # Token pattern: bold, italic, code, link, plain text
    token_re = re.compile(
        r"(\*\*(.+?)\*\*"          # **bold**
        r"|\*(.+?)\*"              # *italic*
        r"|`(.+?)`"                # `code`
        r"|\[(.+?)\]\((.+?)\)"    # [text](url)
        r"|([^*`\[]+))"            # plain text
    )
    for m in token_re.finditer(text):
        full = m.group(0)
        if full.startswith("**"):
            run = paragraph.add_run(m.group(2))
            run.bold = True
        elif full.startswith("*"):
            run = paragraph.add_run(m.group(3))
            run.italic = True
        elif full.startswith("`"):
            run = paragraph.add_run(m.group(4))
            run.font.name = "Courier New"
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor(0xC7, 0x25, 0x4F)
        elif full.startswith("["):
            run = paragraph.add_run(m.group(5))
            run.font.color.rgb = RGBColor(0x0D, 0x6E, 0xFD)
            run.font.underline = True
        else:
            paragraph.add_run(full)


# ── Tkinter UI ────────────────────────────────────────────────────────────────

class App(tk.Tk):
    # Colour tokens
    BG       = "#0F172A"
    SURFACE  = "#1E293B"
    BORDER   = "#334155"
    ACCENT   = "#6366F1"
    ACCENT_H = "#818CF8"
    TEXT     = "#F1F5F9"
    MUTED    = "#94A3B8"
    SUCCESS  = "#22C55E"
    ERROR    = "#EF4444"

    def __init__(self):
        super().__init__()
        self.title("Markdown → DOCX Converter")
        self.geometry("640x540")
        self.resizable(False, False)
        self.configure(bg=self.BG)

        self.md_path    = tk.StringVar()
        self.out_path   = tk.StringVar()
        self.status_msg = tk.StringVar(value="Ready")

        self._build_ui()
        self._check_deps()

    # ── UI construction ───────────────────────────────────────────────────────

    def _build_ui(self):
        # ── Header ────────────────────────────────────────────────────────────
        header = tk.Frame(self, bg=self.SURFACE, pady=18)
        header.pack(fill="x")
        tk.Label(header, text="MD  →  DOCX", bg=self.SURFACE, fg=self.TEXT,
                 font=("Georgia", 22, "bold")).pack()
        tk.Label(header, text="Convert Markdown files to Word documents",
                 bg=self.SURFACE, fg=self.MUTED,
                 font=("Helvetica", 10)).pack()

        # ── Separator ─────────────────────────────────────────────────────────
        tk.Frame(self, bg=self.BORDER, height=1).pack(fill="x")

        # ── Body ──────────────────────────────────────────────────────────────
        body = tk.Frame(self, bg=self.BG, padx=40, pady=28)
        body.pack(fill="both", expand=True)

        # Input file
        self._field_label(body, "Input Markdown file (.md)", 0)
        row_in = tk.Frame(body, bg=self.BG)
        row_in.grid(row=1, column=0, sticky="ew", pady=(4, 16))
        body.columnconfigure(0, weight=1)
        self._entry(row_in, self.md_path).pack(side="left", fill="x", expand=True)
        self._browse_btn(row_in, self._browse_md).pack(side="left", padx=(8, 0))

        # Output file
        self._field_label(body, "Output DOCX file", 2)
        row_out = tk.Frame(body, bg=self.BG)
        row_out.grid(row=3, column=0, sticky="ew", pady=(4, 16))
        self._entry(row_out, self.out_path).pack(side="left", fill="x", expand=True)
        self._browse_btn(row_out, self._browse_out).pack(side="left", padx=(8, 0))

        # Options frame
        opts = tk.LabelFrame(body, text=" Options ", bg=self.BG, fg=self.MUTED,
                             font=("Helvetica", 9), bd=1,
                             relief="flat", highlightbackground=self.BORDER,
                             highlightthickness=1)
        opts.grid(row=4, column=0, sticky="ew", pady=(0, 20))

        self.var_open = tk.BooleanVar(value=True)
        self._check(opts, "Open file after conversion", self.var_open).pack(
            anchor="w", padx=14, pady=8)

        # Convert button
        self.btn_convert = tk.Button(
            body, text="Convert  →",
            bg=self.ACCENT, fg="white", activebackground=self.ACCENT_H,
            activeforeground="white",
            font=("Helvetica", 12, "bold"),
            relief="flat", cursor="hand2", pady=10,
            command=self._start_conversion
        )
        self.btn_convert.grid(row=5, column=0, sticky="ew", pady=(0, 16))

        # Progress bar
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("Custom.Horizontal.TProgressbar",
                        troughcolor=self.SURFACE,
                        background=self.ACCENT,
                        bordercolor=self.BORDER,
                        lightcolor=self.ACCENT,
                        darkcolor=self.ACCENT)
        self.progress = ttk.Progressbar(body, mode="indeterminate", length=100,
                                        style="Custom.Horizontal.TProgressbar")
        self.progress.grid(row=6, column=0, sticky="ew")

        # ── Status bar ────────────────────────────────────────────────────────
        tk.Frame(self, bg=self.BORDER, height=1).pack(fill="x")
        status_bar = tk.Frame(self, bg=self.SURFACE, pady=8)
        status_bar.pack(fill="x")
        self.status_label = tk.Label(status_bar, textvariable=self.status_msg,
                                     bg=self.SURFACE, fg=self.MUTED,
                                     font=("Helvetica", 9))
        self.status_label.pack()

    # ── Widget helpers ────────────────────────────────────────────────────────

    def _field_label(self, parent, text, row):
        tk.Label(parent, text=text, bg=self.BG, fg=self.MUTED,
                 font=("Helvetica", 9, "bold"), anchor="w").grid(
            row=row, column=0, sticky="w")

    def _entry(self, parent, var):
        return tk.Entry(parent, textvariable=var, bg=self.SURFACE, fg=self.TEXT,
                        insertbackground=self.TEXT,
                        relief="flat", font=("Helvetica", 10),
                        highlightbackground=self.BORDER,
                        highlightthickness=1, highlightcolor=self.ACCENT)

    def _browse_btn(self, parent, cmd):
        return tk.Button(parent, text="Browse", command=cmd,
                         bg=self.BORDER, fg=self.TEXT,
                         activebackground=self.ACCENT, activeforeground="white",
                         relief="flat", cursor="hand2",
                         font=("Helvetica", 9), padx=10, pady=4)

    def _check(self, parent, text, var):
        return tk.Checkbutton(parent, text=text, variable=var,
                              bg=self.BG, fg=self.TEXT,
                              selectcolor=self.ACCENT,
                              activebackground=self.BG, activeforeground=self.TEXT,
                              font=("Helvetica", 9), relief="flat")

    # ── Actions ───────────────────────────────────────────────────────────────

    def _browse_md(self):
        path = filedialog.askopenfilename(
            title="Select Markdown file",
            filetypes=[("Markdown files", "*.md *.markdown"), ("All files", "*.*")]
        )
        if path:
            self.md_path.set(path)
            if not self.out_path.get():
                base = os.path.splitext(path)[0]
                self.out_path.set(base + ".docx")

    def _browse_out(self):
        path = filedialog.asksaveasfilename(
            title="Save DOCX as",
            defaultextension=".docx",
            filetypes=[("Word document", "*.docx")]
        )
        if path:
            self.out_path.set(path)

    def _start_conversion(self):
        md  = self.md_path.get().strip()
        out = self.out_path.get().strip()

        if not md:
            messagebox.showerror("Error", "Please select a Markdown file.")
            return
        if not os.path.isfile(md):
            messagebox.showerror("Error", f"File not found:\n{md}")
            return
        if not out:
            messagebox.showerror("Error", "Please specify an output path.")
            return

        self.btn_convert.configure(state="disabled", text="Converting…")
        self._set_status("Converting…", self.MUTED)
        self.progress.start(12)

        threading.Thread(target=self._run_conversion,
                         args=(md, out), daemon=True).start()

    def _run_conversion(self, md, out):
        try:
            convert_md_to_docx(md, out)
            self.after(0, self._on_success, out)
        except Exception as exc:
            self.after(0, self._on_error, str(exc))

    def _on_success(self, out):
        self.progress.stop()
        self.btn_convert.configure(state="normal", text="Convert  →")
        self._set_status(f"✓  Saved: {os.path.basename(out)}", self.SUCCESS)
        if self.var_open.get():
            self._open_file(out)

    def _on_error(self, msg):
        self.progress.stop()
        self.btn_convert.configure(state="normal", text="Convert  →")
        self._set_status("✗  Conversion failed", self.ERROR)
        messagebox.showerror("Conversion error", msg)

    def _set_status(self, msg, colour):
        self.status_msg.set(msg)
        self.status_label.configure(fg=colour)

    def _open_file(self, path):
        import subprocess, sys
        try:
            if sys.platform == "win32":
                os.startfile(path)
            elif sys.platform == "darwin":
                subprocess.run(["open", path])
            else:
                subprocess.run(["xdg-open", path])
        except Exception:
            pass  # silently ignore if no app is associated

    def _check_deps(self):
        if not DOCX_AVAILABLE:
            self._set_status("⚠  python-docx not found — run: pip install python-docx",
                             self.ERROR)
            self.btn_convert.configure(state="disabled")


# ── Entry point ───────────────────────────────────────────────────────────────
if __name__ == "__main__":
    app = App()
    app.mainloop()
