import os
import json
import re
import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox


APP_NAME = "LWO9.0"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
AUTOSAVE_DIR = os.path.join(BASE_DIR, "autosave")
os.makedirs(AUTOSAVE_DIR, exist_ok=True)
AUTOSAVE_PATH = os.path.join(AUTOSAVE_DIR, "lwo9_autosave.json")


class DocumentModel:
    def __init__(self):
        timestamp = datetime.datetime.now().isoformat(timespec="seconds")
        self.title = "Untitled Document"
        self.author = ""
        self.subject = ""
        self.created = timestamp
        self.modified = timestamp
        self.bookmarks = {}

    def touch(self):
        self.modified = datetime.datetime.now().isoformat(timespec="seconds")


class LWO9App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_NAME)
        self.geometry("1200x760")
        self.minsize(860, 520)
        self.current_file = None
        self.modified = False
        self.dark_mode = False
        self.document = DocumentModel()

        self.font_family = tk.StringVar(value="Segoe UI")
        self.font_size = tk.StringVar(value="12")
        self.status_var = tk.StringVar(value="Ready")
        self.file_title_var = tk.StringVar(value="Untitled Document")

        self.templates = {
            "Blank": "",
            "Essay": "Title:\n\nIntroduction\n\nMain ideas\n\nConclusion\n",
            "Letter": "Your Name\nAddress\n\nDear ...\n\nThank you...\n\nSincerely,\nYour Name\n",
            "Notes": "Topic:\n\n- Point one\n- Point two\n- Point three\n",
        }

        self.build_ui()
        self.bind_shortcuts()
        self.load_autosave()
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.after(2000, self.autosave_loop)

    def build_ui(self):
        self.configure(bg="#f2f4f7")

        top = tk.Frame(self, bg="#ffffff", height=64)
        top.pack(fill="x", side="top")
        top.pack_propagate(False)

        left_controls = tk.Frame(top, bg="#ffffff")
        left_controls.pack(side="left", padx=(14, 0), pady=12)

        buttons = [
            ("New", self.new_document),
            ("Open", self.open_document),
            ("Save", self.save_document),
            ("Copy", self.copy_text),
            ("Clear", self.clear_document),
            ("Dark", self.toggle_dark_mode),
        ]

        for label, cmd in buttons:
            btn = tk.Button(
                left_controls,
                text=label,
                command=cmd,
                padx=12,
                pady=6,
                bg="#eaf0ff" if label != "Dark" else "#1f2937",
                fg="#1f2937" if label != "Dark" else "#ffffff",
                relief="flat",
                font=("Segoe UI", 10, "bold"),
                cursor="hand2",
            )
            btn.pack(side="left", padx=4)

        self.title_label = tk.Label(
            top,
            textvariable=self.file_title_var,
            bg="#ffffff",
            fg="#111827",
            font=("Segoe UI", 16, "bold"),
        )
        self.title_label.pack(side="right", padx=(0, 20), pady=16)

        toolbar = tk.Frame(self, bg="#eef3f8")
        toolbar.pack(fill="x")

        format_buttons = [
            ("B", self.apply_bold),
            ("I", self.apply_italic),
            ("U", self.apply_underline),
        ]

        for label, cmd in format_buttons:
            tk.Button(
                toolbar,
                text=label,
                width=4,
                font=("Segoe UI", 11, "bold"),
                command=cmd,
                bg="#ffffff",
                bd=1,
                relief="solid",
            ).pack(side="left", padx=(10, 4), pady=8)

        tk.Label(toolbar, text="Font size", bg="#eef3f8", fg="#374151", font=("Segoe UI", 10)).pack(side="left", padx=(12, 4), pady=8)
        size_box = ttk.Combobox(toolbar, textvariable=self.font_size, width=6, state="readonly")
        size_box["values"] = [str(v) for v in [8, 10, 12, 14, 16, 18, 20, 24, 28, 32, 40]]
        size_box.current(2)
        size_box.bind("<<ComboboxSelected>>", lambda e: self.apply_font_size())
        size_box.pack(side="left", padx=(0, 10), pady=8)

        ttk.Button(toolbar, text="Left", command=lambda: self.set_alignment("left")).pack(side="left", padx=(0, 4), pady=8)
        ttk.Button(toolbar, text="Center", command=lambda: self.set_alignment("center")).pack(side="left", padx=4, pady=8)
        ttk.Button(toolbar, text="Right", command=lambda: self.set_alignment("right")).pack(side="left", padx=4, pady=8)

        template_label = tk.Label(toolbar, text="Template:", bg="#eef3f8", fg="#374151", font=("Segoe UI", 10))
        template_label.pack(side="left", padx=(18, 4), pady=8)
        self.template_var = tk.StringVar(value="Blank")
        template_box = ttk.Combobox(toolbar, textvariable=self.template_var, width=14, state="readonly")
        template_box["values"] = list(self.templates.keys())
        template_box.current(0)
        template_box.bind("<<ComboboxSelected>>", self.apply_template)
        template_box.pack(side="left", padx=(0, 12), pady=8)

        self.editor = tk.Text(
            self,
            bg="#ffffff",
            fg="#111827",
            wrap="word",
            padx=18,
            pady=18,
            insertbackground="#111827",
            font=("Segoe UI", 12),
            undo=True,
            tabs=16,
        )
        self.editor.pack(fill="both", expand=True, padx=12, pady=(10, 0))

        self.editor.bind("<KeyRelease>", self.on_editor_change)
        self.editor.bind("<ButtonRelease>", self.on_editor_change)

        status = tk.Frame(self, bg="#f8fafc", height=32)
        status.pack(fill="x", side="bottom")
        status.pack_propagate(False)

        self.status_label = tk.Label(
            status,
            textvariable=self.status_var,
            bg="#f8fafc",
            fg="#374151",
            font=("Segoe UI", 10),
        )
        self.status_label.pack(side="left", padx=12, pady=4)

        self.update_status()

    def bind_shortcuts(self):
        self.bind("<Control-n>", lambda e: self.new_document())
        self.bind("<Control-o>", lambda e: self.open_document())
        self.bind("<Control-s>", lambda e: self.save_document())
        self.bind("<Control-b>", lambda e: self.apply_bold())
        self.bind("<Control-i>", lambda e: self.apply_italic())
        self.bind("<Control-u>", lambda e: self.apply_underline())
        self.bind("<Control-d>", lambda e: self.toggle_dark_mode())

    def new_document(self, *_):
        if self.modified:
            answer = messagebox.askyesnocancel("Unsaved changes", "Save the current document first?")
            if answer is None:
                return
            if answer and not self.save_document():
                return

        self.editor.delete("1.0", tk.END)
        self.document = DocumentModel()
        self.current_file = None
        self.modified = False
        self.file_title_var.set("Untitled Document")
        self.update_status()

    def apply_template(self, *_):
        picked = self.template_var.get()
        if picked in self.templates:
            text = self.templates[picked]
            self.editor.delete("1.0", tk.END)
            self.editor.insert("1.0", text)
            self.modified = True
            self.file_title_var.set(picked)
            self.update_status()

    def open_document(self, *_):
        file_path = filedialog.askopenfilename(
            title="Open document",
            filetypes=[("Text files", "*.txt *.lwd *.json"), ("All files", "*.*")],
        )
        if not file_path:
            return

        try:
            with open(file_path, "r", encoding="utf-8") as handle:
                data = handle.read()

            if file_path.lower().endswith(".json"):
                payload = json.loads(data)
                text = payload.get("text", "")
                self.file_title_var.set(payload.get("title", "Untitled Document"))
            else:
                text = data
                self.file_title_var.set(os.path.basename(file_path))

            self.editor.delete("1.0", tk.END)
            self.editor.insert("1.0", text)
            self.current_file = file_path
            self.modified = False
            self.document = DocumentModel()
            self.document.title = self.file_title_var.get()
            self.update_status()
        except Exception as exc:
            messagebox.showerror("Open failed", str(exc))

    def save_document(self, *_):
        if self.current_file:
            return self.save_to_path(self.current_file)
        return self.save_as()

    def save_as(self):
        file_path = filedialog.asksaveasfilename(
            title="Save as",
            defaultextension=".lwd",
            filetypes=[
                ("LWO9 document", "*.lwd"),
                ("Text file", "*.txt"),
                ("JSON file", "*.json"),
            ],
        )
        if not file_path:
            return False
        return self.save_to_path(file_path)

    def save_to_path(self, file_path):
        try:
            text = self.editor.get("1.0", tk.END)
            payload = {
                "title": self.file_title_var.get() or "Untitled Document",
                "saved_at": datetime.datetime.now().isoformat(timespec="seconds"),
                "text": text,
                "format": "lwo9",
                "version": "9.0",
            }

            ext = os.path.splitext(file_path)[1].lower()
            if ext in {".txt", ""}:
                with open(file_path, "w", encoding="utf-8") as handle:
                    handle.write(text)
            else:
                with open(file_path, "w", encoding="utf-8") as handle:
                    json.dump(payload, handle, ensure_ascii=False, indent=2)

            self.current_file = file_path
            self.modified = False
            self.document.touch()
            self.status_var.set("Saved")
            return True
        except Exception as exc:
            messagebox.showerror("Save failed", str(exc))
            return False

    def autosave_loop(self):
        if self.modified:
            try:
                payload = {
                    "title": self.file_title_var.get() or "Untitled Document",
                    "saved_at": datetime.datetime.now().isoformat(timespec="seconds"),
                    "text": self.editor.get("1.0", tk.END),
                    "version": "9.0",
                }
                with open(AUTOSAVE_PATH, "w", encoding="utf-8") as handle:
                    json.dump(payload, handle, ensure_ascii=False, indent=2)
            except Exception:
                pass
        self.after(4000, self.autosave_loop)

    def load_autosave(self):
        if not os.path.exists(AUTOSAVE_PATH):
            self.editor.insert("1.0", "Welcome to LWO9.0\n\nStart typing...")
            self.file_title_var.set("Untitled Document")
            self.update_status()
            return

        try:
            with open(AUTOSAVE_PATH, "r", encoding="utf-8") as handle:
                payload = json.load(handle)
            text = payload.get("text", "")
            self.editor.insert("1.0", text)
            self.file_title_var.set(payload.get("title", "Untitled Document"))
            self.modified = False
            self.status_var.set("Recovered autosave")
        except Exception:
            self.editor.insert("1.0", "Welcome to LWO9.0\n\nStart typing...")
            self.file_title_var.set("Untitled Document")

        self.update_status()

    def on_editor_change(self, *_):
        self.modified = True
        self.update_status()

    def update_status(self):
        text = self.editor.get("1.0", tk.END)
        words = len(re.findall(r"\S+", text))
        chars = len(text) - 1 if text.endswith("\n") else len(text)
        self.status_var.set(f"Words: {words} | Characters: {chars} | {self.file_title_var.get()}")

    def apply_bold(self, *_):
        self.toggle_tag("bold", "bold")

    def apply_italic(self, *_):
        self.toggle_tag("italic", "italic")

    def apply_underline(self, *_):
        self.toggle_tag("underline", "underline")

    def toggle_tag(self, tag_name, font_style):
        try:
            if not self.editor.tag_ranges("sel"):
                self.editor.insert(tk.INSERT, " ")
            start = self.editor.index("sel.first")
            end = self.editor.index("sel.last")
            if self.editor.tag_has(tag_name, start):
                self.editor.tag_remove(tag_name, start, end)
            else:
                self.editor.tag_add(tag_name, start, end)

            if font_style == "bold":
                self.editor.tag_configure(tag_name, font=("Segoe UI", self.font_size.get(), "bold"))
            elif font_style == "italic":
                self.editor.tag_configure(tag_name, font=("Segoe UI", self.font_size.get(), "italic"))
            elif font_style == "underline":
                self.editor.tag_configure(tag_name, underline=True)
        except Exception:
            pass

    def apply_font_size(self):
        try:
            if not self.editor.tag_ranges("sel"):
                return
            start = self.editor.index("sel.first")
            end = self.editor.index("sel.last")
            size = int(self.font_size.get())
            tag_name = f"size_{size}"
            self.editor.tag_add(tag_name, start, end)
            self.editor.tag_configure(tag_name, font=("Segoe UI", size))
        except Exception:
            pass

    def set_alignment(self, alignment):
        self.editor.tag_configure("alignment", justify=alignment)
        if self.editor.tag_ranges("sel"):
            start = self.editor.index("sel.first")
            end = self.editor.index("sel.last")
            self.editor.tag_add("alignment", start, end)
        else:
            self.editor.configure(justify=alignment)
        self.editor.focus_set()

    def copy_text(self, *_):
        selection = self.editor.selection_get()
        if selection:
            self.clipboard_clear()
            self.clipboard_append(selection)
            self.status_var.set("Selection copied")

    def clear_document(self, *_):
        self.editor.delete("1.0", tk.END)
        self.modified = True
        self.update_status()

    def toggle_dark_mode(self, *_):
        self.dark_mode = not self.dark_mode
        if self.dark_mode:
            self.editor.configure(bg="#111827", fg="#f9fafb", insertbackground="#ffffff")
            self.configure(bg="#111827")
            self.status_label.configure(fg="#d1d5db")
        else:
            self.editor.configure(bg="#ffffff", fg="#111827", insertbackground="#111827")
            self.configure(bg="#f2f4f7")
            self.status_label.configure(fg="#374151")

    def on_close(self):
        if self.modified:
            answer = messagebox.askyesnocancel("Quit?", "Do you want to save before exiting?")
            if answer is None:
                return
            if answer and not self.save_document():
                return
        self.destroy()


if __name__ == "__main__":
    app = LWO9App()
    app.mainloop()
