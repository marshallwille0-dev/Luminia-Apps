import os
import subprocess
import threading
import tkinter as tk
import webbrowser
from tkinter import filedialog, ttk, scrolledtext, messagebox, simpledialog


class CodeInIDE:
    def __init__(self, root):
        self.root = root
        self.root.title("CodeIn Lite")
        self.root.geometry("1000x700")
        self.root.configure(bg="#1e1e1e")

        self.current_file = None
        self.process = None

        self.setup_styles()
        self.setup_ui()
        self.bind_shortcuts()

    # ======================================================
    # STYLES
    # ======================================================

    def setup_styles(self):
        self.style = ttk.Style()
        self.style.theme_use("clam")

        self.style.configure(
            ".",
            background="#252526",
            foreground="#cccccc",
            font=("Segoe UI", 10)
        )

        self.style.configure(
            "TFrame",
            background="#1e1e1e"
        )

        self.style.configure(
            "Sidebar.TFrame",
            background="#333333"
        )

        self.style.configure(
            "Header.TFrame",
            background="#2d2d2d"
        )

        self.style.configure(
            "TCombobox",
            fieldbackground="#3c3c3c",
            background="#252526",
            foreground="white"
        )

    # ======================================================
    # UI
    # ======================================================

    def setup_ui(self):

        # ---------------- HEADER ----------------

        header = ttk.Frame(
            self.root,
            style="Header.TFrame"
        )

        header.pack(
            fill=tk.X,
            side=tk.TOP,
            ipady=4
        )

        title_lbl = tk.Label(
            header,
            text="CodeIn Lite",
            bg="#2d2d2d",
            fg="#007acc",
            font=("Arial", 12, "bold")
        )

        title_lbl.pack(
            side=tk.LEFT,
            padx=10
        )

        # NEW

        tk.Button(
            header,
            text="📄 New",
            command=self.new_file,
            bg="#3c3c3c",
            fg="white",
            bd=0,
            padx=8
        ).pack(
            side=tk.LEFT,
            padx=2
        )

        # OPEN

        tk.Button(
            header,
            text="📁 Open",
            command=self.open_file,
            bg="#3c3c3c",
            fg="white",
            bd=0,
            padx=8
        ).pack(
            side=tk.LEFT,
            padx=2
        )

        # SAVE

        tk.Button(
            header,
            text="💾 Save",
            command=self.save_file,
            bg="#3c3c3c",
            fg="white",
            bd=0,
            padx=8
        ).pack(
            side=tk.LEFT,
            padx=2
        )

        # SAVE AS

        tk.Button(
            header,
            text="Save As",
            command=self.save_as,
            bg="#3c3c3c",
            fg="white",
            bd=0,
            padx=8
        ).pack(
            side=tk.LEFT,
            padx=2
        )

        # LANGUAGE

        self.lang_var = tk.StringVar(
            value="Python"
        )

        languages = [
            "Python",
            "Lua",
            "JavaScript",
            "C",
            "C++",
            "Assembly",
            "Java",
            "HTML/Web",
            "Kotlin",
            "C#",
            "Rust",
            "YAML"
        ]

        self.lang_menu = ttk.Combobox(
            header,
            textvariable=self.lang_var,
            values=languages,
            state="readonly",
            width=11
        )

        self.lang_menu.pack(
            side=tk.LEFT,
            padx=8
        )

        # FIND

        tk.Button(
            header,
            text="🔎 Find",
            command=self.find_text,
            bg="#3c3c3c",
            fg="white",
            bd=0,
            padx=8
        ).pack(
            side=tk.LEFT,
            padx=2
        )

        # GO TO LINE

        tk.Button(
            header,
            text="Go to line",
            command=self.goto_line,
            bg="#3c3c3c",
            fg="white",
            bd=0,
            padx=8
        ).pack(
            side=tk.LEFT,
            padx=2
        )

        # BLOCKS

        tk.Button(
            header,
            text="🧱 Blocks",
            command=self.open_block_builder,
            bg="#007acc",
            fg="white",
            bd=0,
            font=("Arial", 9, "bold"),
            padx=8
        ).pack(
            side=tk.LEFT,
            padx=4
        )

        # RUN

        tk.Button(
            header,
            text="▶ Run",
            command=self.run_code,
            bg="#2e7d32",
            fg="white",
            bd=0,
            font=("Arial", 9, "bold"),
            padx=10
        ).pack(
            side=tk.LEFT,
            padx=2
        )

        # STOP

        tk.Button(
            header,
            text="■ Stop",
            command=self.stop_code,
            bg="#b71c1c",
            fg="white",
            bd=0,
            padx=8
        ).pack(
            side=tk.LEFT,
            padx=2
        )

        # ---------------- MAIN SPLITTER ----------------

        main_splitter = tk.PanedWindow(
            self.root,
            orient=tk.HORIZONTAL,
            bg="#1e1e1e",
            bd=0,
            sashwidth=4
        )

        main_splitter.pack(
            fill=tk.BOTH,
            expand=True
        )

        # ---------------- SIDEBAR ----------------

        sidebar = ttk.Frame(
            main_splitter,
            style="Sidebar.TFrame",
            width=190
        )

        main_splitter.add(
            sidebar,
            minsize=150
        )

        tk.Label(
            sidebar,
            text="EXPLORER",
            bg="#333333",
            fg="#aaaaaa",
            font=("Arial", 8, "bold")
        ).pack(
            anchor="w",
            padx=10,
            pady=5
        )

        self.file_lbl = tk.Label(
            sidebar,
            text="No file open",
            bg="#333333",
            fg="#888888",
            font=("Arial", 9),
            wraplength=140,
            justify="left"
        )

        self.file_lbl.pack(
            anchor="w",
            padx=10,
            pady=2
        )

        # Language info

        self.info_lbl = tk.Label(
            sidebar,
            text="Language: Python",
            bg="#333333",
            fg="#888888",
            font=("Arial", 8)
        )

        self.info_lbl.pack(
            anchor="w",
            padx=10,
            pady=10
        )

        self.lang_menu.bind(
            "<<ComboboxSelected>>",
            self.language_changed
        )

        # ---------------- EDITOR + TERMINAL ----------------

        editor_splitter = tk.PanedWindow(
            main_splitter,
            orient=tk.VERTICAL,
            bg="#1e1e1e",
            bd=0,
            sashwidth=4
        )

        main_splitter.add(
            editor_splitter
        )

        # ---------------- EDITOR AREA ----------------

        editor_frame = tk.Frame(
            editor_splitter,
            bg="#1e1e1e"
        )

        editor_splitter.add(
            editor_frame,
            minsize=250
        )

        # LINE NUMBERS

        self.line_numbers = tk.Text(
            editor_frame,
            width=5,
            bg="#252526",
            fg="#858585",
            insertbackground="#858585",
            font=("Consolas", 11),
            bd=0,
            state="disabled",
            takefocus=0
        )

        self.line_numbers.pack(
            side=tk.LEFT,
            fill=tk.Y
        )

        # CODE EDITOR

        self.editor = scrolledtext.ScrolledText(
            editor_frame,
            wrap=tk.NONE,
            undo=True,
            bg="#1e1e1e",
            fg="#d4d4d4",
            insertbackground="white",
            selectbackground="#264f78",
            font=("Consolas", 11),
            bd=0
        )

        self.editor.pack(
            side=tk.LEFT,
            fill=tk.BOTH,
            expand=True
        )

        self.editor.bind(
            "<KeyRelease>",
            self.editor_changed
        )

        self.editor.bind(
            "<MouseWheel>",
            self.update_line_numbers
        )

        # ---------------- TERMINAL ----------------

        term_frame = tk.Frame(
            editor_splitter,
            bg="#121212"
        )

        editor_splitter.add(
            term_frame,
            minsize=120
        )

        term_top = tk.Frame(
            term_frame,
            bg="#121212"
        )

        term_top.pack(
            fill=tk.X
        )

        tk.Label(
            term_top,
            text="TERMINAL",
            bg="#121212",
            fg="#007acc",
            font=("Consolas", 8, "bold")
        ).pack(
            side=tk.LEFT,
            padx=5,
            pady=2
        )

        tk.Button(
            term_top,
            text="Clear",
            command=self.clear_terminal,
            bg="#333333",
            fg="white",
            bd=0,
            padx=6
        ).pack(
            side=tk.RIGHT,
            padx=4
        )

        self.terminal = scrolledtext.ScrolledText(
            term_frame,
            bg="#121212",
            fg="#00ff00",
            insertbackground="white",
            font=("Consolas", 10),
            bd=0
        )

        self.terminal.pack(
            fill=tk.BOTH,
            expand=True,
            padx=2,
            pady=2
        )

        # ---------------- STATUS BAR ----------------

        self.status = tk.Label(
            self.root,
            text="Ready",
            bg="#007acc",
            fg="white",
            anchor="w",
            padx=8,
            font=("Segoe UI", 8)
        )

        self.status.pack(
            fill=tk.X,
            side=tk.BOTTOM
        )

        self.log(
            "[CodeIn Lite] IDE initialized.\n"
        )

        self.log(
            "[CodeIn Lite] Ready.\n"
        )

        self.update_line_numbers()

    # ======================================================
    # SHORTCUTS
    # ======================================================

    def bind_shortcuts(self):

        self.root.bind(
            "<Control-s>",
            lambda event: self.save_file()
        )

        self.root.bind(
            "<Control-o>",
            lambda event: self.open_file()
        )

        self.root.bind(
            "<Control-n>",
            lambda event: self.new_file()
        )

        self.root.bind(
            "<Control-f>",
            lambda event: self.find_text()
        )

        self.root.bind(
            "<Control-g>",
            lambda event: self.goto_line()
        )

        self.root.bind(
            "<F5>",
            lambda event: self.run_code()
        )

    # ======================================================
    # LINE NUMBERS
    # ======================================================

    def update_line_numbers(self, event=None):

        self.line_numbers.config(
            state="normal"
        )

        self.line_numbers.delete(
            "1.0",
            tk.END
        )

        line_count = int(
            self.editor.index(
                "end-1c"
            ).split(".")[0]
        )

        numbers = "\n".join(
            str(i)
            for i in range(1, line_count + 1)
        )

        self.line_numbers.insert(
            "1.0",
            numbers
        )

        self.line_numbers.config(
            state="disabled"
        )

        self.line_numbers.yview_moveto(
            self.editor.yview()[0]
        )

    # ======================================================
    # EDITOR CHANGE
    # ======================================================

    def editor_changed(self, event=None):

        self.update_line_numbers()

        self.status.config(
            text="Modified"
        )

        self.simple_highlight()

    # ======================================================
    # BASIC SYNTAX HIGHLIGHTING
    # ======================================================

    def simple_highlight(self):

        # Keep this deliberately simple for CodeIn Lite.

        self.editor.tag_config(
            "keyword",
            foreground="#569cd6"
        )

        self.editor.tag_config(
            "string",
            foreground="#ce9178"
        )

        self.editor.tag_config(
            "comment",
            foreground="#6a9955"
        )

        # Remove old tags

        for tag in (
            "keyword",
            "string",
            "comment"
        ):
            self.editor.tag_remove(
                tag,
                "1.0",
                tk.END
            )

        lang = self.lang_var.get()

        keyword_sets = {

            "Python": [
                "def", "class", "if", "else",
                "elif", "for", "while", "in",
                "import", "from", "return",
                "True", "False", "None",
                "and", "or", "not", "try",
                "except", "with", "as"
            ],

            "Lua": [
                "function", "local", "if",
                "then", "else", "elseif",
                "end", "for", "while",
                "do", "return", "true",
                "false", "nil"
            ],

            "JavaScript": [
                "function", "let", "const",
                "var", "if", "else",
                "for", "while", "return",
                "true", "false", "null",
                "class", "new"
            ],

            "C": [
                "int", "char", "float",
                "double", "void", "if",
                "else", "for", "while",
                "return", "struct"
            ],

            "C++": [
                "int", "char", "float",
                "double", "void", "if",
                "else", "for", "while",
                "return", "class",
                "public", "private",
                "using", "namespace",
                "include"
            ]
        }

        keywords = keyword_sets.get(
            lang,
            []
        )

        for word in keywords:

            start = "1.0"

            while True:

                pos = self.editor.search(
                    r"\m" + word + r"\M",
                    start,
                    tk.END,
                    regexp=True
                )

                if not pos:
                    break

                end = f"{pos}+{len(word)}c"

                self.editor.tag_add(
                    "keyword",
                    pos,
                    end
                )

                start = end

        # Comments

        if lang == "Python":

            start = "1.0"

            while True:

                pos = self.editor.search(
                    "#",
                    start,
                    tk.END
                )

                if not pos:
                    break

                line_end = self.editor.index(
                    f"{pos} lineend"
                )

                self.editor.tag_add(
                    "comment",
                    pos,
                    line_end
                )

                start = line_end

        elif lang in (
            "C",
            "C++",
            "Java",
            "JavaScript",
            "Kotlin",
            "C#",
            "Rust"
        ):

            start = "1.0"

            while True:

                pos = self.editor.search(
                    "//",
                    start,
                    tk.END
                )

                if not pos:
                    break

                line_end = self.editor.index(
                    f"{pos} lineend"
                )

                self.editor.tag_add(
                    "comment",
                    pos,
                    line_end
                )

                start = line_end

    # ======================================================
    # LANGUAGE
    # ======================================================

    def language_changed(self, event=None):

        self.info_lbl.config(
            text=f"Language: {self.lang_var.get()}"
        )

        self.simple_highlight()

    # ======================================================
    # LOG
    # ======================================================

    def log(self, msg):

        self.terminal.insert(
            tk.END,
            msg
        )

        self.terminal.see(
            tk.END
        )

    # ======================================================
    # NEW FILE
    # ======================================================

    def new_file(self):

        self.editor.delete(
            "1.0",
            tk.END
        )

        self.current_file = None

        self.file_lbl.config(
            text="Untitled",
            fg="#ffffff"
        )

        self.status.config(
            text="New file"
        )

        self.log(
            "[CodeIn] New file created.\n"
        )

        self.update_line_numbers()

    # ======================================================
    # OPEN FILE
    # ======================================================

    def open_file(self):

        path = filedialog.askopenfilename(
            title="Open Code File",
            filetypes=[
                (
                    "Supported files",
                    "*.py *.lua *.js *.c *.cpp *.cc "
                    "*.asm *.s *.S *.java *.html *.htm "
                    "*.kt *.cs *.rs *.yaml *.yml"
                ),
                ("Python", "*.py"),
                ("Lua", "*.lua"),
                ("JavaScript", "*.js"),
                ("C", "*.c"),
                ("C++", "*.cpp *.cc"),
                ("Assembly", "*.asm *.s *.S"),
                ("Java", "*.java"),
                ("HTML", "*.html *.htm"),
                ("Kotlin", "*.kt"),
                ("C#", "*.cs"),
                ("Rust", "*.rs"),
                ("YAML", "*.yaml *.yml"),
                ("All files", "*.*")
            ]
        )

        if not path:
            return

        try:

            with open(
                path,
                "r",
                encoding="utf-8"
            ) as f:

                content = f.read()

            self.editor.delete(
                "1.0",
                tk.END
            )

            self.editor.insert(
                tk.END,
                content
            )

            self.current_file = path

            self.file_lbl.config(
                text=os.path.basename(path),
                fg="#ffffff"
            )

            self.auto_detect_lang(
                path
            )

            self.update_line_numbers()
            self.simple_highlight()

            self.status.config(
                text="File opened"
            )

            self.log(
                f"[CodeIn] Opened: {path}\n"
            )

        except Exception as e:

            messagebox.showerror(
                "Open Error",
                str(e)
            )

    # ======================================================
    # SAVE
    # ======================================================

    def save_file(self):

        if not self.current_file:
            return self.save_as()

        try:

            with open(
                self.current_file,
                "w",
                encoding="utf-8"
            ) as f:

                f.write(
                    self.editor.get(
                        "1.0",
                        "end-1c"
                    )
                )

            self.status.config(
                text="Saved"
            )

            self.log(
                f"[CodeIn] Saved: {self.current_file}\n"
            )

            return True

        except Exception as e:

            messagebox.showerror(
                "Save Error",
                str(e)
            )

            return False

    # ======================================================
    # SAVE AS
    # ======================================================

    def save_as(self):

        path = filedialog.asksaveasfilename(
            title="Save Code File",
            defaultextension=".py",
            filetypes=[
                ("Python", "*.py"),
                ("Lua", "*.lua"),
                ("JavaScript", "*.js"),
                ("C", "*.c"),
                ("C++", "*.cpp"),
                ("Assembly", "*.asm"),
                ("Java", "*.java"),
                ("HTML", "*.html"),
                ("Kotlin", "*.kt"),
                ("C#", "*.cs"),
                ("Rust", "*.rs"),
                ("YAML", "*.yaml"),
                ("All files", "*.*")
            ]
        )

        if not path:
            return False

        self.current_file = path

        self.file_lbl.config(
            text=os.path.basename(path),
            fg="#ffffff"
        )

        self.auto_detect_lang(
            path
        )

        return self.save_file()

    # ======================================================
    # LANGUAGE DETECTION
    # ======================================================

    def auto_detect_lang(self, path):

        ext_map = {
            ".py": "Python",
            ".lua": "Lua",
            ".js": "JavaScript",
            ".c": "C",
            ".cpp": "C++",
            ".cc": "C++",
            ".asm": "Assembly",
            ".s": "Assembly",
            ".java": "Java",
            ".html": "HTML/Web",
            ".htm": "HTML/Web",
            ".kt": "Kotlin",
            ".cs": "C#",
            ".rs": "Rust",
            ".yaml": "YAML",
            ".yml": "YAML"
        }

        ext = os.path.splitext(
            path
        )[1].lower()

        if ext in ext_map:

            self.lang_var.set(
                ext_map[ext]
            )

            self.info_lbl.config(
                text=f"Language: {ext_map[ext]}"
            )

    # ======================================================
    # RUN
    # ======================================================

    def run_code(self):

        if self.process is not None:

            self.log(
                "[CodeIn] A program is already running.\n"
            )

            return

        if not self.current_file:

            if not self.save_as():
                return

        else:

            if not self.save_file():
                return

        lang = self.lang_var.get()

        file_path = self.current_file

        file_dir, file_name = os.path.split(
            file_path
        )

        base_name, _ = os.path.splitext(
            file_name
        )

        self.clear_terminal()

        self.log(
            f"[CodeIn] Running {lang}...\n"
        )

        self.status.config(
            text="Running..."
        )

        # Assembly

        if lang == "Assembly":

            self.log(
                "[CodeIn] Assembly execution is not available yet.\n"
            )

            self.log(
                "[CodeIn] Assembly editing is enabled.\n"
            )

            self.status.config(
                text="Assembly editing mode"
            )

            return

        # YAML

        if lang == "YAML":

            self.log(
                "[CodeIn] YAML is a configuration/data language.\n"
            )

            self.log(
                "[CodeIn] YAML execution is not available.\n"
            )

            self.status.config(
                text="YAML editing mode"
            )

            return

        # HTML

        if lang == "HTML/Web":

            try:

                webbrowser.open(
                    os.path.abspath(file_path)
                )

                self.log(
                    "[CodeIn] Opened HTML in browser.\n"
                )

                self.status.config(
                    text="HTML opened in browser"
                )

            except Exception as e:

                self.log(
                    f"[CodeIn] Browser error: {e}\n"
                )

            return

        # Executable

        executable = os.path.join(
            file_dir,
            base_name
        )

        if os.name == "nt":
            executable += ".exe"

        commands = {

            "Python": [
                "python",
                file_path
            ],

            "Lua": [
                "lua",
                file_path
            ],

            "JavaScript": [
                "node",
                file_path
            ],

            "C": [
                "gcc",
                file_path,
                "-o",
                executable
            ],

            "C++": [
                "g++",
                file_path,
                "-o",
                executable
            ],

            "Java": [
                "javac",
                file_path
            ],

            "Kotlin": [
                "kotlinc",
                file_path,
                "-include-runtime",
                "-d",
                os.path.join(
                    file_dir,
                    base_name + ".jar"
                )
            ],

            "Rust": [
                "rustc",
                file_path,
                "-o",
                executable
            ]
        }

        command = commands.get(
            lang
        )

        if not command:

            self.log(
                f"[CodeIn] No runtime configured for {lang}.\n"
            )

            self.status.config(
                text="No runtime"
            )

            return

        thread = threading.Thread(
            target=self.execute_program,
            args=(
                lang,
                command,
                file_dir,
                executable,
                base_name
            ),
            daemon=True
        )

        thread.start()

    # ======================================================
    # EXECUTE
    # ======================================================

    def execute_program(
        self,
        lang,
        command,
        file_dir,
        executable,
        base_name
    ):

        try:

            # Compile first for compiled languages

            compiled = lang in (
                "C",
                "C++",
                "Kotlin",
                "Rust",
                "Java"
            )

            self.process = subprocess.Popen(
                command,
                cwd=file_dir,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                bufsize=1
            )

            for line in iter(
                self.process.stdout.readline,
                ""
            ):

                if line:
                    self.root.after(
                        0,
                        self.log,
                        line
                    )

            self.process.stdout.close()

            return_code = self.process.wait()

            # Run compiled programs

            if return_code == 0:

                if lang in ("C", "C++", "Rust"):

                    self.root.after(
                        0,
                        self.run_executable,
                        executable,
                        file_dir
                    )

                    return

                if lang == "Java":

                    java_process = subprocess.Popen(
                        [
                            "java",
                            "-cp",
                            file_dir,
                            base_name
                        ],
                        cwd=file_dir,
                        stdout=subprocess.PIPE,
                        stderr=subprocess.STDOUT,
                        text=True
                    )

                    for line in iter(
                        java_process.stdout.readline,
                        ""
                    ):

                        self.root.after(
                            0,
                            self.log,
                            line
                        )

                    java_process.wait()

            self.root.after(
                0,
                self.execution_finished,
                return_code
            )

        except Exception as e:

            self.root.after(
                0,
                self.log,
                f"[Execution Error] {e}\n"
            )

            self.root.after(
                0,
                self.execution_finished,
                -1
            )

    # ======================================================
    # RUN COMPILED EXECUTABLE
    # ======================================================

    def run_executable(
        self,
        executable,
        file_dir
    ):

        try:

            self.process = subprocess.Popen(
                [executable],
                cwd=file_dir,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True
            )

            threading.Thread(
                target=self.read_process_output,
                daemon=True
            ).start()

        except Exception as e:

            self.log(
                f"[Run Error] {e}\n"
            )

            self.execution_finished(
                -1
            )

    # ======================================================
    # READ OUTPUT
    # ======================================================

    def read_process_output(self):

        try:

            for line in iter(
                self.process.stdout.readline,
                ""
            ):

                if line:
                    self.root.after(
                        0,
                        self.log,
                        line
                    )

            code = self.process.wait()

            self.root.after(
                0,
                self.execution_finished,
                code
            )

        except Exception as e:

            self.root.after(
                0,
                self.log,
                f"[Output Error] {e}\n"
            )

            self.root.after(
                0,
                self.execution_finished,
                -1
            )

    # ======================================================
    # FINISHED
    # ======================================================

    def execution_finished(
        self,
        code
    ):

        self.process = None

        self.log(
            f"\n[CodeIn] Process finished with exit code {code}\n"
        )

        if code == 0:

            self.status.config(
                text="Finished successfully"
            )

        else:

            self.status.config(
                text=f"Finished with error: {code}"
            )

    # ======================================================
    # STOP
    # ======================================================

    def stop_code(self):

        if self.process is None:

            self.log(
                "[CodeIn] Nothing is running.\n"
            )

            return

        try:

            self.process.terminate()

            self.log(
                "[CodeIn] Process stopped.\n"
            )

            self.status.config(
                text="Stopped"

            )

            self.process = None

        except Exception as e:

            self.log(
                f"[CodeIn] Could not stop process: {e}\n"
            )

    # ======================================================
    # TERMINAL
    # ======================================================

    def clear_terminal(self):

        self.terminal.delete(
            "1.0",
            tk.END
        )

    # ======================================================
    # FIND
    # ======================================================

    def find_text(self):

        word = simpledialog.askstring(
            "Find",
            "Find text:"
        )

        if not word:
            return

        self.editor.tag_remove(
            "find",
            "1.0",
            tk.END
        )

        self.editor.tag_config(
            "find",
            background="#555500",
            foreground="white"
        )

        start = "1.0"
        found = False

        while True:

            pos = self.editor.search(
                word,
                start,
                tk.END
            )

            if not pos:
                break

            end = f"{pos}+{len(word)}c"

            self.editor.tag_add(
                "find",
                pos,
                end
            )

            start = end
            found = True

        if found:

            self.editor.see(
                "1.0"
            )

            self.status.config(
                text=f"Found: {word}"
            )

        else:

            self.status.config(
                text="Text not found"
            )

    # ======================================================
    # GO TO LINE
    # ======================================================

    def goto_line(self):

        line = simpledialog.askinteger(
            "Go to line",
            "Line number:",
            minvalue=1
        )

        if line is None:
            return

        index = f"{line}.0"

        try:

            self.editor.see(
                index
            )

            self.editor.mark_set(
                tk.INSERT,
                index
            )

            self.editor.focus()

            self.status.config(
                text=f"Line {line}"
            )

        except Exception:

            messagebox.showerror(
                "Go to line",
                "That line does not exist."
            )

    # ======================================================
    # BLOCK BUILDER
    # ======================================================

    def open_block_builder(self):

        BlockBuilderWindow(
            self
        )


# ==========================================================
# BLOCK BUILDER
# ==========================================================

class LegacyBlockBuilderWindow(tk.Toplevel):

    def __init__(
        self,
        master_ide
    ):

        super().__init__(
            master_ide.root
        )

        self.master_ide = master_ide

        self.title(
            "CodeIn Lite - Blocks"
        )

        self.geometry(
            "500x560"
        )

        self.configure(
            bg="#252526"
        )

        self.blocks = []

        tk.Label(
            self,
            text="Block Builder",
            bg="#252526",
            fg="#007acc",
            font=("Arial", 11, "bold")
        ).pack(
            pady=6
        )

        palette = tk.Frame(
            self,
            bg="#333333"
        )

        palette.pack(
            fill=tk.X,
            padx=5,
            pady=5
        )

        tk.Button(
            palette,
            text="+ Print",
            command=lambda: self.add_block("print"),
            bg="#0288d1",
            fg="white",
            bd=0
        ).pack(
            side=tk.LEFT,
            padx=3,
            pady=3
        )

        tk.Button(
            palette,
            text="+ Variable",
            command=lambda: self.add_block("var"),
            bg="#7b1fa2",
            fg="white",
            bd=0
        ).pack(
            side=tk.LEFT,
            padx=3,
            pady=3
        )

        tk.Button(
            palette,
            text="+ Loop",
            command=lambda: self.add_block("loop"),
            bg="#e65100",
            fg="white",
            bd=0
        ).pack(
            side=tk.LEFT,
            padx=3,
            pady=3
        )

        self.block_container = tk.Frame(
            self,
            bg="#1e1e1e"
        )

        self.block_container.pack(
            fill=tk.BOTH,
            expand=True,
            padx=5,
            pady=5
        )

        tk.Button(
            self,
            text="⚡ Convert Blocks to Code",
            command=self.generate_code,
            bg="#2e7d32",
            fg="white",
            font=("Arial", 10, "bold"),
            bd=0
        ).pack(
            fill=tk.X,
            padx=5,
            pady=5
        )

    # ======================================================
    # ADD BLOCK
    # ======================================================

    def add_block(
        self,
        btype
    ):

        frame = tk.Frame(
            self.block_container,
            bg="#3c3c3c",
            pady=4,
            padx=4
        )

        frame.pack(
            fill=tk.X,
            pady=2,
            padx=2
        )

        block_data = {
            "type": btype,
            "frame": frame
        }

        if btype == "print":

            tk.Label(
                frame,
                text="Print:",
                bg="#0288d1",
                fg="white",
                font=("Arial", 8, "bold")
            ).pack(
                side=tk.LEFT,
                padx=2
            )

            entry = tk.Entry(
                frame,
                bg="#1e1e1e",
                fg="white",
                insertbackground="white"
            )

            entry.insert(
                0,
                '"Hello World"'
            )

            entry.pack(
                side=tk.LEFT,
                fill=tk.X,
                expand=True,
                padx=2
            )

            block_data["input"] = entry

        elif btype == "var":

            tk.Label(
                frame,
                text="Set Var:",
                bg="#7b1fa2",
                fg="white",
                font=("Arial", 8, "bold")
            ).pack(
                side=tk.LEFT,
                padx=2
            )

            var_name = tk.Entry(
                frame,
                bg="#1e1e1e",
                fg="white",
                width=8,
                insertbackground="white"
            )

            var_name.insert(
                0,
                "x"
            )

            var_name.pack(
                side=tk.LEFT,
                padx=2
            )

            tk.Label(
                frame,
                text="=",
                bg="#3c3c3c",
                fg="white"
            ).pack(
                side=tk.LEFT
            )

            var_val = tk.Entry(
                frame,
                bg="#1e1e1e",
                fg="white",
                insertbackground="white"
            )

            var_val.insert(
                0,
                "10"
            )

            var_val.pack(
                side=tk.LEFT,
                fill=tk.X,
                expand=True,
                padx=2
            )

            block_data["var_name"] = var_name
            block_data["var_val"] = var_val

        elif btype == "loop":

            tk.Label(
                frame,
                text="Repeat:",
                bg="#e65100",
                fg="white",
                font=("Arial", 8, "bold")
            ).pack(
                side=tk.LEFT,
                padx=2
            )

            count = tk.Entry(
                frame,
                bg="#1e1e1e",
                fg="white",
                width=5,
                insertbackground="white"
            )

            count.insert(
                0,
                "5"
            )

            count.pack(
                side=tk.LEFT,
                padx=2
            )

            block_data["count"] = count

        tk.Button(
            frame,
            text="✕",
            command=lambda: self.remove_block(block_data),
            bg="#d32f2f",
            fg="white",
            bd=0
        ).pack(
            side=tk.RIGHT,
            padx=2
        )

        self.blocks.append(
            block_data
        )

    # ======================================================
    # REMOVE BLOCK
    # ======================================================

    def remove_block(
        self,
        block_data
    ):

        block_data["frame"].destroy()

        if block_data in self.blocks:
            self.blocks.remove(
                block_data
            )

    # ======================================================
    # GENERATE CODE
    # ======================================================

    def generate_code(self):

        target_lang = self.master_ide.lang_var.get()

        if target_lang not in (
            "Python",
            "Lua"
        ):

            messagebox.showinfo(
                "CodeIn Blocks",
                "Blocks currently generate Python and Lua."
            )

            return

        generated_lines = []

        for block in self.blocks:

            btype = block["type"]

            if btype == "print":

                value = block["input"].get()

                if target_lang == "Lua":
                    generated_lines.append(
                        f"print({value})"
                    )
                else:
                    generated_lines.append(
                        f"print({value})"
                    )

            elif btype == "var":

                name = block["var_name"].get()
                value = block["var_val"].get()

                if target_lang == "Lua":

                    generated_lines.append(
                        f"local {name} = {value}"
                    )

                else:

                    generated_lines.append(
                        f"{name} = {value}"
                    )

            elif btype == "loop":

                count = block["count"].get()

                if target_lang == "Lua":

                    generated_lines.append(
                        f'for i = 1, {count} do\n'
                        f'    print("Loop iteration: " .. i)\n'
                        f'end'
                    )

                else:

                    generated_lines.append(
                        f'for i in range({count}):\n'
                        f'    print(f"Loop iteration: {{i}}")'
                    )

        if not generated_lines:
            return

        if target_lang == "Lua":

            comment = "-- --- Code from Block Builder ---"

        else:

            comment = "# --- Code from Block Builder ---"

        output_code = "\n".join(
            generated_lines
        )

        self.master_ide.editor.insert(
            tk.END,
            f"\n{comment}\n"
            f"{output_code}\n"
        )

        self.master_ide.update_line_numbers()
        self.master_ide.simple_highlight()

        self.destroy()


# ==========================================================
# BLOCK BUILDER
# ==========================================================

class PreviousBlockBuilderWindow(tk.Toplevel):

    def __init__(self, master_ide):
        super().__init__(master_ide.root)
        self.master_ide = master_ide
        self.title("CodeIn Lite - Visual Blocks")
        self.geometry("620x650")
        self.configure(bg="#252526")
        self.blocks = []

        tk.Label(self, text="CodeIn Lite Visual Blocks", bg="#252526", fg="#007acc",
                 font=("Arial", 12, "bold")).pack(pady=6)
        tk.Label(self, text="Build Python/Lua code using blocks", bg="#252526", fg="#aaaaaa",
                 font=("Arial", 9)).pack(pady=(0, 5))

        palette = tk.Frame(self, bg="#333333")
        palette.pack(fill=tk.X, padx=5, pady=5)
        palette_blocks = (("+ Print", "print", "#0288d1"), ("+ Variable", "var", "#7b1fa2"),
                          ("+ Repeat", "loop", "#e65100"), ("+ Function", "function", "#1565c0"),
                          ("+ Call", "call", "#00897b"), ("+ Return", "return", "#c62828"))
        for label, btype, color in palette_blocks:
            tk.Button(palette, text=label, command=lambda value=btype: self.add_block(value),
                      bg=color, fg="white", bd=0).pack(side=tk.LEFT, padx=3, pady=3)

        canvas_frame = tk.Frame(self, bg="#1e1e1e")
        canvas_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        self.canvas = tk.Canvas(canvas_frame, bg="#1e1e1e", highlightthickness=0)
        scrollbar = tk.Scrollbar(canvas_frame, orient=tk.VERTICAL, command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.block_container = tk.Frame(self.canvas, bg="#1e1e1e")
        self.canvas.create_window((0, 0), window=self.block_container, anchor="nw")
        self.block_container.bind("<Configure>", self.update_scrollregion)

        tk.Button(self, text="Convert Blocks to Code", command=self.generate_code,
                  bg="#2e7d32", fg="white", font=("Arial", 10, "bold"), bd=0).pack(
                      fill=tk.X, padx=5, pady=5)

    def update_scrollregion(self, _event=None):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _entry(self, parent, value, width=None):
        options = {"bg": "#1e1e1e", "fg": "white", "insertbackground": "white"}
        if width is not None:
            options["width"] = width
        entry = tk.Entry(parent, **options)
        entry.insert(0, value)
        return entry

    def _delete_button(self, frame, block):
        tk.Button(frame, text="X", command=lambda: self.remove_block(block),
                  bg="#b71c1c", fg="white", bd=0).pack(side=tk.RIGHT, padx=2)

    def add_block(self, btype, parent=None):
        if parent is None:
            parent = self.block_container

        frame = tk.Frame(parent, bg="#3c3c3c", pady=5, padx=5)
        frame.pack(fill=tk.X, pady=3, padx=4)
        block = {"type": btype, "frame": frame}

        if btype == "print":
            tk.Label(frame, text="PRINT", bg="#0288d1", fg="white",
                     font=("Arial", 8, "bold")).pack(side=tk.LEFT, padx=4)
            block["input"] = self._entry(frame, '"Hello World"')
            block["input"].pack(side=tk.LEFT, fill=tk.X, expand=True)

        elif btype == "var":
            tk.Label(frame, text="SET", bg="#7b1fa2", fg="white",
                     font=("Arial", 8, "bold")).pack(side=tk.LEFT, padx=4)
            block["name"] = self._entry(frame, "x", 8)
            block["name"].pack(side=tk.LEFT, padx=3)
            tk.Label(frame, text="=", bg="#3c3c3c", fg="white").pack(side=tk.LEFT)
            block["value"] = self._entry(frame, "10")
            block["value"].pack(side=tk.LEFT, fill=tk.X, expand=True, padx=3)

        elif btype == "loop":
            tk.Label(frame, text="REPEAT", bg="#e65100", fg="white",
                     font=("Arial", 8, "bold")).pack(side=tk.LEFT, padx=4)
            block["count"] = self._entry(frame, "5", 6)
            block["count"].pack(side=tk.LEFT, padx=3)
            tk.Label(frame, text="times", bg="#3c3c3c", fg="white").pack(side=tk.LEFT)

        elif btype == "call":
            tk.Label(frame, text="CALL", bg="#00897b", fg="white",
                     font=("Arial", 8, "bold")).pack(side=tk.LEFT, padx=4)
            block["name"] = self._entry(frame, "greet", 12)
            block["name"].pack(side=tk.LEFT, padx=3)
            tk.Label(frame, text="arguments:", bg="#3c3c3c", fg="white").pack(side=tk.LEFT)
            block["args"] = self._entry(frame, '"Tiger"')
            block["args"].pack(side=tk.LEFT, fill=tk.X, expand=True, padx=3)

        elif btype == "return":
            tk.Label(frame, text="RETURN", bg="#c62828", fg="white",
                     font=("Arial", 8, "bold")).pack(side=tk.LEFT, padx=4)
            block["value"] = self._entry(frame, "x")
            block["value"].pack(side=tk.LEFT, fill=tk.X, expand=True, padx=3)

        elif btype == "function":
            header = tk.Frame(frame, bg="#1565c0")
            header.pack(fill=tk.X)
            tk.Label(header, text="DEFINE FUNCTION", bg="#1565c0", fg="white",
                     font=("Arial", 8, "bold")).pack(side=tk.LEFT, padx=4)
            block["name"] = self._entry(header, "greet", 12)
            block["name"].pack(side=tk.LEFT, padx=3)
            tk.Label(header, text="parameters:", bg="#1565c0", fg="white").pack(side=tk.LEFT, padx=3)
            block["params"] = self._entry(header, "name", 18)
            block["params"].pack(side=tk.LEFT, padx=3)
            body = tk.Frame(frame, bg="#202020")
            body.pack(fill=tk.X, padx=12, pady=5)
            tk.Label(body, text="Function body:", bg="#202020", fg="#aaaaaa",
                     font=("Arial", 8)).pack(anchor="w")
            body_buttons = tk.Frame(body, bg="#202020")
            body_buttons.pack(fill=tk.X, pady=3)
            nested = (("+ Print", "print", "#0288d1"), ("+ Variable", "var", "#7b1fa2"),
                      ("+ Repeat", "loop", "#e65100"), ("+ Return", "return", "#c62828"))
            for label, nested_type, color in nested:
                tk.Button(body_buttons, text=label,
                          command=lambda value=nested_type, target=body: self.add_block(value, target),
                          bg=color, fg="white", bd=0).pack(side=tk.LEFT, padx=2)
            block["body"] = body
            block["body_blocks"] = []

        self._delete_button(frame, block)
        if parent is self.block_container:
            self.blocks.append(block)
        else:
            for function_block in self.blocks:
                if function_block.get("body") is parent:
                    function_block.setdefault("body_blocks", []).append(block)
                    break

    def remove_block(self, block):
        block["frame"].destroy()
        if block in self.blocks:
            self.blocks.remove(block)
        for function_block in self.blocks:
            if block in function_block.get("body_blocks", []):
                function_block["body_blocks"].remove(block)

    def generate_block(self, block, target_lang, indent=""):
        btype = block["type"]
        if btype == "print":
            return [f"{indent}print({block['input'].get()})"]
        if btype == "var":
            name, value = block["name"].get(), block["value"].get()
            return [f"{indent}{'local ' if target_lang == 'Lua' else ''}{name} = {value}"]
        if btype == "loop":
            count = block["count"].get()
            if target_lang == "Lua":
                return [f"{indent}for i = 1, {count} do", f'{indent}    print("Loop iteration: " .. i)', f"{indent}end"]
            return [f"{indent}for i in range({count}):", f'{indent}    print(f"Loop iteration: {{i}}")']
        if btype == "call":
            return [f"{indent}{block['name'].get()}({block['args'].get()})"]
        if btype == "return":
            return [f"{indent}return {block['value'].get()}"]
        return []

    def generate_function(self, block, target_lang):
        name, params = block["name"].get().strip(), block["params"].get().strip()
        lines = [f"function {name}({params})" if target_lang == "Lua" else f"def {name}({params}):"]
        body_blocks = block.get("body_blocks", [])
        if not body_blocks:
            lines.append("    -- function body" if target_lang == "Lua" else "    pass")
        else:
            for body_block in body_blocks:
                lines.extend(self.generate_block(body_block, target_lang, "    "))
        if target_lang == "Lua":
            lines.append("end")
        return lines

    def generate_code(self):
        target_lang = self.master_ide.lang_var.get()
        if target_lang not in ("Python", "Lua"):
            messagebox.showinfo("CodeIn Blocks", "Visual Blocks currently generate Python and Lua.")
            return
        generated_lines = []
        for block in self.blocks:
            if block["type"] == "function":
                generated_lines.extend(self.generate_function(block, target_lang))
            else:
                generated_lines.extend(self.generate_block(block, target_lang))
        if not generated_lines:
            messagebox.showinfo("CodeIn Blocks", "Add some blocks first.")
            return
        comment = "-- --- Code from CodeIn Blocks ---" if target_lang == "Lua" else "# --- Code from CodeIn Blocks ---"
        self.master_ide.editor.insert(tk.END, "\n" + comment + "\n" + "\n".join(generated_lines) + "\n")
        self.master_ide.update_line_numbers()
        self.master_ide.simple_highlight()
        self.master_ide.status.config(text="Blocks converted to code")
        self.master_ide.log("[CodeIn Blocks] Generated code.\n")
        self.destroy()


# ==========================================================
# BLOCK BUILDER
# ==========================================================

class BlockBuilderWindow:
    def __init__(self, parent):
        self.master_ide = parent if hasattr(parent, "root") else None
        window_parent = parent.root if self.master_ide else parent
        self.window = tk.Toplevel(window_parent)
        self.window.title("CodeIn Blocks")
        self.window.geometry("1000x700")
        self.window.configure(bg="#1e1e1e")
        self.blocks = []

        top = tk.Frame(self.window, bg="#252526")
        top.pack(fill="x")
        tk.Label(top, text="CodeIn Blocks", fg="white", bg="#252526",
                 font=("Segoe UI", 16, "bold")).pack(side="left", padx=10, pady=8)
        tk.Button(top, text="Generate Python", command=self.generate_code,
                  bg="#333333", fg="white").pack(side="right", padx=10)

        palette = tk.Frame(self.window, bg="#181818", width=180)
        palette.pack(side="left", fill="y")
        tk.Label(palette, text="BLOCKS", fg="white", bg="#181818",
                 font=("Segoe UI", 11, "bold")).pack(pady=10)
        buttons = [("PRINT", "print"), ("SET VARIABLE", "set"), ("IF", "if"),
                   ("ELIF", "elif"), ("ELSE", "else"), ("REPEAT", "repeat"),
                   ("WHILE", "while"), ("DEF", "def"), ("CLASS", "class"),
                   ("CALL FUNCTION", "call"), ("RETURN", "return")]
        for text, block_type in buttons:
            tk.Button(palette, text=text, command=lambda b=block_type: self.add_block(b),
                      width=17, bg="#333333", fg="white", relief="flat").pack(pady=3)

        self.canvas = tk.Canvas(self.window, bg="#111111", highlightthickness=0)
        self.canvas.pack(side="left", fill="both", expand=True)
        scrollbar = tk.Scrollbar(self.window, orient="vertical", command=self.canvas.yview)
        scrollbar.pack(side="right", fill="y")
        self.canvas.configure(yscrollcommand=scrollbar.set)
        self.block_frame = tk.Frame(self.canvas, bg="#111111")
        self.canvas.create_window((0, 0), window=self.block_frame, anchor="nw")
        self.block_frame.bind("<Configure>", lambda event: self.canvas.configure(
            scrollregion=self.canvas.bbox("all")))

        output_frame = tk.Frame(self.window, bg="#252526")
        output_frame.pack(side="bottom", fill="x")
        self.output = scrolledtext.ScrolledText(output_frame, height=10, bg="#0d1117",
                                                fg="#dddddd", insertbackground="white")
        self.output.pack(fill="both", expand=True, padx=5, pady=5)
        self.refresh()

    def add_block(self, block_type, parent=None):
        block = {"type": block_type, "children": []}
        defaults = {
            "print": {"text": "Hello world!"},
            "set": {"name": "x", "value": "0"},
            "if": {"condition": "x == 1"},
            "elif": {"condition": "x == 2"},
            "repeat": {"times": "5"},
            "while": {"condition": "x < 10"},
            "def": {"name": "my_function", "parameters": ""},
            "class": {"name": "MyClass"},
            "call": {"name": "my_function", "arguments": ""},
            "return": {"value": ""}
        }
        block.update(defaults.get(block_type, {}))
        if parent is None:
            self.blocks.append(block)
        else:
            parent["children"].append(block)
        self.refresh()

    def delete_block(self, block):
        if self.remove_block(self.blocks, block):
            self.refresh()

    def remove_block(self, block_list, target):
        if target in block_list:
            block_list.remove(target)
            return True
        return any(self.remove_block(block["children"], target) for block in block_list)

    def move_up(self, block):
        self.move_block(block, -1)

    def move_down(self, block):
        self.move_block(block, 1)

    def move_block(self, target, direction):
        def search(block_list):
            if target in block_list:
                index = block_list.index(target)
                new_index = index + direction
                if 0 <= new_index < len(block_list):
                    block_list[index], block_list[new_index] = block_list[new_index], block_list[index]
                return True
            return any(search(block["children"]) for block in block_list)
        search(self.blocks)
        self.refresh()

    def refresh(self):
        for widget in self.block_frame.winfo_children():
            widget.destroy()
        for block in self.blocks:
            self.draw_block(self.block_frame, block, 0)

    def draw_block(self, parent, block, level):
        block_type = block["type"]
        colors = {"print": "#4c97ff", "set": "#ffbf00", "if": "#ffab19",
                  "elif": "#ffab19", "else": "#ffab19", "repeat": "#ffab19",
                  "while": "#ffab19", "def": "#9966ff", "class": "#9966ff",
                  "call": "#59c059", "return": "#ff6680"}
        color = colors.get(block_type, "#333333")
        frame = tk.Frame(parent, bg=color, padx=8, pady=5)
        frame.pack(fill="x", padx=(20 + level * 30, 10), pady=4)
        header = tk.Frame(frame, bg=color)
        header.pack(fill="x")
        tk.Label(header, text=block_type.upper(), bg=color, fg="white",
                 font=("Segoe UI", 10, "bold")).pack(side="left")
        tk.Button(header, text="x", command=lambda b=block: self.delete_block(b),
                  bg="#222222", fg="white", width=2).pack(side="right")
        tk.Button(header, text="down", command=lambda b=block: self.move_down(b),
                  bg="#222222", fg="white", width=5).pack(side="right", padx=2)
        tk.Button(header, text="up", command=lambda b=block: self.move_up(b),
                  bg="#222222", fg="white", width=3).pack(side="right")

        fields = {
            "print": (("Text / expression:", "text"),),
            "set": (("set", "name"), ("=", "value")),
            "if": (("if", "condition"),), "elif": (("elif", "condition"),),
            "repeat": (("repeat", "times"), ("times", None)),
            "while": (("while", "condition"),), "class": (("class", "name"),),
            "call": (("call", "name"), ("arguments", "arguments")),
            "return": (("return", "value"),)
        }
        if block_type == "def":
            fields["def"] = (("def", "name"), ("parameters:", "parameters"))
        for label, key in fields.get(block_type, ()):
            tk.Label(frame, text=label, bg=color, fg="white").pack(side="left", padx=2)
            if key is not None:
                entry = tk.Entry(frame, width=12 if key in ("name", "times") else 24)
                entry.insert(0, block[key])
                entry.pack(side="left", fill="x", expand=True, padx=4)
                entry.bind("<KeyRelease>", lambda event, b=block, k=key, e=entry: b.update({k: e.get()}))

        if block_type == "else":
            tk.Label(frame, text="else", bg=color, fg="white").pack(side="left")

        if block_type in ("if", "elif", "else", "repeat", "while", "def", "class"):
            body = tk.Frame(frame, bg="#222222", padx=5, pady=5)
            body.pack(fill="x", pady=(7, 0))
            tk.Label(body, text="inside:", bg="#222222", fg="#aaaaaa").pack(anchor="w")
            for child in block["children"]:
                self.draw_block(body, child, level + 1)
            add_frame = tk.Frame(body, bg="#222222")
            add_frame.pack(fill="x", pady=4)
            nested = (("+ Print", "print"), ("+ Set", "set"), ("+ If", "if"),
                      ("+ Elif", "elif"), ("+ Else", "else"), ("+ Repeat", "repeat"),
                      ("+ While", "while"), ("+ Def", "def"), ("+ Class", "class"),
                      ("+ Return", "return"), ("+ Call", "call"))
            for text, child_type in nested:
                tk.Button(add_frame, text=text, command=lambda t=child_type, b=block: self.add_block(t, b),
                          bg="#333333", fg="white", relief="flat").pack(side="left", padx=2)

    def generate_code(self):
        lines = []
        for block in self.blocks:
            lines.extend(self.generate_block(block, 0))
        code = "\n".join(lines)
        self.output.delete("1.0", "end")
        self.output.insert("1.0", code)
        if self.master_ide is not None and code:
            self.master_ide.editor.insert(tk.END, "\n# --- Code from CodeIn Blocks ---\n" + code + "\n")
            self.master_ide.update_line_numbers()
            self.master_ide.simple_highlight()
            self.master_ide.status.config(text="Blocks converted to code")
            self.master_ide.log("[CodeIn Blocks] Generated code.\n")

    def generate_block(self, block, indent):
        spaces = "    " * indent
        block_type = block["type"]
        lines = []
        if block_type == "print":
            text = block["text"]
            expression = text if text.startswith(("\"", "'")) or any(c in text for c in "+-*/()[]") else repr(text)
            lines.append(spaces + f"print({expression})")
        elif block_type == "set":
            lines.append(spaces + f"{block['name']} = {block['value']}")
        elif block_type == "if":
            lines.append(spaces + f"if {block['condition']}:")
        elif block_type == "elif":
            lines.append(spaces + f"elif {block['condition']}:")
        elif block_type == "else":
            lines.append(spaces + "else:")
        elif block_type == "repeat":
            lines.append(spaces + f"for _ in range({block['times']}):")
        elif block_type == "while":
            lines.append(spaces + f"while {block['condition']}:")
        elif block_type == "def":
            lines.append(spaces + f"def {block['name']}({block['parameters']}):")
        elif block_type == "class":
            lines.append(spaces + f"class {block['name']}:")
        elif block_type == "call":
            lines.append(spaces + f"{block['name']}({block['arguments']})")
        elif block_type == "return":
            lines.append(spaces + (f"return {block['value']}" if block["value"].strip() else "return"))
        if block_type in ("if", "elif", "else", "repeat", "while", "def", "class"):
            if block["children"]:
                for child in block["children"]:
                    lines.extend(self.generate_block(child, indent + 1))
            else:
                lines.append(spaces + "    pass")
        return lines


# ==========================================================
# START CODEIN
# ==========================================================

if __name__ == "__main__":

    root = tk.Tk()

    app = CodeInIDE(
        root
    )

    root.mainloop()