import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
from tkinter import font as tkfont
from tkinter import colorchooser
from datetime import datetime
import subprocess
import platform
import base64
import json
import os
import re
import math
import webbrowser
import io
import requests
from pathlib import Path

try:
    from PIL import Image, ImageTk
    PIL_OK = True
except ImportError:
    PIL_OK = False

try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    MATPLOTLIB_OK = True
except ImportError:
    MATPLOTLIB_OK = False

try:
    from docx import Document as DocxDocument
    from docx.shared import Pt
    DOCX_OK = True
except ImportError:
    DOCX_OK = False

try:
    from reportlab.pdfgen import canvas as pdf_canvas
    from reportlab.lib.pagesizes import A4, landscape
    REPORTLAB_OK = True
except ImportError:
    REPORTLAB_OK = False

try:
    import numpy
    import sympy
    MATHIMPORT_OK = True
except ImportError:
    MATHIMPORT_OK = False


APP_NAME = "Luminia Word"
VERSION = "3.2"

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
AUTOSAVE_DIR = os.path.join(BASE_DIR, "autosave")
os.makedirs(AUTOSAVE_DIR, exist_ok=True)

PAGE_W = 794
PAGE_H = 1123

DEFAULT_FONT = "Arial"
DEFAULT_SIZE = 12

LIGHT_APP = "#e9eaed"
DARK_APP = "#202124"

# ============================================================
# TEMPLATES
# ============================================================

TEMPLATES = {
    "Blank Document": {
        "title": "",
        "body": "",
    },

    "School Assignment": {
        "title": "School Assignment",
        "body": (
            "Name: \n"
            "Class: \n"
            "Date: \n\n"
            "Title: \n\n"
            "Introduction\n\n"
        ),
    },

    "Report": {
        "title": "Report",
        "body": (
            "REPORT\n\n"
            "Title: \n"
            "Author: \n"
            "Date: \n\n"
            "1. Introduction\n\n"
            "2. Main Content\n\n"
            "3. Conclusion\n\n"
        ),
    },

    "Letter": {
        "title": "Letter",
        "body": (
            "Your Name\n"
            "Your Address\n"
            "Date\n\n"
            "Dear __________,\n\n"
            "\n\n"
            "Yours sincerely,\n"
            "Your Name\n"
        ),
    },

    "Resume": {
        "title": "Resume",
        "body": (
            "YOUR NAME\n\n"
            "Contact Information\n"
            "Email: \n"
            "Phone: \n\n"
            "Profile\n\n"
            "Education\n\n"
            "Experience\n\n"
            "Skills\n\n"
            "Achievements\n"
        ),
    },

    "Notes": {
        "title": "Notes",
        "body": (
            "NOTES\n\n"
            "Topic: \n"
            "Date: \n\n"
            "• Main point\n"
            "• Important information\n"
            "• Examples\n\n"
        ),
    },

    "Research Paper": {
        "title": "Research Paper",
        "body": (
            "RESEARCH PAPER\n\n"
            "Title: \n"
            "Author: \n"
            "Date: \n\n"
            "Abstract\n\n"
            "Introduction\n\n"
            "Method\n\n"
            "Results\n\n"
            "Discussion\n\n"
            "Conclusion\n\n"
            "References\n"
        ),
    },

    "Project": {
        "title": "Project",
        "body": (
            "PROJECT\n\n"
            "Project Title: \n"
            "Name: \n"
            "Class: \n"
            "Date: \n\n"
            "1. Introduction\n\n"
            "2. Objectives\n\n"
            "3. Materials / Resources\n\n"
            "4. Procedure\n\n"
            "5. Results\n\n"
            "6. Conclusion\n\n"
        ),
    },
}


TEMPLATE_ICONS = {
    "Blank Document": "□",
    "School Assignment": "A",
    "Report": "R",
    "Letter": "L",
    "Resume": "CV",
    "Notes": "N",
    "Research Paper": "RP",
    "Project": "P",
}


# ============================================================
# TEMPLATE CHOOSER
# ============================================================

class TemplateChooser(tk.Toplevel):

    def __init__(self, parent, callback):
        super().__init__(parent)

        self.parent = parent
        self.callback = callback
        self.selected = "Blank Document"
        self.cards = {}

        self.title("New Document")
        self.geometry("820x600")
        self.minsize(720, 520)

        self.configure(bg="#f1f3f4")
        self.transient(parent)
        self.grab_set()

        # ----------------------------------------------------
        # Header
        # ----------------------------------------------------

        header = tk.Frame(
            self,
            bg="white",
            height=95
        )
        header.pack(fill="x")
        header.pack_propagate(False)

        tk.Label(
            header,
            text="New Document",
            font=("Segoe UI", 24, "bold"),
            bg="white",
            fg="#202124"
        ).pack(
            anchor="w",
            padx=28,
            pady=(17, 0)
        )

        tk.Label(
            header,
            text="Choose a template to start your document",
            font=("Segoe UI", 10),
            bg="white",
            fg="#5f6368"
        ).pack(
            anchor="w",
            padx=30
        )

        # ----------------------------------------------------
        # Template area
        # ----------------------------------------------------

        area = tk.Frame(
            self,
            bg="#f1f3f4"
        )
        area.pack(
            fill="both",
            expand=True,
            padx=22,
            pady=18
        )

        columns = 4

        for index, name in enumerate(TEMPLATES):

            row = index // columns
            column = index % columns

            card = tk.Frame(
                area,
                bg="white",
                highlightbackground="#dadce0",
                highlightthickness=1,
                cursor="hand2"
            )

            card.grid(
                row=row,
                column=column,
                padx=7,
                pady=7,
                sticky="nsew"
            )

            area.grid_columnconfigure(
                column,
                weight=1
            )

            area.grid_rowconfigure(
                row,
                weight=1
            )

            icon = tk.Label(
                card,
                text=TEMPLATE_ICONS[name],
                font=("Segoe UI", 25, "bold"),
                bg="white",
                fg="#3c4043"
            )

            icon.pack(
                pady=(18, 7)
            )

            label = tk.Label(
                card,
                text=name,
                font=("Segoe UI", 10, "bold"),
                bg="white",
                fg="#202124",
                wraplength=145
            )

            label.pack(
                padx=5,
                pady=(0, 18)
            )

            self.cards[name] = (
                card,
                icon,
                label
            )

            # IMPORTANT:
            # Use the current template name directly.
            # This fixes the old "Project always selected" bug.

            card.bind(
                "<Button-1>",
                lambda event, n=name:
                self.select_template(n)
            )

            icon.bind(
                "<Button-1>",
                lambda event, n=name:
                self.select_template(n)
            )

            label.bind(
                "<Button-1>",
                lambda event, n=name:
                self.select_template(n)
            )

        self.select_template("Blank Document")

        # ----------------------------------------------------
        # Bottom buttons
        # ----------------------------------------------------

        bottom = tk.Frame(
            self,
            bg="white",
            height=65
        )

        bottom.pack(
            fill="x",
            side="bottom"
        )

        bottom.pack_propagate(False)

        tk.Button(
            bottom,
            text="Open File",
            command=self.open,
            font=("Segoe UI", 10),
            relief="flat",
            bg="white",
            fg="#3c4043",
            padx=6,
            pady=7,
            cursor="hand2"
        ).pack(
            side="left"
        )

        tk.Button(
            bottom,
            text="Cancel",
            command=self.cancel,
            font=("Segoe UI", 10),
            relief="flat",
            bg="white",
            fg="#3c4043",
            padx=18,
            pady=7,
            cursor="hand2"
        ).pack(
            side="right",
            padx=(5, 22),
            pady=13
        )

        tk.Button(
            bottom,
            text="Create",
            command=self.create,
            font=("Segoe UI", 10, "bold"),
            relief="flat",
            bg="#1a73e8",
            fg="white",
            padx=22,
            pady=7,
            cursor="hand2"
        ).pack(
            side="right",
            pady=13
        )

        self.protocol(
            "WM_DELETE_WINDOW",
            self.cancel
        )

    # --------------------------------------------------------

    def select_template(self, name):

        self.selected = name

        for template, widgets in self.cards.items():

            card, icon, label = widgets

            if template == name:

                card.configure(
                    bg="#e8f0fe",
                    highlightbackground="#1a73e8"
                )

                icon.configure(
                    bg="#e8f0fe",
                    fg="#174ea6"
                )

                label.configure(
                    bg="#e8f0fe",
                    fg="#174ea6"
                )

            else:

                card.configure(
                    bg="white",
                    highlightbackground="#dadce0"
                )

                icon.configure(
                    bg="white",
                    fg="#3c4043"
                )

                label.configure(
                    bg="white",
                    fg="#202124"
                )

    # --------------------------------------------------------

    def create(self):

        name = self.selected
        data = TEMPLATES[name]

        self.grab_release()
        self.destroy()

        self.callback(
            name,
            data["title"],
            data["body"]
        )

    # --------------------------------------------------------

    def cancel(self):

        self.grab_release()
        self.destroy()

    def open(self):
        filedialog.askopenfilename(
            title="Open Document",
        initialdir="C:/WILLE/Documents",
        filetypes=[
            ("Luminia Word Documents", "*.lwd"),
            ("Text Files", "*.txt"),
            ("Rich Text Files", "*.rtf"),
            ("All Files", "*.*")
        ],
        defaultextension=".lwd",
        parent=self
        )


# ============================================================
# LUMINIA WORD
# ============================================================

class LuminiaWord:

    # A4 at approximately 96 DPI
    PAGE_W = 794
    PAGE_H = 1123

    # Normal Word-like margins
    MARGIN_X = 72
    MARGIN_Y = 72
    PAGE_BREAK_TOKEN = "──────── PAGE BREAK ────────"

    def __init__(self, root):

        self.root = root
        self.dark_mode=False

        self.root.title(
            f"{APP_NAME} — {VERSION}"
        )

        self.root.geometry(
            "1200x800"
        )

        self.root.minsize(
            900,
            650
        )

        self.root.configure(
            bg="#e9eaec"
        )

        # ----------------------------------------------------
        # Document state
        # ----------------------------------------------------

        self.text = None
        self.page_frame = None
        self.page_window = None

        self.current_file = None
        self.current_template = "Blank Document"

        self.modified = False

        self.zoom = 1.0

        self.page_count = 1

        self.font_family = "Arial"
        self.font_size = 11

        self.text_color = "#202124"
        self.highlight_color = "#fff2cc"

        self.last_find = ""

        self.images = []
        self.charts = []
        self.hyperlinks = []
        self.tables = []

        self.SYMBOL_GROUPS = {
                    "Arrows & Pointers": (
                        "← ↑ → ↓ ↔ ↕ ↖ ↗ ↘ ↙ ↚ ↛ ↜ ↝ ↞ ↟ "
                        "↠ ↡ ↢ ↣ ↤ ↥ ↦ ↧ ↨ ↩ ↪ ↫ ↬ ↭ ↮ ↯ "
                        "↰ ↱ ↲ ↳ ↴ ↵ ↶ ↷ ↸ ↹ ↺ ↻ ↼ ↽ ↾ ↿ "
                        "⇀ ⇁"
                    ),

                    "More Arrows": (
                        "⇂ ⇃ ⇄ ⇅ ⇆ ⇇ ⇈ ⇉ ⇊ ⇋ ⇌ ⇍ ⇎ ⇏ "
                        "⇐ ⇑ ⇒ ⇓ ⇔ ⇕ ⇖ ⇗ ⇘ ⇙ ⇚ ⇛ ⇜ ⇝ "
                        "⇞ ⇟ ⇠ ⇡ ⇢ ⇣ ⇤ ⇥ ⇦ ⇧ ⇨ ⇩ ⇪ "
                        "➔ ➙ ➛ ➜ ➝ ➞ ➟ ➠ ➡"
                    ),

                    "Math & Logic": (
                        "± × ÷ √ ∛ ∜ ∞ ≈ ≠ ≡ ≤ ≥ ≪ ≫ "
                        "∝ ∠ ∡ ∢ ⊥ ∥ ∦ ∧ ∨ ∩ ∪ ∫ ∬ ∭ "
                        "∮ ∴ ∵ ∶ ∷ ∼ ∽ ≃ ≅ ≇ ≉ ≊ "
                        "≲ ≳ ⊂ ⊃ ⊄ ⊅ ⊆ ⊇ ⊕ ⊗ ⊙"
                    ),

                    "Algebra & Calculus": (
                        "∀ ∁ ∂ ∃ ∄ ∅ ∆ ∇ ∈ ∉ ∊ ∋ ∌ "
                        "∍ ∎ ∏ ∐ ∑ − ∓ ∔ ∕ ∖ ∗ ∘ ∙ "
                        "∟ ∣ ∤ ∯ ∰ ∱ ∲ ∳ ⊕ ⊖ ⊗ ⊘ "
                        "⊙ ⊚ ⊛ ⊜ ⊝ ⊞ ⊟ ⊠ ⊡ ⊢ ⊣ ⊤"
                    ),

                    "Fractions & Roman": (
                        "¼ ½ ¾ ⅐ ⅑ ⅒ ⅓ ⅔ ⅕ ⅖ ⅗ "
                        "⅘ ⅙ ⅚ ⅛ ⅜ ⅝ ⅞ ⅟ "
                        "Ⅰ Ⅱ Ⅲ Ⅳ Ⅴ Ⅵ Ⅶ Ⅷ Ⅸ Ⅹ "
                        "Ⅺ Ⅻ Ⅼ Ⅽ Ⅾ Ⅿ "
                        "ⅰ ⅱ ⅲ ⅳ ⅴ ⅵ ⅶ ⅷ ⅸ ⅹ"
                    ),

                    "Stars & Sparkles": (
                        "★ ☆ ✦ ✧ ✩ ✪ ✫ ✬ ✭ ✮ ✯ ✰ "
                        "✱ ✲ ✳ ✴ ✵ ✶ ✷ ✸ ✹ ✺ ✻ ✼ "
                        "✽ ✾ ✿ ❀ ❁ ❂ ❃ ❄ ❅ ❆ ❇ "
                        "❈ ❉ ❊ ❋ ☀ ☼ ☽ ☾ ☄ ⍟ ⍣ ⭒"
                    ),

                    "Shapes": (
                        "■ □ ▢ ▣ ▤ ▥ ▦ ▧ ▨ ▩ ▪ ▫ "
                        "▬ ▭ ▮ ▯ ▰ ▱ ▲ △ ▴ ▵ ▶ ▷ "
                        "▸ ▹ ► ▻ ▼ ▽ ▾ ▿ ◀ ◁ ◂ ◃ "
                        "◄ ◅ ◆ ◇ ◈ ◉ ◊ ○ ◌ ◍ ◎ ●"
                    ),

                    "More Geometry": (
                        "◒ ◓ ◔ ◕ ◖ ◗ ◘ ◙ ◚ ◛ ◜ ◝ "
                        "◞ ◟ ◠ ◡ ◢ ◣ ◤ ◥ ◦ ◧ ◨ ◩ "
                        "◪ ◫ ◬ ◭ ◮ ◯ ◰ ◱ ◲ ◳ ◴ ◵ "
                        "◶ ◷ ◸ ◹ ◺ ◻ ◼ ◽ ◾ ◿ ▀ ▄ █ ▌"
                    ),

                    "Currency & Legal": (
                        "¢ £ ¤ ¥ ₣ ₤ ₧ ₪ ₫ € ₭ ₮ ₯ ₰ "
                        "₱ ₲ ₳ ₴ ₵ ₶ ₷ ₸ ₹ ₺ ₻ ₼ ₽ ₾ ₿ "
                        "© ® ™ ℠ ℗ § ¶ † ‡ • ‣ ⁃ ⁌ ⁍ "
                        "※ ‼ ⁇ ⁈ ⁉ № ℮ Ω"
                    ),

                    "Music & Misc": (
                        "♩ ♪ ♫ ♬ ♭ ♮ ♯ ♔ ♕ ♖ ♗ ♘ ♙ "
                        "♚ ♛ ♜ ♝ ♞ ♟ ♠ ♡ ♢ ♣ ♤ ♥ "
                        "♦ ♧ ⚀ ⚁ ⚂ ⚃ ⚄ ⚅ ☀ ☁ ☂ ☃ "
                        "☄ ☎ ☏ ☑ ☒ ☓ ☔ ☕ ☘ ☙ ☚ ☛ ☜ ☝"
                    )
                }

        self.CONSTANT_GROUPS = {
    "Mathematics": [
        ("Pi", "π", "3.14159265358979", ""),
        ("Tau (2π)", "τ", "6.28318530717959", ""),
        ("Euler's number", "e", "2.71828182845905", ""),
        ("Golden ratio", "φ", "1.61803398874989", ""),
        ("Square root of 2", "√2", "1.41421356237310", ""),
        ("Square root of 3", "√3", "1.73205080756888", ""),
        ("Natural log of 2", "ln 2", "0.693147180559945", ""),
        ("Natural log of 10", "ln 10", "2.30258509299405", ""),
        ("Euler–Mascheroni", "γ", "0.577215664901533", ""),
        ("Catalan's constant", "G", "0.915965594177219", ""),
        ("Apéry's constant", "ζ(3)", "1.20205690315959", ""),
        ("Feigenbaum δ", "δ", "4.66920160910299", ""),
        ("Feigenbaum α", "α", "2.50290787509589", ""),
    ],
    "Physics": [
        ("Speed of light", "c", "299792458", "m/s"),
        ("Planck constant", "h", "6.62607015e-34", "J·s"),
        ("Reduced Planck constant", "ħ", "1.054571817e-34", "J·s"),
        ("Gravitational constant", "G", "6.67430e-11", "m³/(kg·s²)"),
        ("Standard gravity", "g", "9.80665", "m/s²"),
        ("Boltzmann constant", "k_B", "1.380649e-23", "J/K"),
        ("Stefan–Boltzmann constant", "σ", "5.670374419e-8", "W/(m²·K⁴)"),
        ("Elementary charge", "e", "1.602176634e-19", "C"),
        ("Vacuum permittivity", "ε₀", "8.8541878128e-12", "F/m"),
        ("Vacuum permeability", "μ₀", "1.25663706212e-6", "N/A²"),
        ("Fine-structure constant", "α", "7.2973525693e-3", ""),
        ("Electron mass", "mₑ", "9.1093837015e-31", "kg"),
        ("Proton mass", "mₚ", "1.67262192369e-27", "kg"),
        ("Neutron mass", "mₙ", "1.67492749804e-27", "kg"),
        ("Atomic mass unit", "u", "1.66053906660e-27", "kg"),
        ("Bohr radius", "a₀", "5.29177210903e-11", "m"),
        ("Rydberg constant", "R∞", "10973731.568160", "1/m"),
    ],
    "Chemistry": [
        ("Avogadro constant", "N_A", "6.02214076e23", "1/mol"),
        ("Gas constant", "R", "8.314462618", "J/(mol·K)"),
        ("Faraday constant", "F", "96485.33212", "C/mol"),
        ("Molar volume (273.15 K, 101325 Pa)", "Vₘ", "22.41396954", "L/mol"),
        ("Standard atmosphere", "atm", "101325", "Pa"),
        ("Zero Celsius", "0 °C", "273.15", "K"),
    ],
    "Astronomy": [
        ("Astronomical unit", "AU", "1.495978707e11", "m"),
        ("Light-year", "ly", "9.4607304725808e15", "m"),
        ("Parsec", "pc", "3.0856775814913673e16", "m"),
        ("Solar mass", "M☉", "1.98847e30", "kg"),
        ("Solar radius", "R☉", "6.957e8", "m"),
        ("Earth mass", "M⊕", "5.9722e24", "kg"),
        ("Earth mean radius", "R⊕", "6.3710088e6", "m"),
    ],
}

        # ----------------------------------------------------
        # Build interface
        # ----------------------------------------------------

        self.setup_fonts()
        self.build_ui()
        self.bind_shortcuts()

        # Open template chooser
        self.root.after(
            150,
            self.new_document
        )

        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    # ========================================================
    # FONT SETUP
    # ========================================================

    def setup_fonts(self):

        families = set(
            tkfont.families(self.root)
        )

        for preferred in (
            "Aptos",
            "Arial",
            "Segoe UI",
            "Calibri"
        ):

            if preferred in families:

                self.font_family = preferred
                break

    # ========================================================
    # UI
    # ========================================================

    def build_ui(self):

        self.build_titlebar()
        self.build_ribbon()
        self.build_tabs()
        self.build_workspace()
        self.build_statusbar()

    # ========================================================
    # TITLE BAR
    # ========================================================

    def build_titlebar(self):

        bar = tk.Frame(
            self.root,
            bg="white",
            height=48
        )

        bar.pack(
            fill="x"
        )

        bar.pack_propagate(False)

        tk.Label(
            bar,
            text="S",
            font=("Segoe UI", 18, "bold"),
            bg="white",
            fg="#1a73e8"
        ).pack(
            side="left",
            padx=(16, 8)
        )

        self.file_label = tk.Label(
            bar,
            text="  •  New Document",
            font=("Segoe UI", 10),
            bg="white",
            fg="#5f6368"
        )

        self.file_label.pack(
            side="left"
        )

        # Right buttons

        tk.Button(
            bar,
            text="Save",
            command=self.save_document,
            relief="flat",
            bg="white",
            fg="#1a73e8",
            font=("Segoe UI", 9, "bold"),
            cursor="hand2"
        ).pack(
            side="right",
            padx=8
        )

        tk.Button(
            bar,
            text="Open",
            command=self.open_document,
            relief="flat",
            bg="white",
            fg="#3c4043",
            font=("Segoe UI", 9),
            cursor="hand2"
        ).pack(
            side="right",
            padx=4
        )

        tk.Button(
            bar,
            text="New",
            command=self.new_document,
            relief="flat",
            bg="white",
            fg="#3c4043",
            font=("Segoe UI", 9),
            cursor="hand2"
        ).pack(
            side="right",
            padx=4
        )

    # ========================================================
    # TABS
    # ========================================================

    def build_tabs(self):

        self.tabbar = tk.Frame(
            self.root,
            bg="white",
            height=38
        )

        self.tabbar.pack(
            fill="x"
        )

        self.tabbar.pack_propagate(False)

        self.tabs = {}

        for name in (
            "File",
            "Home",
            "Insert",
            "Layout",
            "View"
        ):

            button = tk.Button(
                self.tabbar,
                text=name,
                command=lambda n=name:
                self.select_tab(n),
                relief="flat",
                bd=0,
                bg="white",
                fg="#3c4043",
                font=("Segoe UI", 10),
                padx=18,
                cursor="hand2"
            )

            button.pack(
                side="left",
                fill="y"
            )

            self.tabs[name] = button

        self.select_tab("Home")

    # ========================================================
    # RIBBON
    # ========================================================

    def build_ribbon(self):

        self.ribbon = tk.Frame(
            self.root,
            bg="white",
            height=105,
            highlightbackground="#dadce0",
            highlightthickness=1
        )

        self.ribbon.pack(
            fill="x"
        )

        self.ribbon.pack_propagate(False)

        self.ribbon_pages = {}

        self.build_home_ribbon()
        self.build_insert_ribbon()
        self.build_layout_ribbon()
        self.build_view_ribbon()
        self.build_file_ribbon()

    # --------------------------------------------------------

    def clear_ribbon_page(self):

        for widget in self.ribbon.winfo_children():

            widget.pack_forget()

    # --------------------------------------------------------

    def select_tab(self, name):

        self.clear_ribbon_page()

        self.ribbon_pages[name].pack(
            fill="both",
            expand=True
        )

        for tab_name, button in self.tabs.items():

            if tab_name == name:

                button.configure(
                    fg="#1a73e8",
                    font=("Segoe UI", 10, "bold")
                )

            else:

                button.configure(
                    fg="#3c4043",
                    font=("Segoe UI", 10)
                )

    # --------------------------------------------------------

    def ribbon_group(self, parent, title):

        group = tk.Frame(
            parent,
            bg="white"
        )

        group.pack(
            side="left",
            fill="y",
            padx=9,
            pady=7
        )

        tk.Label(
            group,
            text=title,
            font=("Segoe UI", 8),
            bg="white",
            fg="#80868b"
        ).pack(
            side="bottom",
            pady=(3, 0)
        )

        return group

    # --------------------------------------------------------

    def ribbon_button(
        self,
        parent,
        text,
        command,
        width=8
    ):

        return tk.Button(
            parent,
            text=text,
            command=command,
            width=width,
            relief="flat",
            bg="white",
            activebackground="#e8f0fe",
            fg="#3c4043",
            font=("Segoe UI", 9),
            cursor="hand2"
        )

    # ========================================================
    # HOME RIBBON
    # ========================================================

    def build_home_ribbon(self):
        # 1. Setup the main page container frame
        page = tk.Frame(
            self.ribbon,
            bg="white"
        )
        self.ribbon_pages["Home"] = page

        # 2. Create a Canvas for horizontal scrolling
        # Adjust height matching your layout (e.g., around 80-100 depending on button sizes)
        canvas = tk.Canvas(page, bg="white", highlightthickness=0, height=95)
        canvas.pack(side="top", fill="x", expand=True)

        # 3. Create a clean horizontal TTK scrollbar at the very bottom of the ribbon
        h_scrollbar = ttk.Scrollbar(page, orient="horizontal", command=canvas.xview)
        h_scrollbar.pack(side="bottom", fill="x")
        canvas.config(xscrollcommand=h_scrollbar.set)

        # 4. Create the actual container frame inside the canvas
        # All your ribbon groups will pack inside this frame
        scroll_content = tk.Frame(canvas, bg="white")
        canvas_frame = canvas.create_window((0, 0), window=scroll_content, anchor="nw")

        # 5. Automatically adjust scrollable dimensions as widgets populate
        def update_scroll_region(event):
            canvas.config(scrollregion=canvas.bbox("all"))
        scroll_content.bind("<Configure>", update_scroll_region)

        # ----------------------------------------------------
        # CONTENT POPULATION (Your original code targets 'scroll_content')
        # ----------------------------------------------------

        # Clipboard
        group = self.ribbon_group(scroll_content, "Clipboard")
        self.ribbon_button(group, "Cut", self.cut).pack(side="left", padx=2, pady=12)
        self.ribbon_button(group, "Copy", self.copy).pack(side="left", padx=2, pady=12)
        self.ribbon_button(group, "Paste", self.paste).pack(side="left", padx=2, pady=12)

        # History
        group = self.ribbon_group(scroll_content, "History")
        self.ribbon_button(group, "Undo", self.undo).pack(side="left", padx=2, pady=12)
        self.ribbon_button(group, "Redo", self.redo).pack(side="left", padx=2, pady=12)

        # Font
        group = self.ribbon_group(scroll_content, "Font")
        
        self.font_box = ttk.Combobox(
            group,
            values=sorted(tkfont.families(self.root)),
            width=15,
            state="readonly"
        )
        self.font_box.set(self.font_family)
        self.font_box.pack(side="left", padx=3, pady=9)
        self.font_box.bind("<<ComboboxSelected>>", self.change_font)

        self.size_box = ttk.Combobox(
            group,
            values=[str(x) for x in (8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 72)],
            width=4,
            state="readonly"
        )
        self.size_box.set(str(self.font_size))
        self.size_box.pack(side="left", padx=3, pady=9)
        self.size_box.bind("<<ComboboxSelected>>", self.change_size)

        for name, command in (("B", self.bold), ("I", self.italic), ("U̲", self.underline), ("S̶", self.strikethrough), ("O̅", self.toggle_overline), ("E", self.emphasis), ("^", self.superscript), ("⌄", self.subscript)):
            self.ribbon_button(group, name, command, width=3).pack(side="left", padx=1, pady=12)

        self.ribbon_button(group, "Text", self.choose_text_color, width=5).pack(side="left", padx=2, pady=12)
        self.ribbon_button(group, "Highlight", self.choose_highlight, width=8).pack(side="left", padx=2, pady=12)

        # Paragraph
        group = self.ribbon_group(scroll_content, "Paragraph")
        for name, command in (
            ("Left", lambda: self.align("left")),
            ("Center", lambda: self.align("center")),
            ("Right", lambda: self.align("right")),
            ("Justify", lambda: self.align("justify")),
            ("Bullets", self.bullet_list),
            ("Numbers", self.number_list)
        ):
            self.ribbon_button(group, name, command, width=8).pack(side="left", padx=2, pady=12)

        # Editing
        group = self.ribbon_group(scroll_content, "Editing")
        self.ribbon_button(group, "Find", self.find_text).pack(side="left", padx=2, pady=12)
        self.ribbon_button(group, "Replace", self.replace_text).pack(side="left", padx=2, pady=12)


    # ========================================================
    # INSERT RIBBON
    # ========================================================

    def build_insert_ribbon(self):

        page = tk.Frame(self.ribbon, bg="white")
        self.ribbon_pages["Insert"] = page

        canvas = tk.Canvas(page, bg="white", highlightthickness=0, height=95)
        canvas.pack(side="top", fill="x", expand=True)

        h_scrollbar = ttk.Scrollbar(page, orient="horizontal", command=canvas.xview)
        h_scrollbar.pack(side="bottom", fill="x")
        canvas.config(xscrollcommand=h_scrollbar.set)

        scroll_content = tk.Frame(canvas, bg="white")
        canvas.create_window((0, 0), window=scroll_content, anchor="nw")

        def update_scroll_region(event):
            canvas.config(scrollregion=canvas.bbox("all"))
        scroll_content.bind("<Configure>", update_scroll_region)

        # ---------------- Pages ----------------
        group = self.ribbon_group(scroll_content, "Pages")
        self.ribbon_button(group, "Page Break", self.page_break, width=10
                           ).pack(side="left", padx=2, pady=12)

        # ---------------- Items ----------------
        group = self.ribbon_group(scroll_content, "Items")
        for text, command, width in (
            ("Date", self.insert_date, 8),
            ("Image", self.insert_image, 8),
            ("Online Pictures", self.online_pictures_window, 8),
            ("3D Model", self.insert_3d_model, 8),
            ("Table", self.insert_table, 8),
            ("Page Number", self.insert_page_number, 11),
            ("Link", self.insert_hyperlink, 8),
        ):
            self.ribbon_button(group, text, command, width=width
                               ).pack(side="left", padx=2, pady=12)

        # ---------------- Charts (2 x 4 grid) ----------------
        chart_group = self.ribbon_group(scroll_content, "Charts")
        chart_grid = tk.Frame(chart_group, bg="white")
        chart_grid.pack(side="top")

        chart_buttons = (
            ("Pie", "pie"), ("Bar V", "vertical"),
            ("Bar H", "horizontal"), ("Histogram", "histogram"),
            ("Line", "line"), ("Scatter", "scatter"),
            ("Stem", "stem"), ("Error Bar", "errorbar"),
        )
        for i, (text, kind) in enumerate(chart_buttons):
            self.ribbon_button(
                chart_grid, text,
                lambda k=kind: self.insert_chart(k),
                width=9
            ).grid(row=i // 4, column=i % 4, padx=2, pady=2)

        # ---------------- Additional ----------------
        group = self.ribbon_group(scroll_content, "Additional")
        self.ribbon_button(group, "Symbols", lambda: self.open_picker(), width=6
                           ).pack(side="left", padx=2, pady=12)

        self.ribbon_button(group, "Constants", self.open_constants_browser, width=9
                           ).pack(side="left", padx=2, pady=12)
    # ========================================================
    # LAYOUT RIBBON
    # ========================================================

    def build_layout_ribbon(self):

        page = tk.Frame(
            self.ribbon,
            bg="white"
        )

        self.ribbon_pages["Layout"] = page

        group = self.ribbon_group(
            page,
            "Page"
        )

        self.ribbon_button(
            group,
            "A4",
            self.set_a4,
            width=7
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "Portrait",
            self.set_portrait,
            width=9
        ).pack(
            side="left",
            padx=2,
            pady=12
        )
        
        self.ribbon_button(
                    group,
                    "Landscape",
                    self.set_landscape,
                    width=9
                ).pack(
                    side="left",
                    padx=2,
                    pady=12
                )

        group = self.ribbon_group(
            page,
            "Margins"
        )

        self.ribbon_button(
            group,
            "Normal",
            self.normal_margins,
            width=8
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        group = self.ribbon_group(
            page,
            "Paragraph"
        )

        self.ribbon_button(
            group,
            "Indent +",
            lambda: self.change_indent(20),
            width=9
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "Indent -",
            lambda: self.change_indent(-20),
            width=9
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

    # ========================================================
    # VIEW RIBBON
    # ========================================================

    def build_view_ribbon(self):

        page = tk.Frame(
            self.ribbon,
            bg="white"
        )

        self.ribbon_pages["View"] = page

        group = self.ribbon_group(
            page,
            "Zoom"
        )

        self.ribbon_button(
            group,
            "−",
            lambda: self.set_zoom(
                self.zoom - 0.1
            ),
            width=4
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "100%",
            lambda: self.set_zoom(1.0),
            width=7
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "+",
            lambda: self.set_zoom(
                self.zoom + 0.1
            ),
            width=4
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        group = self.ribbon_group(
            page,
            "View"
        )

        self.ribbon_button(
            group,
            "Fit Page",
            self.fit_page,
            width=9
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "Fit Width",
            self.fit_width,
            width=9
        ).pack(
            side="left",
            padx=2,
            pady=12
        )
        
        self.dark_button= self.ribbon_button(
                    group,
                    "Dark Mode",
                    self.toggle_dark_mode,
                    width=9
                )

        self.dark_button.pack(
                    side="left",
                    padx=2,
                    pady=12
                )

    # ========================================================
    # FILE RIBBON
    # ========================================================

    def build_file_ribbon(self):

        page = tk.Frame(
            self.ribbon,
            bg="white"
        )

        self.ribbon_pages["File"] = page

        group = self.ribbon_group(
            page,
            "Document"
        )

        self.ribbon_button(
            group,
            "New",
            self.new_document
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "Open",
            self.open_document
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "Save",
            self.save_document
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "Save As",
            self.save_as
        ).pack(
            side="left",
            padx=2,
            pady=12
        )
        
        self.ribbon_button(
                            group,
                            "Print",
                            self.print_document
                        ).pack(
                            side="left",
                            padx=2,
                            pady=12
                        )
                        
        self.ribbon_button(
                            group,
                            "Print Preview",
                            self.print_preview
                        ).pack(
                            side="left",
                            padx=2,
                            pady=12
                        )

        self.ribbon_button(
            group,
            "Merge",
            self.pick_and_merge
        ).pack(
            side="left"
        )
        
        group2 = self.ribbon_group(
            page,
            "Export"
        )

        self.ribbon_button(
            group2,
            "DOCX",
            self.export_docx,
            width=11
        ).pack(
            side="left",
            padx=2,
            pady=12
        )
        
        self.ribbon_button(
                    group2,
                    "PDF",
                    self.export_pdf
                ).pack(
                    side="left",
                    padx=2,
                    pady=12
                )
                
        self.ribbon_button(
                            group2,
                            "ODT",
                            self.export_odt
                        ).pack(
                            side="left",
                            padx=2,
                            pady=12
                        )
                        
        self.ribbon_button(
                            group2,
                            "RTF",
                            self.export_rtf
                        ).pack(
                            side="left",
                            padx=2,
                            pady=12
                        )
                

    # ========================================================
    # WORKSPACE
    # ========================================================

    def build_workspace(self):

        self.workspace = tk.Frame(
            self.root,
            bg="#e9eaec"
        )

        self.workspace.pack(
            fill="both",
            expand=True
        )

        self.canvas = tk.Canvas(
            self.workspace,
            bg="#e9eaec",
            highlightthickness=0,
            bd=0
        )

        self.vscroll = ttk.Scrollbar(
            self.workspace,
            orient="vertical",
            command=self.canvas.yview
        )

        self.hscroll = ttk.Scrollbar(
            self.workspace,
            orient="horizontal",
            command=self.canvas.xview
        )

        self.canvas.configure(
            yscrollcommand=self.vscroll.set,
            xscrollcommand=self.hscroll.set
        )

        self.vscroll.pack(
            side="right",
            fill="y"
        )

        self.hscroll.pack(
            side="bottom",
            fill="x"
        )

        self.canvas.pack(
            side="left",
            fill="both",
            expand=True
        )

        self.canvas.bind(
            "<Configure>",
            self.center_page
        )

    # ========================================================
    # STATUS BAR
    # ========================================================

    def build_statusbar(self):

        self.statusbar = tk.Frame(
            self.root,
            bg="white",
            height=27
        )

        self.statusbar.pack(
            fill="x",
            side="bottom"
        )

        self.statusbar.pack_propagate(False)

        self.page_status = tk.Label(
            self.statusbar,
            text="Page 1 of 1",
            bg="white",
            fg="#5f6368",
            font=("Segoe UI", 8)
        )

        self.page_status.pack(
            side="left",
            padx=12
        )

        self.word_status = tk.Label(
            self.statusbar,
            text="0 words",
            bg="white",
            fg="#5f6368",
            font=("Segoe UI", 8)
        )

        self.word_status.pack(
            side="left",
            padx=20
        )

        self.zoom_status = tk.Label(
            self.statusbar,
            text="100%",
            bg="white",
            fg="#5f6368",
            font=("Segoe UI", 8)
        )

        self.zoom_status.pack(
            side="right",
            padx=12
        )

    # ========================================================
    # PAGE CREATION
    # ========================================================

    def create_page(self, title="", body=""):

        self.canvas.delete("all")

        self.page_frame = None
        self.page_window = None
        self.text = None

        self.page_count = 1

        scale = self.zoom

        page_w = int(
            self.PAGE_W * scale
        )

        page_h = int(
            self.PAGE_H * scale
        )

        # ----------------------------------------------------
        # Large virtual workspace
        # ----------------------------------------------------

        workspace_w = max(
            self.canvas.winfo_width(),
            page_w + 160
        )

        workspace_h = max(
            self.canvas.winfo_height(),
            page_h + 120
        )

        # ----------------------------------------------------
        # Calculate page position
        # ----------------------------------------------------

        page_x = max(
            60,
            (workspace_w - page_w) // 2
        )

        page_y = 35

        # ----------------------------------------------------
        # Shadow
        # ----------------------------------------------------

        self.canvas.create_rectangle(
            page_x + 6,
            page_y + 6,
            page_x + page_w + 6,
            page_y + page_h + 6,
            fill="#c4c5c7",
            outline="",
            tags="shadow"
        )

        # ----------------------------------------------------
        # White page
        # ----------------------------------------------------

        self.canvas.create_rectangle(
            page_x,
            page_y,
            page_x + page_w,
            page_y + page_h,
            fill="white",
            outline="#d4d4d4",
            width=1,
            tags="page"
        )

        # ----------------------------------------------------
        # Inner document area
        # ----------------------------------------------------

        inner_w = int(
            (
                self.PAGE_W
                - self.MARGIN_X * 2
            ) * scale
        )

        inner_h = int(
            (
                self.PAGE_H
                - self.MARGIN_Y * 2
            ) * scale
        )

        self.page_frame = tk.Frame(
            self.canvas,
            bg="white",
            width=inner_w,
            height=inner_h
        )

        self.page_frame.pack_propagate(
            False
        )

        # ----------------------------------------------------
        # Put the document frame INSIDE the page.
        #
        # This is the important layout fix.
        # The text box no longer becomes the whole white page.
        # ----------------------------------------------------

        self.page_window = self.canvas.create_window(
            page_x + int(
                self.MARGIN_X * scale
            ),
            page_y + int(
                self.MARGIN_Y * scale
            ),
            anchor="nw",
            window=self.page_frame,
            width=inner_w,
            height=inner_h
        )

        # ----------------------------------------------------
        # Text editor
        # ----------------------------------------------------

        actual_size = max(
            6,
            int(
                self.font_size * scale
            )
        )

        self.text = tk.Text(
            self.page_frame,
            wrap="word",
            undo=True,
            maxundo=-1,
            bg="white",
            fg=self.text_color,
            insertbackground="#202124",
            selectbackground="#cfe2ff",
            selectforeground="#202124",
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=(
                self.font_family,
                actual_size
            ),
            padx=2,
            pady=2,
            spacing1=0,
            spacing2=0,
            spacing3=5
        )

        sb = ttk.Scrollbar(self.page_frame, orient="vertical", command=self.text.yview)
        sb.pack(side="right", fill="y")
        self.text.configure(yscrollcommand=sb.set)


        self.text.pack(
            fill="both",
            expand=True
        )

        self.configure_text_tags()

        # ----------------------------------------------------
        # Insert template body
        # ----------------------------------------------------

        if body:
            self.text.insert(
                "1.0",
                body
            )

        self.text.edit_modified(
            False
        )

        # ----------------------------------------------------
        # Events
        # ----------------------------------------------------

        self.text.bind(
            "<<Modified>>",
            self.on_modified
        )

        self.text.bind(
            "<KeyRelease>",
            self.on_key_release
        )

        self.text.bind(
            "<ButtonRelease-1>",
            self.update_status
        )

        # Make sure typing works immediately.
        self.text.focus_set()

        self.canvas.configure(
            scrollregion=(
                0,
                0,
                workspace_w,
                page_y + page_h + 80
            )
        )

        self.center_page()

        if title:

            self.root.title(
                f"{APP_NAME} — {title}"
            )

        else:

            self.root.title(
                f"{APP_NAME} — Blank Document"
            )

        self.retag_page_breaks()
        self.apply_theme()
        self.update_status()

    # ========================================================
    # CENTER PAGE
    # ========================================================

    def center_page(self, event=None):

        if not self.page_window:
            return

        self.canvas.update_idletasks()

        bbox = self.canvas.bbox(
            "page"
        )

        if not bbox:
            return

        left, top, right, bottom = bbox

        page_w = right - left

        canvas_w = self.canvas.winfo_width()

        if canvas_w > page_w + 20:

            new_x = (
                canvas_w - page_w
            ) // 2

            self.canvas.move(
                "page",
                new_x - left,
                0
            )

            # Shadow follows page.
            shadow_bbox = self.canvas.bbox(
                "shadow"
            )

            if shadow_bbox:

                shadow_left = shadow_bbox[0]

                self.canvas.move(
                    "shadow",
                    (
                        new_x + 6
                        - shadow_left
                    ),
                    0
                )

            scale = self.zoom

            page_bbox = self.canvas.bbox(
                "page"
            )

            if page_bbox:

                page_left = page_bbox[0]
                page_top = page_bbox[1]

                self.canvas.coords(
                    self.page_window,
                    page_left
                    + int(
                        self.MARGIN_X
                        * scale
                    ),
                    page_top
                    + int(
                        self.MARGIN_Y
                        * scale
                    )
                )

        self.canvas.configure(
            scrollregion=self.canvas.bbox(
                "all"
            )
        )

    # ========================================================
    # TEXT TAGS
    # ========================================================

    def configure_text_tags(self):

        if self.text is None:
            return

        size = max(
            6,
            int(
                self.font_size
                * self.zoom
            )
        )

        self.text.tag_configure(
            "bold",
            font=(
                self.font_family,
                size,
                "bold"
            )
        )

        self.text.tag_configure(
            "italic",
            font=(
                self.font_family,
                size,
                "italic"
            )
        )

        self.text.tag_configure(
            "underline",
            underline=True
        )

        self.text.tag_configure(
            "strikethrough",
            overstrike=True
        )

        self.text.tag_configure(
        "emphasis",
        borderwidth=2,
        relief="raised"
        )

        self.text.tag_configure(
        "superscript",
        offset=4,
        font=("Arial", 8)
        )

        self.text.tag_configure(
        "subscript",
        offset=-4,
        font=("Arial", 8)
        )

        self.text.tag_configure(
            "align_left",
            justify="left"
        )

        self.text.tag_configure(
            "align_center",
            justify="center"
        )

        self.text.tag_configure(
            "align_right",
            justify="right"
        )

        self.text.tag_configure(
            "align_justify",
            justify="left"
        )

        self.text.tag_configure(
            "highlight",
            background=self.highlight_color
        )

        self.text.tag_configure(
    "page_break_marker",
    foreground="#1a73e8",
    justify="center",
    background="#eef3fc",
    font=(self.font_family, max(8, int(self.font_size * self.zoom) - 1), "bold"),
    spacing1=8, spacing3=8
        )

    # ========================================================
    # DOCUMENT / TEMPLATE
    # ========================================================

    def new_document(self):

        # Do NOT set self.text = None here.
        # That was one of the old problems.

        TemplateChooser(
            self.root,
            self.create_from_template
        )

    # --------------------------------------------------------

    def create_from_template(
        self,
        template_name,
        title,
        body
    ):

        self.current_template = (
            template_name
        )

        self.current_file = None

        self.modified = False

        self.file_label.configure(
            text="  •  New Document"
        )

        self.create_page(
            title,
            body
        )

        self.root.title(
            f"{APP_NAME} — "
            f"{template_name}"
        )

        if self.text:

            self.text.focus_set()

    # --------------------------------------------------------

    def has_editor(self):

        if self.text is None:

            messagebox.showinfo(
                APP_NAME,
                "Please create or open a document first."
            )

            return False

        return True

    # ========================================================
    # MODIFIED STATE
    # ========================================================

    def on_modified(self, event=None):

        if self.text is None:
            return

        try:

            changed = (
                self.text.edit_modified()
            )

        except tk.TclError:

            return

        if changed:

            self.modified = True

            self.text.edit_modified(
                False
            )

            self.update_status()

    # ========================================================
    # SAVE
    # ========================================================

    def save_document(self):

        if not self.has_editor():
            return

        if not self.current_file:
            return self.save_as()

        path = self.current_file
        ext = os.path.splitext(path)[1].lower()

        try:

            if ext == ".txt":

                with open(path, "w", encoding="utf-8") as file:
                    file.write(
                        self.text.get("1.0", "end-1c")
                    )

            elif ext == ".docx":

                self.export_docx(
                    path=path,
                    show_message=False
                )

            elif ext == ".lwd":

                self.save_lwd(path)

            else:

                messagebox.showerror(
                    APP_NAME,
                    "Unsupported save format. Use Export for PDF or ODT."
                )
                return

            self.modified = False

            self.file_label.configure(
                text="  •  " + os.path.basename(path)
            )

            self.root.title(
                f"{APP_NAME} — {os.path.basename(path)}"
            )

        except Exception as error:

            messagebox.showerror(
                APP_NAME,
                "Could not save:\n\n" + str(error)
            )

        self.update_status()

    # ========================================================
    # SAVE AS
    # ========================================================

    def save_as(self):

        if not self.has_editor():
            return

        path = filedialog.asksaveasfilename(
            title="Save Document",
            defaultextension=".lwd",
            filetypes=[
                (
                    "Luminia Word Document",
                    "*.lwd"
                ),
                (
                    "Text File",
                    "*.txt"
                ),
                (
                    "Word Document",
                    "*.docx"
                ),
                (
                    "All Files",
                    "*.*"
                )
            ]
        )

        if not path:
            return

        self.current_file = path

        self.save_document()

    # ========================================================
    # SAVE LWD
    # ========================================================

    def save_lwd(self, path):

        chart_data = []
        for chart in self.charts:
            try:
                index = self.text.count("1.0", chart["mark"], "chars")[0]
                index -= sum(
                    1 for prior in self.charts
                    if prior is not chart
                    and self.text.compare(prior["mark"], "<", chart["mark"])
                )
                chart_data.append({
                    "type": chart["type"], "title": chart["title"],
                    "labels": chart["labels"], "values": chart["values"],
                    "index": max(0, index)
                })
            except (tk.TclError, KeyError, IndexError):
                continue

        link_data = []
        for link in self.hyperlinks:
            try:
                start = self.text.count("1.0", link["start_mark"], "chars")[0]
                end = self.text.count("1.0", link["end_mark"], "chars")[0]
                start -= sum(1 for chart in self.charts if self.text.compare(chart["mark"], "<", link["start_mark"]))
                end -= sum(1 for chart in self.charts if self.text.compare(chart["mark"], "<", link["end_mark"]))
                link_data.append({"url": link["url"], "start": start, "end": end})
            except (tk.TclError, KeyError, IndexError):
                continue

        data = {
            "format": "LWD",
            "version": VERSION,
            "template": self.current_template,
            "text": self.text.get(
                "1.0",
                "end-1c"
            ),
            "font_family": self.font_family,
            "font_size": self.font_size,
            "charts": chart_data,
            "hyperlinks": link_data
        }

        with open(
            path,
            "w",
            encoding="utf-8"
        ) as file:

            json.dump(
                data,
                file,
                ensure_ascii=False,
                indent=2
            )

    # ========================================================
    # OPEN
    # ========================================================

    def open_document(self):

        path = filedialog.askopenfilename(
            title="Open Document",
            filetypes=[
                (
                    "Luminia Word Document",
                    "*.lwd"
                ),
                (
                    "Text File",
                    "*.txt"
                ),
                (
                    "Word Document",
                    "*.docx"
                ),
                (
                    "All Files",
                    "*.*"
                )
            ]
        )

        if not path:
            return

        try:

            ext = os.path.splitext(
                path
            )[1].lower()

            if ext == ".lwd":

                with open(
                    path,
                    "r",
                    encoding="utf-8"
                ) as file:

                    data = json.load(
                        file
                    )

                body = data.get(
                    "text",
                    ""
                )

                self.current_template = (
                    data.get(
                        "template",
                        "Blank Document"
                    )
                )

                self.create_page(
                    os.path.basename(path),
                    body
                )

                self.charts = []
                self.hyperlinks = []
                self._restore_inline_objects(data)

            elif ext == ".txt":

                with open(
                    path,
                    "r",
                    encoding="utf-8"
                ) as file:

                    body = file.read()

                self.current_template = (
                    "Blank Document"
                )

                self.create_page(
                    os.path.basename(path),
                    body
                )

            elif ext == ".docx":

                body = self.read_docx(
                    path
                )

                self.current_template = (
                    "Blank Document"
                )

                self.create_page(
                    os.path.basename(path),
                    body
                )

            else:

                messagebox.showwarning(
                    APP_NAME,
                    "This file type is not supported."
                )

                return

            self.current_file = path

            self.modified = False

            self.file_label.configure(
                text=(
                    "  •  "
                    + os.path.basename(path)
                )
            )

            self.root.title(
                f"{APP_NAME} — "
                f"{os.path.basename(path)}"
            )

        except Exception as error:

            messagebox.showerror(
                APP_NAME,
                "Could not open:\n\n"
                + str(error)
            )

    # ========================================================
    # DOCX READING
    # ========================================================

    def read_docx(self, path):

        try:

            from docx import Document

        except ImportError:

            messagebox.showerror(
                APP_NAME,
                "DOCX support needs python-docx.\n\n"
                "Install it with:\n\n"
                "pip install python-docx"
            )

            return ""

        document = Document(
            path
        )

        paragraphs = []

        for paragraph in document.paragraphs:

            paragraphs.append(
                paragraph.text
            )

        return "\n".join(
            paragraphs
        )

    # ========================================================
    # DOCX EXPORT
    # ========================================================

    def export_docx(
        self,
        path=None,
        show_message=True
    ):

        if not self.has_editor():
            return

        if path is None:

            path = filedialog.asksaveasfilename(
                title="Export Word Document",
                defaultextension=".docx",
                filetypes=[
                    (
                        "Word Document",
                        "*.docx"
                    )
                ]
            )

        if not path:
            return

        try:

            from docx import Document
            from docx.shared import Pt

            document = Document()

            content = self.text.get(
                "1.0",
                "end-1c"
            )

            for line in content.split("\n"):

                paragraph = (
                    document.add_paragraph()
                )

                run = paragraph.add_run(
                    line
                )

                run.font.name = (
                    self.font_family
                )

                run.font.size = Pt(
                    self.font_size
                )

            document.save(
                path
            )

            if self.current_file is None:

                self.current_file = path

                self.file_label.configure(
                    text=(
                        "  •  "
                        + os.path.basename(path)
                    )
                )

            if show_message:

                messagebox.showinfo(
                    APP_NAME,
                    "DOCX exported successfully."
                )

        except ImportError:

            messagebox.showerror(
                APP_NAME,
                "DOCX support needs python-docx.\n\n"
                "Run:\n\n"
                "pip install python-docx"
            )

        except Exception as error:

            messagebox.showerror(
                APP_NAME,
                "Could not export DOCX:\n\n"
                + str(error)
            )

    # ========================================================
    # SELECTION
    # ========================================================

    def get_selection(self):

        if not self.has_editor():
            return None

        try:

            return (
                self.text.index("sel.first"),
                self.text.index("sel.last")
            )

        except tk.TclError:

            return None

    # ========================================================
    # BOLD / ITALIC / UNDERLINE
    # ========================================================

    def toggle_tag(self, tag):

        selection = self.get_selection()

        if not selection:
            return

        start, end = selection

        ranges = self.text.tag_ranges(
            tag
        )

        already_enabled = False

        for index in range(
            0,
            len(ranges),
            2
        ):

            tag_start = str(
                ranges[index]
            )

            tag_end = str(
                ranges[index + 1]
            )

            if (
                self.text.compare(
                    tag_start,
                    "<=",
                    start
                )
                and
                self.text.compare(
                    tag_end,
                    ">=",
                    end
                )
            ):

                already_enabled = True
                break

        if already_enabled:

            self.text.tag_remove(
                tag,
                start,
                end
            )

        else:

            self.text.tag_add(
                tag,
                start,
                end
            )

        self.modified = True

    # --------------------------------------------------------

    def bold(self):

        self.toggle_tag(
            "bold"
        )

    # --------------------------------------------------------

    def italic(self):

        self.toggle_tag(
            "italic"
        )

    # --------------------------------------------------------

    def underline(self):

        self.toggle_tag(
            "underline"
        )

    def strikethrough(self):
        self.toggle_tag(
            "strikethrough"
        )

    def subscript(self):
        self.toggle_tag(
            "subscript"
        )

    def superscript(self):
        self.toggle_tag(
            "superscript"
        )

    def emphasis(self):
        self.toggle_tag(
            "emphasis"
        )

    def toggle_overline(self):
        try:
            start = self.text.index("sel.first")
            end = self.text.index("sel.last")
        except tk.TclError:
            return

        if "overline" in self.text.tag_names(start):
            self.text.tag_remove("overline", start, end)
        else:
            self.text.tag_add("overline", start, end)

        self.schedule_redraw()

    def schedule_redraw(self, _event=None):
        if getattr(self, "_redraw_job", None) is not None:
            self.root.after_cancel(self._redraw_job)

        self._redraw_job = self.root.after_idle(
            self._redraw_overlines
        )

    def _redraw_overlines(self):
        self._redraw_job = None

        for bar in getattr(self, "_bars", ()):
            bar.destroy()

        self._bars = []

        ranges = self.text.tag_ranges("overline")

        for i in range(0, len(ranges), 2):
            cur = self.text.index(ranges[i])
            end = self.text.index(ranges[i + 1])

            while self.text.compare(cur, "<", end):
                line_end = self.text.index(
                    f"{cur} display lineend"
                )

                seg_end = (
                    line_end
                    if self.text.compare(line_end, "<", end)
                    else end
                )

                b_start = self.text.bbox(cur)
                b_end = self.text.bbox(
                    f"{seg_end} - 1c"
                )

                if b_start and b_end:
                    x1, y1, _, _ = b_start
                    x2, _, w2, _ = b_end

                    bar = tk.Frame(
                        self.text,
                        bg=self.text.cget("foreground"),
                        height=1,
                        bd=0
                    )

                    bar.place(
                        x=x1,
                        y=max(0, y1),
                        width=max(1, (x2 + w2) - x1)
                    )

                    self._bars.append(bar)

                if self.text.compare(seg_end, ">=", end):
                    break

                cur = self.text.index(
                    f"{seg_end} + 1c"
                )

    # ========================================================
    # FONT
    # ========================================================

    def change_font(self, event=None):

        if not self.has_editor():
            return

        self.font_family = (
            self.font_box.get()
        )

        selection = self.get_selection()

        if selection:

            start, end = selection

            self.text.tag_add(
                "font_selected",
                start,
                end
            )

            self.text.tag_configure(
                "font_selected",
                font=(
                    self.font_family,
                    int(
                        self.font_size
                        * self.zoom
                    )
                )
            )

        self.modified = True

    # ========================================================

    def change_size(self, event=None):

        if not self.has_editor():
            return

        try:

            self.font_size = int(
                self.size_box.get()
            )

        except ValueError:

            return

        selection = self.get_selection()

        if selection:

            start, end = selection

            self.text.tag_add(
                "size_selected",
                start,
                end
            )

            self.text.tag_configure(
                "size_selected",
                font=(
                    self.font_family,
                    int(
                        self.font_size
                        * self.zoom
                    )
                )
            )

        self.modified = True

    # ========================================================
    # COLORS
    # ========================================================

    def choose_text_color(self):

        if not self.has_editor():
            return

        result = colorchooser.askcolor(
            initialcolor=self.text_color,
            title="Text Color"
        )

        if not result[1]:
            return

        self.text_color = result[1]

        selection = self.get_selection()

        if selection:

            self.text.tag_add(
                "text_color",
                selection[0],
                selection[1]
            )

            self.text.tag_configure(
                "text_color",
                foreground=self.text_color
            )

            self.modified = True

    # --------------------------------------------------------

    def choose_highlight(self):

        if not self.has_editor():
            return

        result = colorchooser.askcolor(
            initialcolor=self.highlight_color,
            title="Highlight Color"
        )

        if not result[1]:
            return

        self.highlight_color = result[1]

        selection = self.get_selection()

        if selection:

            self.text.tag_add(
                "highlight_custom",
                selection[0],
                selection[1]
            )

            self.text.tag_configure(
                "highlight_custom",
                background=self.highlight_color
            )

            self.modified = True

    # ========================================================
    # ALIGNMENT
    # ========================================================

    def align(self, mode):

        selection = self.get_selection()

        if not selection:
            return

        start, end = selection

        tag = (
            "align_"
            + mode
        )

        if mode == "justify":

            value = "left"

        else:

            value = mode

        self.text.tag_add(
            tag,
            start,
            end
        )

        self.text.tag_configure(
            tag,
            justify=value
        )

        self.modified = True
        
    def set_portrait(self):
        if not self.has_editor():
            return

        self.PAGE_W = 595
        self.PAGE_H = 842
        self.create_page(
            title=self.current_template,
            body=self.text.get("1.0", "end-1c")
        )
        
    def set_landscape(self):
        if not self.has_editor():
            return

        self.PAGE_W = 842
        self.PAGE_H = 595
        self.create_page(
            title=self.current_template,
            body=self.text.get("1.0", "end-1c")
        )

    # ========================================================
    # BULLETS
    # ========================================================

    def bullet_list(self):

        if not self.has_editor():
            return

        try:

            start = self.text.index(
                "sel.first linestart"
            )

            end = self.text.index(
                "sel.last lineend"
            )

        except tk.TclError:

            start = self.text.index(
                "insert linestart"
            )

            end = self.text.index(
                "insert lineend"
            )

        content = self.text.get(
            start,
            end
        )

        lines = content.split(
            "\n"
        )

        new_lines = []

        for line in lines:

            if line.startswith(
                "• "
            ):

                new_lines.append(
                    line[2:]
                )

            elif line:

                new_lines.append(
                    "• " + line
                )

            else:

                new_lines.append(
                    "• "
                )

        self.text.delete(
            start,
            end
        )

        self.text.insert(
            start,
            "\n".join(
                new_lines
            )
        )

        self.modified = True

    # ========================================================
    # NUMBERED LIST
    # ========================================================

    def number_list(self):

        if not self.has_editor():
            return

        try:

            start = self.text.index(
                "sel.first linestart"
            )

            end = self.text.index(
                "sel.last lineend"
            )

        except tk.TclError:

            start = self.text.index(
                "insert linestart"
            )

            end = self.text.index(
                "insert lineend"
            )

        content = self.text.get(
            start,
            end
        )

        lines = content.split(
            "\n"
        )

        result = []

        number = 1

        for line in lines:

            if line.strip():

                result.append(
                    f"{number}. {line}"
                )

                number += 1

            else:

                result.append(
                    ""
                )

        self.text.delete(
            start,
            end
        )

        self.text.insert(
            start,
            "\n".join(result)
        )

        self.modified = True

    # ========================================================
    # CLIPBOARD
    # ========================================================

    def cut(self):

        if not self.has_editor():
            return

        try:

            self.text.event_generate(
                "<<Cut>>"
            )

        except tk.TclError:

            pass

    # --------------------------------------------------------

    def copy(self):

        if not self.has_editor():
            return

        try:

            self.text.event_generate(
                "<<Copy>>"
            )

        except tk.TclError:

            pass

    # --------------------------------------------------------

    def paste(self):

        if not self.has_editor():
            return

        try:

            self.text.event_generate(
                "<<Paste>>"
            )

        except tk.TclError:

            pass

    # ========================================================
    # UNDO / REDO
    # ========================================================

    def undo(self):

        if not self.has_editor():
            return

        try:

            self.text.edit_undo()

        except tk.TclError:

            pass

    # --------------------------------------------------------

    def redo(self):

        if not self.has_editor():
            return

        try:

            self.text.edit_redo()

        except tk.TclError:

            pass

    # ========================================================
    # INSERT TEXT
    # ========================================================

    def insert_text(self, value):

        if not self.has_editor():
            return

        self.text.insert(
            "insert",
            value
        )

        self.text.focus_set()

    # ========================================================
    # FIND
    # ========================================================

    def find_text(self):

        if not self.has_editor():
            return

        query = simpledialog.askstring(
            "Find",
            "Find:",
            initialvalue=self.last_find,
            parent=self.root
        )

        if not query:
            return

        self.last_find = query

        self.text.tag_remove(
            "find_match",
            "1.0",
            "end"
        )

        start = self.text.index("insert")
        found = self.text.search(
            query,
            start,
            stopindex="end",
            nocase=True
        )

        if not found:
            found = self.text.search(
                query,
                "1.0",
                stopindex=start,
                nocase=True
            )

        if found:

            end = (
                f"{found}+"
                f"{len(query)}c"
            )

            self.text.tag_add(
                "find_match",
                found,
                end
            )

            self.text.tag_configure(
                "find_match",
                background="#fff2cc"
            )

            self.text.mark_set(
                "insert",
                end
            )

            self.text.see(
                found
            )

        else:

            messagebox.showinfo(
                APP_NAME,
                "Text not found."
            )

    # ========================================================
    # REPLACE
    # ========================================================

    def replace_text(self):

        if not self.has_editor():
            return

        find = simpledialog.askstring(
            "Replace",
            "Find:",
            parent=self.root
        )

        if not find:
            return

        replacement = simpledialog.askstring(
            "Replace",
            "Replace with:",
            parent=self.root
        )

        if replacement is None:
            return

        start = "1.0"
        replaced = 0
        while True:
            found = self.text.search(
                find,
                start,
                stopindex="end-1c"
            )
            if not found:
                break
            end = f"{found}+{len(find)}c"
            self.text.delete(found, end)
            self.text.insert(found, replacement)
            start = f"{found}+{len(replacement)}c"
            replaced += 1

        if replaced:
            self.modified = True
            self.update_status()

        messagebox.showinfo(
            "Replace",
            f"Replaced {replaced} occurrence(s).",
            parent=self.root
        )

    # ========================================================
    # INSERT DATE
    # ========================================================

    def insert_date(self):

        if not self.has_editor():
            return

        self.text.insert(
            "insert",
            datetime.now().strftime(
                "%d/%m/%Y"
            )
        )

        self.text.focus_set()

    # ========================================================
    # PAGE BREAK
    # ========================================================

    def retag_page_breaks(self):
        if self.text is None:
            return
        start = "1.0"
        while True:
            pos = self.text.search(self.PAGE_BREAK_TOKEN, start, stopindex="end")
            if not pos:
                break
            end = f"{pos}+{len(self.PAGE_BREAK_TOKEN)}c"
            self.text.tag_add("page_break_marker", pos, end)
            start = end

    def page_break(self):
        if not self.has_editor():
            return
        self.text.insert(tk.INSERT, f"\n{self.PAGE_BREAK_TOKEN}\n")
        self.retag_page_breaks()
        self.text.see(tk.INSERT)
        self.modified = True
        self.update_status()


    # ========================================================
    # TABLE
    # ========================================================
    def insert_table(self, rows=None, cols=None, data=None):
        if rows is None:
            rows = simpledialog.askinteger(
                "Insert Table",
                "Number of rows:",
                parent=self.root,
                initialvalue=3,
                minvalue=1,
                maxvalue=50,
            )
        if cols is None:
            cols = simpledialog.askinteger(
                "Insert Table",
                "Number of columns:",
                parent=self.root,
                initialvalue=3,
                minvalue=1,
                maxvalue=20,
            )
        if not rows or not cols:
            return None

        # Put the table on its own clean line at the cursor
        if self.text.index("insert") != "1.0":
            self.text.insert("insert", "\n")

        table_frame = tk.Frame(self.text, bg="#444444", bd=1, relief="solid")

        cells = []
        for r in range(rows):
            row_cells = []
            table_frame.grid_rowconfigure(r, weight=1)
            for c in range(cols):
                table_frame.grid_columnconfigure(c, weight=1)

                cell_border = tk.Frame(table_frame, bg="#666666", padx=1, pady=1)
                cell_border.grid(row=r, column=c, sticky="nsew")

                txt = tk.Text(
                    cell_border,
                    width=16,
                    height=2,
                    wrap="word",
                    relief="flat",
                    bd=0,
                    padx=6,
                    pady=4,
                    font=(self.font_family, self.font_size),
                )
                txt.pack(fill="both", expand=True)

                if data and r < len(data) and c < len(data[r]):
                    txt.insert("1.0", data[r][c])

                row_cells.append(txt)
            cells.append(row_cells)

        # Embed the table directly into the LuminiaWord document at the cursor
        self.text.window_create("insert", window=table_frame)
        self.text.insert("insert", "\n")

        self.tables.append(cells)
        self.modified = True
        return cells
        
    # ========================================================
    # INSERT IMAGE
    # ========================================================

    def insert_image(self):

        if not self.has_editor():
            return

        path = filedialog.askopenfilename(
            title="Insert Image",
            filetypes=[
                (
                    "Images",
                    "*.png *.jpg *.jpeg *.gif *.bmp *.webp"
                ),
                (
                    "All Files",
                    "*.*"
                )
            ]
        )

        if not path:
            return

        try:

            from PIL import Image
            from PIL import ImageTk

            image = Image.open(
                path
            )

            max_width = 500

            if image.width > max_width:

                ratio = (
                    max_width
                    / image.width
                )

                image = image.resize(
                    (
                        max_width,
                        int(
                            image.height
                            * ratio
                        )
                    ),
                    Image.LANCZOS
                )

            photo = ImageTk.PhotoImage(
                image
            )

            self.images.append(
                photo
            )

            self.text.image_create(
                "insert",
                image=photo
            )

            self.text.insert(
                "insert",
                "\n"
            )

            self.modified = True

        except ImportError:

            messagebox.showerror(
                APP_NAME,
                "Image support needs Pillow.\n\n"
                "Install it with:\n\n"
                "pip install pillow"
            )

        except Exception as error:

            messagebox.showerror(
                APP_NAME,
                "Could not insert image:\n\n"
                + str(error)
            )

    
    def search_online_pictures(self, query):
        url = "https://api.openverse.org/v1/images/"

        params = {
            "q": query,
            "page_size": 15,
            "mature": "false"
        }

        headers = {
            "User-Agent": "LuminiaWord/3.1"
        }

        try:
            response = requests.get(
                url,
                params=params,
                headers=headers,
                timeout=20
            )

            response.raise_for_status()

            data = response.json()
            results = []

            for item in data.get("results", []):

                results.append({
                    "title": item.get("title", "Untitled"),
                    "url": item.get("url"),
                    "preview": item.get("thumbnail"),
                    "license": item.get("license", "Unknown"),
                    "license_url": item.get("license_url"),
                    "artist": item.get("creator", "Unknown"),
                    "artist_url": item.get("creator_url"),
                    "source": item.get("foreign_landing_url"),
                    "attribution": item.get("attribution")
                })

            return results

        except requests.RequestException as error:
            messagebox.showerror(
                "Online Pictures",
                f"Search failed:\n{error}"
            )
            return []

    
    def download_online_picture(self, image_url):

        try:
            response = requests.get(
                image_url,
                headers={
                    "User-Agent": "LuminiaWord/3.1"
                },
                timeout=20
            )

            response.raise_for_status()

            image = Image.open(
                io.BytesIO(response.content)
            )

            image.load()

            return image.convert("RGBA")

        except Exception as error:
            messagebox.showerror(
                "Online Pictures",
                f"Could not download image:\n{error}"
            )
            return None

    def insert_online_picture(self, image_url):

        image = self.download_online_picture(image_url)

        if image is None:
            return

        image.thumbnail((600, 600))

        photo = ImageTk.PhotoImage(image)

        self.images.append(photo)

        self.text.image_create(
            "insert",
            image=photo
        )

        self.modified = True


    
    def online_pictures_window(self):

        window = tk.Toplevel(self.root)
        window.title("Online Pictures")
        window.geometry("950x680")
        window.minsize(750, 500)
        window.configure(bg="#f4f6f8")

        style = ttk.Style(window)

        style.configure(
            "Search.TEntry",
            padding=9,
            font=("Segoe UI", 11)
        )

        style.configure(
            "Search.TButton",
            font=("Segoe UI", 10, "bold"),
            padding=(18, 9)
        )

        style.configure(
            "Insert.TButton",
            font=("Segoe UI", 9, "bold"),
            padding=(12, 6)
        )

        style.configure(
            "Source.TButton",
            font=("Segoe UI", 9),
            padding=(12, 6)
        )

        # --------------------------------------------
        # Header
        # --------------------------------------------

        header = ttk.Frame(
            window,
            padding=(22, 18)
        )

        header.pack(fill="x")

        ttk.Label(
            header,
            text="Online Pictures",
            font=("Segoe UI", 20, "bold")
        ).pack(anchor="w")

        ttk.Label(
            header,
            text="Search openly licensed images using Openverse.",
            font=("Segoe UI", 10)
        ).pack(anchor="w", pady=(4, 0))

        # --------------------------------------------
        # Search bar
        # --------------------------------------------

        search_frame = ttk.Frame(
            window,
            padding=(22, 5, 22, 15)
        )

        search_frame.pack(fill="x")

        search_entry = ttk.Entry(
            search_frame,
            style="Search.TEntry"
        )

        search_entry.pack(
            side="left",
            fill="x",
            expand=True
        )

        search_button = ttk.Button(
            search_frame,
            text="Search",
            style="Search.TButton"
        )

        search_button.pack(
            side="left",
            padx=(10, 0)
        )

        # --------------------------------------------
        # Results area
        # --------------------------------------------

        content = ttk.Frame(
            window,
            padding=(22, 0, 22, 15)
        )

        content.pack(
            fill="both",
            expand=True
        )

        results_canvas = tk.Canvas(
            content,
            highlightthickness=0,
            bg="#f4f6f8"
        )

        scrollbar = ttk.Scrollbar(
            content,
            orient="vertical",
            command=results_canvas.yview
        )

        results_frame = ttk.Frame(
            results_canvas,
            padding=5
        )

        results_window = results_canvas.create_window(
            (0, 0),
            window=results_frame,
            anchor="nw"
        )

        results_canvas.configure(
            yscrollcommand=scrollbar.set
        )

        results_canvas.pack(
            side="left",
            fill="both",
            expand=True
        )

        scrollbar.pack(
            side="right",
            fill="y"
        )

        results_frame.bind(
            "<Configure>",
            lambda event: results_canvas.configure(
                scrollregion=results_canvas.bbox("all")
            )
        )

        results_canvas.bind(
            "<Configure>",
            lambda event: results_canvas.itemconfigure(
                results_window,
                width=event.width
            )
        )

        self.online_picture_thumbnails = []

        # --------------------------------------------
        # Status
        # --------------------------------------------

        status = ttk.Label(
            window,
            text="Ready",
            padding=(22, 8)
        )

        status.pack(fill="x")

        # --------------------------------------------
        # Search operation
        # --------------------------------------------

        def search():

            query = search_entry.get().strip()

            if not query:
                return

            for widget in results_frame.winfo_children():
                widget.destroy()

            self.online_picture_thumbnails.clear()

            status.configure(
                text="Searching Openverse..."
            )

            search_button.configure(
                state="disabled"
            )

            window.update_idletasks()

            results = self.search_online_pictures(query)

            search_button.configure(
                state="normal"
            )

            if not window.winfo_exists():
                return

            if not results:

                status.configure(
                    text="No pictures found."
                )

                return

            status.configure(
                text=f"{len(results)} pictures found"
            )

            # ----------------------------------------
            # Result cards
            # ----------------------------------------

            for result in results:

                card = ttk.Frame(
                    results_frame,
                    padding=12,
                    relief="solid"
                )

                card.pack(
                    fill="x",
                    pady=6,
                    padx=4
                )

                thumbnail = tk.Label(
                    card,
                    text="Loading preview...",
                    bg="#e8eaed",
                    width=22,
                    height=7
                )

                thumbnail.pack(
                    side="left",
                    padx=(0, 14)
                )

                preview_url = result.get("preview")

                if preview_url:

                    try:

                        response = requests.get(
                            preview_url,
                            headers={
                                "User-Agent": "LuminiaWord/3.1"
                            },
                            timeout=15
                        )

                        response.raise_for_status()

                        image = Image.open(
                            io.BytesIO(response.content)
                        )

                        image.load()
                        image.thumbnail((150, 110))

                        photo = ImageTk.PhotoImage(image)

                        self.online_picture_thumbnails.append(
                            photo
                        )

                        thumbnail.configure(
                            image=photo,
                            text="",
                            width=150,
                            height=110
                        )

                    except Exception:

                        thumbnail.configure(
                            text="Preview unavailable"
                        )

                # Information

                info = ttk.Frame(card)

                info.pack(
                    side="left",
                    fill="both",
                    expand=True
                )

                ttk.Label(
                    info,
                    text=result.get("title", "Untitled"),
                    font=("Segoe UI", 10, "bold"),
                    wraplength=350
                ).pack(anchor="w")

                ttk.Label(
                    info,
                    text=f"Creator: {result.get('artist', 'Unknown')}",
                    font=("Segoe UI", 9)
                ).pack(
                    anchor="w",
                    pady=(7, 0)
                )

                ttk.Label(
                    info,
                    text=f"Licence: {result.get('license', 'Unknown')}",
                    font=("Segoe UI", 9)
                ).pack(
                    anchor="w",
                    pady=(3, 0)
                )

                # Buttons

                actions = ttk.Frame(card)

                actions.pack(
                    side="right",
                    padx=(8, 0)
                )

                def insert_image(
                    url=result.get("url")
                ):

                    if not url:
                        messagebox.showerror(
                            "Online Pictures",
                            "Image URL unavailable."
                        )
                        return

                    self.insert_online_picture(url)

                    window.destroy()

                ttk.Button(
                    actions,
                    text="Insert",
                    style="Insert.TButton",
                    command=insert_image
                ).pack(
                    pady=4
                )

                def open_source(
                    url=result.get("source")
                ):

                    if url:
                        webbrowser.open(url)

                ttk.Button(
                    actions,
                    text="Source",
                    style="Source.TButton",
                    command=open_source
                ).pack(
                    pady=4
                )

            results_canvas.configure(
                scrollregion=results_canvas.bbox("all")
            )

        search_button.configure(
            command=search
        )

        search_entry.bind(
            "<Return>",
            lambda event: search()
        )

        search_entry.focus_set()

    def insert_chart(self, chart_type=None):
        """Insert a small editable-document chart drawn with Tkinter Canvas."""
        if not self.has_editor():
            return

        if chart_type is None:
            chart_type = simpledialog.askstring(
                "Insert Chart",
                "Chart type: pie, vertical, horizontal, histogram, line, scatter, stem, errorbar",
                initialvalue="vertical", parent=self.root
            )
        if not chart_type:
            return
        chart_type = chart_type.strip().lower()
        aliases = {"bar": "vertical", "column": "vertical", "bar chart": "vertical",
                   "error bar": "errorbar", "error": "errorbar"}
        chart_type = aliases.get(chart_type, chart_type)
        valid = {"pie", "vertical", "horizontal", "histogram",
                 "line", "scatter", "stem", "errorbar"}
        if chart_type not in valid:
            messagebox.showerror(APP_NAME, "Unknown chart type.", parent=self.root)
            return

        xy = chart_type in {"line", "scatter", "stem", "errorbar"}
        hist = chart_type == "histogram"

        title = simpledialog.askstring(
            "Insert Chart", "Chart title:", initialvalue="Chart", parent=self.root
        )
        if title is None:
            return

        labels_raw = None
        if not hist:
            labels_raw = simpledialog.askstring(
                "Insert Chart",
                "X values, separated by commas:" if xy else "Labels, separated by commas:",
                initialvalue="1, 2, 3, 4" if xy else "A, B, C, D", parent=self.root
            )
            if not labels_raw:
                return

        values_raw = simpledialog.askstring(
            "Insert Chart",
            "Raw data, separated by commas:" if hist
            else "Y values, separated by commas:" if xy
            else "Numbers, separated by commas:",
            initialvalue=("55, 62, 67, 70, 71, 75, 78, 80, 84, 90" if hist
                          else "2, 4, 3, 5" if xy else "10, 20, 30, 40"),
            parent=self.root
        )
        if not values_raw:
            return

        errors_raw = None
        if chart_type == "errorbar":
            errors_raw = simpledialog.askstring(
                "Insert Chart", "Error (±) for each point, separated by commas:",
                initialvalue="0.5, 0.4, 0.6, 0.3", parent=self.root
            )
            if not errors_raw:
                return

        errors = None
        try:
            values = [float(part.strip()) for part in values_raw.split(",")]
            if hist:
                if len(values) < 2:
                    raise ValueError("A histogram needs at least 2 numbers.")
                labels = [f"{v:g}" for v in values]
            else:
                labels = [part.strip() for part in labels_raw.split(",")]
            if xy:
                try:
                    [float(label) for label in labels]
                except ValueError:
                    raise ValueError("X values must be numbers.")
            if errors_raw:
                errors = [float(part.strip()) for part in errors_raw.split(",")]
                if len(errors) != len(values) or any(e < 0 for e in errors):
                    raise ValueError("Give one non-negative error for each point.")
            if len(labels) != len(values) or not labels or any(not label for label in labels):
                raise ValueError("Enter one non-empty label for each number.")
            if any(not math.isfinite(value) for value in values):
                raise ValueError("Values must be finite numbers.")
            if chart_type == "pie" and any(value < 0 for value in values):
                raise ValueError("Pie chart values cannot be negative.")
            if chart_type == "pie" and sum(values) <= 0:
                raise ValueError("Pie chart values must add up to more than zero.")
        except ValueError as error:
            messagebox.showerror("Chart Data", str(error), parent=self.root)
            return

        chart = {"type": chart_type, "title": title, "labels": labels, "values": values,
                 "errors": errors,
                 "x_label": "Independent Variable", "y_label": "Dependent Variable"}
        self.preview_chart(chart)
        self.text.insert(tk.INSERT, "\n")
        chart["mark"] = f"luminia_chart_{len(self.charts) + 1}"
        self.text.mark_set(chart["mark"], tk.INSERT)
        self.text.mark_gravity(chart["mark"], tk.LEFT)
        canvas = self._draw_chart(chart)
        self.text.window_create(chart["mark"], window=canvas, align="center")
        self.text.insert(tk.INSERT, "\n")
        canvas._luminia_chart_data = chart
        if not hasattr(self.text, "_luminia_chart_widgets"):
            self.text._luminia_chart_widgets = []
        self.text._luminia_chart_widgets.append(canvas)
        self.charts.append(chart)
        self.modified = True
        self.update_status()

    def insert_page_number(self):
        if not self.has_editor():
            return
        self.text.insert(tk.INSERT, f"Page {self.page_count}")
        self.modified = True
        self.update_status()

    def on_key_release(self, event=None):
        self.update_status(event)

    def _draw_chart(self, chart):
        width, height = 520, 280
        canvas = tk.Canvas(
            self.text, width=width, height=height, bg="white",
            highlightthickness=1, highlightbackground="#dadce0"
        )
        title = chart["title"] or "Chart"
        labels, values = chart["labels"], chart["values"]
        colors = ["#4285f4", "#ea4335", "#fbbc04", "#34a853", "#ab47bc", "#00acc1", "#ff7043"]
        canvas.create_text(width // 2, 18, text=title, font=("Segoe UI", 12, "bold"), fill="#202124")

        if chart["type"] == "pie":
            x0, y0, x1, y1 = 25, 42, 235, 252
            total = sum(values)
            start = 0
            for i, (label, value) in enumerate(zip(labels, values)):
                extent = 360 * value / total
                color = colors[i % len(colors)]
                canvas.create_arc(x0, y0, x1, y1, start=start, extent=extent,
                                  fill=color, outline="white", width=2, style="pieslice")
                legend_y = 60 + i * min(26, 180 / max(1, len(labels)))
                canvas.create_rectangle(265, legend_y - 6, 278, legend_y + 7, fill=color, outline="")
                canvas.create_text(286, legend_y, anchor="w",
                                   text=f"{label}: {value:g} ({value / total:.0%})",
                                   font=("Segoe UI", 9), fill="#202124")
                start += extent
            return canvas

        left, top, right, bottom = 58, 45, 500, 240
        canvas.create_line(left, top, left, bottom, fill="#5f6368")
        canvas.create_line(left, bottom, right, bottom, fill="#5f6368")
        maximum = max([abs(value) for value in values] + [1])
        if chart["type"] == "horizontal":
            row_h = (bottom - top) / len(values)
            for i, (label, value) in enumerate(zip(labels, values)):
                y = top + row_h * (i + 0.5)
                bar_end = left + (right - left) * max(0, value) / maximum
                canvas.create_rectangle(left, y - row_h * .28, bar_end, y + row_h * .28,
                                        fill=colors[i % len(colors)], outline="")
                canvas.create_text(left - 7, y, text=label, anchor="e", font=("Segoe UI", 8))
                canvas.create_text(min(right - 4, bar_end + 5), y, text=f"{value:g}", anchor="w", font=("Segoe UI", 8))
        if chart["type"] == "histogram":
            data = list(values)
            n_bins = chart.get("bins") or max(3, min(10, math.ceil(math.sqrt(len(data)))))
            lo, hi = min(data), max(data)
            if hi == lo:
                hi = lo + 1
            bin_w = (hi - lo) / n_bins

            counts = [0] * n_bins
            for v in data:
                index = min(int((v - lo) / bin_w), n_bins - 1)
                counts[index] += 1

            max_count = max(counts)
            slot_w = (right - left) / n_bins

            for i, count in enumerate(counts):
                x0 = left + slot_w * i
                x1 = x0 + slot_w
                bar_h = (bottom - top) * count / max_count
                canvas.create_rectangle(x0, bottom - bar_h, x1, bottom,
                                        fill=colors[0], outline="white")
                if count:
                    canvas.create_text((x0 + x1) / 2, bottom - bar_h - 8,
                                       text=str(count), font=("Segoe UI", 8))
                canvas.create_text(x0, bottom + 12, text=f"{lo + bin_w * i:g}",
                                   anchor="n", font=("Segoe UI", 8))
            canvas.create_text(right, bottom + 12, text=f"{hi:g}",
                               anchor="n", font=("Segoe UI", 8))

        elif chart["type"] in ("line", "scatter", "stem", "errorbar"):
            errs = chart.get("errors") or [0] * len(values)
            points = sorted(zip([float(l) for l in labels], values, errs))
            xs = [p[0] for p in points]
            ys = [p[1] for p in points]
            es = [p[2] for p in points]

            x_min, x_max = xs[0], xs[-1]
            if x_max == x_min:
                x_max = x_min + 1
            y_min = min(0, min(y - e for y, e in zip(ys, es)))
            y_max = max(0, max(y + e for y, e in zip(ys, es)))
            if y_max == y_min:
                y_max = y_min + 1

            pad = 18

            def px(x):
                return left + pad + (right - left - 2 * pad) * (x - x_min) / (x_max - x_min)

            def py(y):
                return bottom - (bottom - top) * (y - y_min) / (y_max - y_min)

            color = colors[0]

            if y_min < 0:
                canvas.create_line(left, py(0), right, py(0), fill="#bdc1c6", dash=(3, 3))

            if chart["type"] == "line" and len(xs) > 1:
                coords = [c for x, y in zip(xs, ys) for c in (px(x), py(y))]
                canvas.create_line(*coords, fill=color, width=2)

            for x, y, e in zip(xs, ys, es):
                cx, cy = px(x), py(y)
                if chart["type"] == "stem":
                    canvas.create_line(cx, py(0), cx, cy, fill=color, width=2)
                if chart["type"] == "errorbar" and e:
                    low, high = py(y - e), py(y + e)
                    canvas.create_line(cx, low, cx, high, fill="#202124")
                    canvas.create_line(cx - 4, low, cx + 4, low, fill="#202124")
                    canvas.create_line(cx - 4, high, cx + 4, high, fill="#202124")
                canvas.create_oval(cx - 4, cy - 4, cx + 4, cy + 4,
                                   fill=color, outline="white")

            step = max(1, math.ceil(len(xs) / 12))
            for i, x in enumerate(xs):
                if i % step == 0:
                    canvas.create_text(px(x), bottom + 12, text=f"{x:g}",
                                       anchor="n", font=("Segoe UI", 8))
            canvas.create_text(left - 6, top, text=f"{y_max:g}", anchor="e", font=("Segoe UI", 8))
            canvas.create_text(left - 6, bottom, text=f"{y_min:g}", anchor="e", font=("Segoe UI", 8))
        else:
            slot_w = (right - left) / len(values)
            for i, (label, value) in enumerate(zip(labels, values)):
                x = left + slot_w * (i + 0.5)
                bar_h = (bottom - top) * max(0, value) / maximum
                canvas.create_rectangle(x - slot_w * .3, bottom - bar_h, x + slot_w * .3, bottom,
                                        fill=colors[i % len(colors)], outline="")
                canvas.create_text(x, bottom + 12, text=label, anchor="n", font=("Segoe UI", 8))
                canvas.create_text(x, bottom - bar_h - 8, text=f"{value:g}", font=("Segoe UI", 8))
        return canvas

    def preview_chart(self, chart):
        from matplotlib.figure import Figure

        preview = tk.Toplevel(self.root)
        preview.title("Luminia Word - Chart Preview")
        preview.geometry("700x500")

        figure = Figure(figsize=(7, 4), dpi=100)
        ax = figure.add_subplot(111)

        labels = chart["labels"]
        values = chart["values"]

        colors = [
            "#4285f4", "#ea4335", "#fbbc04",
            "#34a853", "#ab47bc", "#00acc1",
            "#ff7043"
        ]

        if chart["type"] == "pie":
            ax.pie(
                values,
                labels=labels,
                colors=colors[:len(values)],
                autopct="%1.1f%%"
            )
        elif chart["type"] == "horizontal":
            ax.barh(labels, values, color=colors[:len(values)])
        elif chart["type"] == "histogram":
            ax.hist(values, bins="auto", color=colors[0], edgecolor="white")
        elif chart["type"] in ("line", "scatter", "stem", "errorbar"):
            xs = [float(l) for l in labels]
            if chart["type"] == "line":
                ax.plot(xs, values, marker="o", color=colors[0])
            elif chart["type"] == "scatter":
                ax.scatter(xs, values, color=colors[0])
            elif chart["type"] == "stem":
                ax.stem(xs, values)
            else:
                ax.errorbar(xs, values, yerr=chart.get("errors"),
                            fmt="o-", capsize=4, color=colors[0])
        else:
            ax.bar(labels, values, color=colors[:len(values)])

        ax.set_title(chart.get("title", "Chart"))
        ax.set_xlabel(chart.get("x_label", ""))
        ax.set_ylabel(chart.get("y_label", ""))

        figure.tight_layout()

        preview_canvas = FigureCanvasTkAgg(
            figure,
            master=preview
        )
        preview_canvas.draw()
        preview_canvas.get_tk_widget().pack(
            fill="both",
            expand=True,
            padx=10,
            pady=10
        )

    def insert_hyperlink(self):
        if not self.has_editor():
            return
        url = simpledialog.askstring("Insert Hyperlink", "Web address (https://...) or mailto: address:", parent=self.root)
        if not url:
            return
        url = url.strip()
        if not re.match(r"^(https?://|mailto:)", url, re.IGNORECASE):
            url = "https://" + url
        label = simpledialog.askstring("Insert Hyperlink", "Display text:", initialvalue=url, parent=self.root)
        if not label:
            return
        start_mark = f"luminia_link_start_{len(self.hyperlinks) + 1}"
        end_mark = f"luminia_link_end_{len(self.hyperlinks) + 1}"
        self.text.mark_set(start_mark, tk.INSERT)
        self.text.mark_gravity(start_mark, tk.LEFT)
        self.text.insert(tk.INSERT, label)
        self.text.mark_set(end_mark, tk.INSERT)
        end = self.text.index(tk.INSERT)
        start = self.text.index(start_mark)
        tag = f"hyperlink_{len(self.hyperlinks) + 1}"
        self.text.tag_configure(tag, foreground="#1a73e8", underline=True)
        self.text.tag_add(tag, start, end)
        self.text.tag_bind(tag, "<Button-1>", lambda event, target=url: self.open_url(target))
        self.text.tag_bind(tag, "<Enter>", lambda event: self.text.configure(cursor="hand2"))
        self.text.tag_bind(tag, "<Leave>", lambda event: self.text.configure(cursor="xterm"))
        self.hyperlinks.append({"url": url, "start_mark": start_mark, "end_mark": end_mark})
        self.modified = True
        self.update_status()

    def open_url(self, url):
        try:
            webbrowser.open(url)
        except Exception as error:
            messagebox.showerror(APP_NAME, f"Could not open link:\n{error}", parent=self.root)
            
    def _restore_inline_objects(self, data):
        """Recreate charts and clickable links saved in a .lwd document."""
        chart_records = sorted(data.get("charts", []), key=lambda item: item.get("index", 0))
        self.charts = []
        inserted_windows = 0
        for number, item in enumerate(chart_records, 1):
            index = max(0, int(item.get("index", 0))) + inserted_windows
            chart = {
                "type": item.get("type", "vertical"),
                "title": item.get("title", "Chart"),
                "labels": item.get("labels", []),
                "values": [float(value) for value in item.get("values", [])],
                "mark": f"luminia_chart_{number}"
            }
            if not chart["labels"] or len(chart["labels"]) != len(chart["values"]):
                continue
            try:
                position = f"1.0+{index}c"
                self.text.mark_set(chart["mark"], position)
                self.text.mark_gravity(chart["mark"], tk.LEFT)
                canvas = self._draw_chart(chart)
                self.text.window_create(chart["mark"], window=canvas, align="center")
                canvas._luminia_chart_data = chart
                self.charts.append(chart)
                inserted_windows += 1
            except (tk.TclError, ValueError):
                continue

        self.hyperlinks = []
        for number, item in enumerate(data.get("hyperlinks", []), 1):
            try:
                prior_windows = sum(1 for chart in data.get("charts", []) if chart.get("index", 0) < item.get("start", 0))
                start = f"1.0+{int(item['start']) + prior_windows}c"
                end = f"1.0+{int(item['end']) + prior_windows}c"
                start_mark = f"luminia_link_start_{number}"
                end_mark = f"luminia_link_end_{number}"
                self.text.mark_set(start_mark, start)
                self.text.mark_gravity(start_mark, tk.LEFT)
                self.text.mark_set(end_mark, end)
                tag = f"hyperlink_{number}"
                url = item["url"]
                self.text.tag_configure(tag, foreground="#1a73e8", underline=True)
                self.text.tag_add(tag, start, end)
                self.text.tag_bind(tag, "<Button-1>", lambda event, target=url: self.open_url(target))
                self.hyperlinks.append({"url": url, "start_mark": start_mark, "end_mark": end_mark})
            except (tk.TclError, KeyError, ValueError):
                continue


    def open_picker(self, event=None):
        if not self.has_editor():
            return "break"

        popup = tk.Toplevel(self.root)
        popup.title("Luminia Word - Symbol Browser")
        popup.geometry("700x520")
        popup.minsize(550, 400)
        popup.transient(self.root)

        search_frame = ttk.Frame(popup, padding=8)
        search_frame.pack(fill="x")

        ttk.Label(
            search_frame,
            text="Search symbols:"
        ).pack(side="left", padx=(0, 8))

        search_var = tk.StringVar()

        search_entry = ttk.Entry(
            search_frame,
            textvariable=search_var
        )
        search_entry.pack(side="left", fill="x", expand=True)

        notebook = ttk.Notebook(popup)
        notebook.pack(fill="both", expand=True, padx=8, pady=5)

        symbol_frames = {}
        symbol_canvases = {}

        def insert_selected(symbol):
            self.insert_symbol(symbol, popup)

        def populate_symbols(category, query=""):
            frame = symbol_frames[category]

            for child in frame.winfo_children():
                child.destroy()

            symbols = self.SYMBOL_GROUPS[category]

            filtered = [
                symbol for symbol in symbols
                if query in symbol
            ]

            for index, symbol in enumerate(filtered):
                ttk.Button(
                    frame,
                    text=symbol,
                    width=5,
                    command=lambda s=symbol: insert_selected(s)
                ).grid(
                    row=index // 9,
                    column=index % 9,
                    padx=3,
                    pady=3,
                    sticky="nsew"
                )

            canvas = symbol_canvases[category]
            canvas.configure(scrollregion=canvas.bbox("all"))

        for category in self.SYMBOL_GROUPS:
            tab = ttk.Frame(notebook)
            notebook.add(tab, text=category)

            canvas = tk.Canvas(
                tab,
                highlightthickness=0
            )

            scrollbar = ttk.Scrollbar(
                tab,
                orient="vertical",
                command=canvas.yview
            )

            canvas.configure(yscrollcommand=scrollbar.set)

            canvas.pack(side="left", fill="both", expand=True)
            scrollbar.pack(side="right", fill="y")

            grid_frame = ttk.Frame(canvas)

            window_id = canvas.create_window(
                (0, 0),
                window=grid_frame,
                anchor="nw"
            )

            grid_frame.bind(
                "<Configure>",
                lambda event, c=canvas: c.configure(
                    scrollregion=c.bbox("all")
                )
            )

            canvas.bind(
                "<Configure>",
                lambda event, c=canvas, w=window_id:
                    c.itemconfigure(w, width=event.width)
            )

            symbol_frames[category] = grid_frame
            symbol_canvases[category] = canvas

            populate_symbols(category)

        status = ttk.Label(
            popup,
            text="Select a symbol to insert it.",
            anchor="w"
        )
        status.pack(fill="x", padx=10, pady=5)

        def search_symbols(*args):
            query = search_var.get().strip()

            for category in self.SYMBOL_GROUPS:
                populate_symbols(category, query)

        search_var.trace_add("write", search_symbols)

        search_entry.focus_set()

        return "break"

    def insert_symbol(self, symbol, popup):
        if self.has_editor():
            self.text.insert(tk.INSERT, symbol)
            self.text.focus_set()
            self.modified = True
            self.update_status()

        popup.destroy()

    def format_constant(self, item, negative, mode, pretty):
        name, symbol, value, unit = item
        minus = "−" if pretty else "-"

        shown = value
        if pretty and "e" in value:
            mantissa, exponent = value.split("e")
            superscript = str(int(exponent)).translate(
                str.maketrans("0123456789-+", "⁰¹²³⁴⁵⁶⁷⁸⁹⁻⁺")
            )
            shown = f"{mantissa} × 10{superscript}"

        sign = minus if negative else ""

        if mode == "Value only":
            return sign + shown
        if mode == "Symbol only":
            return sign + symbol
        text = f"{sign}{symbol} = {sign}{shown}"
        return text + (f" {unit}" if unit else "")

    def open_constants_browser(self, event=None):
        if not self.has_editor():
            return "break"

        popup = tk.Toplevel(self.root)
        popup.title("Luminia Word - Constants Browser")
        popup.geometry("780x540")
        popup.minsize(640, 420)
        popup.transient(self.root)

        # ---------------- Top controls ----------------
        top = ttk.Frame(popup, padding=8)
        top.pack(fill="x")

        ttk.Label(top, text="Search:").pack(side="left", padx=(0, 6))
        search_var = tk.StringVar()
        search_entry = ttk.Entry(top, textvariable=search_var)
        search_entry.pack(side="left", fill="x", expand=True)

        options = ttk.Frame(popup, padding=(8, 0, 8, 6))
        options.pack(fill="x")

        sign_var = tk.StringVar(value="+")
        ttk.Radiobutton(options, text="Positive (+)", variable=sign_var,
                        value="+").pack(side="left", padx=(0, 10))
        ttk.Radiobutton(options, text="Negative (−)", variable=sign_var,
                        value="-").pack(side="left", padx=(0, 18))

        ttk.Label(options, text="Insert:").pack(side="left", padx=(0, 4))
        mode_var = tk.StringVar(value="Value only")
        mode_box = ttk.Combobox(
            options, textvariable=mode_var, state="readonly", width=18,
            values=["Value only", "Symbol only", "Symbol = value unit"]
        )
        mode_box.pack(side="left", padx=(0, 18))

        pretty_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(options, text="Pretty notation (× 10⁻³⁴)",
                        variable=pretty_var).pack(side="left")

        # ---------------- Tabs ----------------
        notebook = ttk.Notebook(popup)
        notebook.pack(fill="both", expand=True, padx=8, pady=4)

        all_items = [item for items in self.CONSTANT_GROUPS.values() for item in items]
        sources = [("All", all_items)] + list(self.CONSTANT_GROUPS.items())

        tabs = []

        status_label = ttk.Label(popup, text="Select a constant, then double-click or press Insert.",
                                 anchor="w")

        def current_item():
            entry = tabs[notebook.index(notebook.select())]
            selection = entry["tree"].selection()
            if not selection:
                return None
            return entry["shown"][int(selection[0])]

        def build_text(item):
            return self.format_constant(
                item,
                sign_var.get() == "-",
                mode_var.get(),
                pretty_var.get()
            )

        def refresh_preview(*args):
            item = current_item()
            if item is None:
                status_label.configure(
                    text="Select a constant, then double-click or press Insert."
                )
            else:
                status_label.configure(text="Will insert:  " + build_text(item))

        def insert_selected(event=None):
            item = current_item()
            if item is None:
                status_label.configure(text="Select a constant first.")
                return
            text = build_text(item)
            self.text.insert(tk.INSERT, text)
            self.modified = True
            self.update_status()
            status_label.configure(text="Inserted:  " + text)

        def populate(entry, query=""):
            tree = entry["tree"]
            tree.delete(*tree.get_children())
            query = query.strip().lower()

            entry["shown"] = [
                item for item in entry["source"]
                if not query or any(query in part.lower() for part in item)
            ]

            for index, (name, symbol, value, unit) in enumerate(entry["shown"]):
                tree.insert("", "end", iid=str(index), text=name,
                            values=(symbol, value, unit))

        for title, items in sources:
            frame = ttk.Frame(notebook)
            notebook.add(frame, text=title)

            tree = ttk.Treeview(frame, columns=("symbol", "value", "unit"),
                                height=12)
            tree.heading("#0", text="Name")
            tree.heading("symbol", text="Symbol")
            tree.heading("value", text="Value")
            tree.heading("unit", text="Unit")
            tree.column("#0", width=230)
            tree.column("symbol", width=70, anchor="center")
            tree.column("value", width=190)
            tree.column("unit", width=130)

            scrollbar = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
            tree.configure(yscrollcommand=scrollbar.set)
            tree.pack(side="left", fill="both", expand=True)
            scrollbar.pack(side="right", fill="y")

            tree.bind("<Double-1>", insert_selected)
            tree.bind("<Return>", insert_selected)
            tree.bind("<<TreeviewSelect>>", refresh_preview)

            entry = {"tree": tree, "source": items, "shown": []}
            tabs.append(entry)
            populate(entry)

        # ---------------- Bottom bar ----------------
        bottom = ttk.Frame(popup, padding=8)
        bottom.pack(fill="x")

        ttk.Button(bottom, text="Insert", command=insert_selected
                   ).pack(side="right")
        status_label.pack(in_=bottom, side="left", fill="x", expand=True)

        # ---------------- Wiring ----------------
        def on_search(*args):
            for entry in tabs:
                populate(entry, search_var.get())
            refresh_preview()

        search_var.trace_add("write", on_search)
        sign_var.trace_add("write", refresh_preview)
        mode_var.trace_add("write", refresh_preview)
        pretty_var.trace_add("write", refresh_preview)
        notebook.bind("<<NotebookTabChanged>>", refresh_preview)

        search_entry.focus_set()
        return "break"


    # ========================================================
    # MERGE UTILITIES
    # ========================================================

    def pick_and_merge(self):
        files = filedialog.askopenfilenames(
            parent=self.root,
            title="Select documents to merge",
            filetypes=[
                ("PDF files", "*.pdf"),
                ("Word documents", "*.docx"),
                ("Text / Markdown files", "*.txt *.md"),
            ],
        )

        if not files:
            return

        ext = Path(files[0]).suffix.lower()
        if any(Path(f).suffix.lower() != ext for f in files):
            messagebox.showerror(
                "Format mismatch",
                "Please select files of the same format.",
                parent=self.root,
            )
            return

        output_path = filedialog.asksaveasfilename(
            parent=self.root,
            title="Save merged document as",
            defaultextension=ext,
            filetypes=[(f"{ext.upper()} files", f"*{ext}")],
        )

        if not output_path:
            return

        if ext == ".pdf":
            from pypdf import PdfWriter

            merger = PdfWriter()
            for pdf in files:
                merger.append(pdf)
            merger.write(output_path)
            merger.close()

        elif ext == ".docx":
            from docx import Document
            from docxcompose.composer import Composer

            composer = Composer(Document(files[0]))
            for file in files[1:]:
                composer.append(Document(file))
            composer.save(output_path)

        elif ext in {".txt", ".md"}:
            with open(output_path, "w", encoding="utf-8") as outfile:
                for file in files:
                    with open(file, "r", encoding="utf-8") as infile:
                        outfile.write(infile.read())
                        outfile.write("\n")

        messagebox.showinfo(
            "Done",
            f"Merged {len(files)} files into:\n{output_path}",
            parent=self.root,
        )

    # ========================================================
    # DOCX
    # ========================================================

    def load_docx(self, path):

        doc = DocxDocument(
            path
        )

        self.clear_document_ui()

        editor = self.create_page()

        for paragraph in doc.paragraphs:

            editor.insert(
                "end",
                paragraph.text
            )

            editor.insert(
                "end",
                "\n"
            )

        self.document.title = os.path.splitext(
            os.path.basename(path)
        )[0]

    def export_docx_to(self, path):

        if not DOCX_OK:
            return False

        try:

            doc = DocxDocument()

            doc.core_properties.title = (
                self.document.title
            )

            doc.core_properties.author = (
                self.document.author
            )

            from docx.enum.text import WD_BREAK
            for line in self.text.get("1.0", "end-1c").splitlines():
                if line.strip() == self.PAGE_BREAK_TOKEN:
                    paragraph = doc.add_paragraph()
                    paragraph.add_run().add_break(WD_BREAK.PAGE)
                    continue
                paragraph = doc.add_paragraph()
                paragraph.add_run(line)

            doc.save(
                path
            )

            self.update_status()

            return True

        except Exception as e:

            messagebox.showerror(
                "DOCX Error",
                str(e)
            )

            return False

    # ========================================================
    # TXT
    # ========================================================

    def export_txt(self):

        path = filedialog.asksaveasfilename(
            title="Export TXT",
            defaultextension=".txt",
            filetypes=[
                (
                    "Text File",
                    "*.txt"
                )
            ]
        )

        if path:
            self.export_txt_to(
                path
            )

    def export_txt_to(self, path):

        with open(
            path,
            "w",
            encoding="utf-8"
        ) as f:

            f.write(
                self.get_all_text()
            )

        self.update_status()

    # ========================================================
    # RTF
    # ========================================================

    def export_rtf(self):

        path = filedialog.asksaveasfilename(
            title="Export RTF",
            defaultextension=".rtf",
            filetypes=[
                (
                    "Rich Text Format",
                    "*.rtf"
                )
            ]
        )

        if not path:
            return

        text = self.get_all_text()

        text = text.replace(
            "\\",
            "\\\\"
        )

        text = text.replace(
            "{",
            "\\{"
        )

        text = text.replace(
            "}",
            "\\}"
        )

        rtf = (
            "{\\rtf1\\ansi\\deff0\n"
            + text
            + "\n}"
        )

        with open(
            path,
            "w",
            encoding="utf-8"
        ) as f:

            f.write(
                rtf
            )

        self.update_status()

    # ========================================================
    # PDF
    # ========================================================

    def export_pdf(self):

        if not REPORTLAB_OK:

            messagebox.showerror(
                "ReportLab Required",
                "Install with:\n\n"
                "py -3.13 -m pip install reportlab"
            )

            return

        path = filedialog.asksaveasfilename(
            title="Export PDF",
            defaultextension=".pdf",
            filetypes=[
                (
                    "PDF",
                    "*.pdf"
                )
            ]
        )

        if not path:
            return

        try:

            size = A4

            pdf = pdf_canvas.Canvas(
                path,
                pagesize=size
            )

            width, height = size

            margin = 55
            y = height - margin

            pdf.setTitle(os.path.splitext(os.path.basename(self.current_file or "Untitled"))[0])
            max_chars = 105
            for line in self.text.get("1.0", "end-1c").splitlines():
                if line.strip() == self.PAGE_BREAK_TOKEN:
                    pdf.showPage()
                    y = height - margin
                    continue
                wrapped = [line[i:i + max_chars] for i in range(0, max(1, len(line)), max_chars)]
                for visual_line in wrapped:
                    if y < margin:
                        pdf.showPage()
                        y = height - margin
                    pdf.setFont("Helvetica", 11)
                    pdf.drawString(margin, y, visual_line)
                    y -= 16

            pdf.save()

            self.update_status

        except Exception as e:

            messagebox.showerror(
                "PDF Error",
                str(e)
            )
            
    def export_odt(self):
        """Compiles and exports all editor pages into a standard OpenDocument Text (.odt) file."""
        file_path = filedialog.asksaveasfilename(
            defaultextension=".odt",
            filetypes=[("OpenDocument Text", "*.odt")],
            title="Export Document as ODT"
        )
        if not file_path:
            return

        import zipfile

        try:
            # 1. Structure text content paragraphs from all active Tkinter editors
            xml_paragraphs =[]
            text_content = self.text.get("1.0", "end-1c")
            lines = text_content.split("\n")

            for line in lines:
                escaped_line = (
                    line.replace("&", "&amp;")
                        .replace("<", "&lt;")
                        .replace(">", "&gt;")
                )

                xml_paragraphs.append(
                    f'<text:p text:style-name="Standard">{escaped_line}</text:p>'
                )
            
            body_content = "\n".join(xml_paragraphs)

            # 2. Define OpenDocument boilerplate components
            mimetype = "application/vnd.oasis.opendocument.text"

            manifest_xml = """<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">
    <manifest:file-entry manifest:full-path="/" manifest:version="1.2" manifest:media-type="application/vnd.oasis.opendocument.text"/>
    <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
    <manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/>
</manifest:manifest>"""

            meta_xml = f"""<?xml version="1.0" encoding="UTF-8"?>
<office:document-meta xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" office:version="1.2">
    <office:meta>
        <meta:generator>{APP_NAME}</meta:generator>
        <meta:creation-date>{self.document.created}</meta:creation-date>
        <meta:editing-duration>PT0S</meta:editing-duration>
        <meta:editing-cycles>1</meta:editing-cycles>
    </office:meta>
</office:document-meta>"""

            content_xml = f"""<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.2">
    <office:scripts/>
    <office:font-face-decls>
        <style:font-face style:name="Arial" svg:font-family="Arial" style:font-family-generic="swiss" style:font-pitch="variable"/>
    </office:font-face-decls>
    <office:automatic-styles>
        <style:style style:name="Standard" style:family="paragraph" style:class="text">
            <style:text-properties fo:font-family="Arial" style:font-name="Arial" fo:font-size="12pt"/>
        </style:style>
    </office:automatic-styles>
    <office:body>
        <office:text>
{body_content}
        </office:text>
    </office:body>
</office:document-content>"""

            # 3. Assemble and pack files sequentially using Python's native Zip archive engine
            with zipfile.ZipFile(file_path, "w", zipfile.ZIP_DEFLATED) as odt:
                # The mimetype string must remain uncompressed and placed first in ODF specifications
                odt.writestr("mimetype", mimetype, compress_type=zipfile.ZIP_STORED)
                odt.writestr("META-INF/manifest.xml", manifest_xml)
                odt.writestr("meta.xml", meta_xml)
                odt.writestr("content.xml", content_xml)

            messagebox.showinfo("Export Complete", f"Document exported successfully to:\n{file_path}")
            self.update_status()
            
        except Exception as e:
            messagebox.showerror("Export Failed", f"An error occurred while compiling your ODT file:\n{e}")


    # ========================================================
    # DOCUMENT INFO
    # ========================================================

    def document_info(self):

        window = tk.Toplevel(
            self.root
        )

        window.title(
            "Document Information"
        )

        window.geometry(
            "520x500"
        )

        fields = [
            ("Title", "title"),
            ("Author", "author"),
            ("Subject", "subject"),
            ("Keywords", "keywords"),
            ("Comments", "comments")
        ]

        entries = {}

        for label, key in fields:

            tk.Label(
                window,
                text=label
            ).pack(
                anchor="w",
                padx=25,
                pady=(10, 2)
            )

            entry = tk.Entry(
                window,
                width=60
            )

            entry.insert(
                0,
                getattr(
                    self.document,
                    key
                )
            )

            entry.pack(
                padx=25
            )

            entries[key] = entry

        words = len(
            re.findall(
                r"\b\S+\b",
                self.get_all_text()
            )
        )

        tk.Label(
            window,
            text=(
                f"\nCreated: {self.document.created}\n"
                f"Modified: {self.document.modified}\n"
                f"Pages: {len(self.editors)}\n"
                f"Words: {words}"
            ),
            justify="left"
        ).pack(
            anchor="w",
            padx=25,
            pady=15
        )

        def save():

            for key, entry in entries.items():

                setattr(
                    self.document,
                    key,
                    entry.get()
                )

            self.document.touch()

            self.on_text_change()

            window.destroy()

        tk.Button(
            window,
            text="Save",
            command=save
        ).pack(
            pady=15
        )

    # ========================================================
    # PAGE SETUP
    # ========================================================

    def page_setup(self):

        window = tk.Toplevel(
            self.root
        )

        window.title(
            "Page Setup"
        )

        window.geometry(
            "430x430"
        )

        variables = {}

        for side in (
            "left",
            "right",
            "top",
            "bottom"
        ):

            row = tk.Frame(
                window
            )

            row.pack(
                fill="x",
                padx=30,
                pady=6
            )

            tk.Label(
                row,
                text=side.title(),
                width=12
            ).pack(
                side="left"
            )

            var = tk.StringVar(
                value=str(
                    self.document.margins[
                        side
                    ]
                )
            )

            tk.Entry(
                row,
                textvariable=var,
                width=10
            ).pack(
                side="left"
            )

            variables[side] = var

        tk.Label(
            window,
            text="Header"
        ).pack(
            pady=(15, 3)
        )

        header = tk.Entry(
            window,
            width=45
        )

        header.insert(
            0,
            self.document.header
        )

        header.pack()

        tk.Label(
            window,
            text="Footer"
        ).pack(
            pady=(10, 3)
        )

        footer = tk.Entry(
            window,
            width=45
        )

        footer.insert(
            0,
            self.document.footer
        )

        footer.pack()

        def apply():

            for side, var in variables.items():

                try:

                    self.document.margins[
                        side
                    ] = int(
                        var.get()
                    )

                except ValueError:
                    pass

            self.document.header = (
                header.get()
            )

            self.document.footer = (
                footer.get()
            )

            self.on_text_change()

            window.destroy()

        tk.Button(
            window,
            text="Apply",
            command=apply
        ).pack(
            pady=25
        )

    def set_orientation(self, orientation):

        self.document.orientation = (
            orientation
        )

        self.on_text_change()

        self.update_status()

    # ========================================================
    # ZOOM
    # ========================================================

    def set_zoom(self, value):

        value = max(
            0.5,
            min(
                2.0,
                value
            )
        )

        self.zoom = value

        for page in self.pages:

            page.configure(
                width=int(
                    PAGE_W * value
                ),
                height=int(
                    PAGE_H * value
                )
            )

        self.update_status()

    # ========================================================
    # DARK MODE
    # ========================================================

    def toggle_dark_mode(self):
        self.dark_mode = not self.dark_mode
        self.apply_theme()

    def apply_theme(self):
        dark = self.dark_mode
        app_bg = DARK_APP if dark else LIGHT_APP
        page_bg = "#292a2d" if dark else "white"
        fg = "#f1f3f4" if dark else "#202124"

        self.root.configure(bg=app_bg)
        self.workspace.configure(bg=app_bg)
        self.canvas.configure(bg=app_bg)
        self.canvas.itemconfigure(
            "page", fill=page_bg,
            outline="#5f6368" if dark else "#d4d4d4"
        )
        self.canvas.itemconfigure(
            "shadow", fill="#111214" if dark else "#c4c5c7"
        )

        if self.page_frame:
            self.page_frame.configure(bg=page_bg)

        if self.text:
            self.text.configure(
                bg=page_bg, fg=fg, insertbackground=fg,
                selectbackground="#3c4043" if dark else "#cfe2ff",
                selectforeground=fg
            )
            self.text.tag_configure(
                "page_break_marker",
                foreground="#8ab4f8" if dark else "#1a73e8"
            )

        if hasattr(self, "dark_button"):
            self.dark_button.configure(
                text="Light Mode" if dark else "Dark Mode"
            )


    # ========================================================
    # TEXT
    # ========================================================

    def get_all_text(self):
        return self.text.get("1.0", "end-1c") if self.text else ""

    # ========================================================
    # PRINT PREVIEW
    # ========================================================

    def print_preview(self):

        window = tk.Toplevel(
            self.root
        )

        window.title(
            "Luminia Word Print Preview"
        )

        window.geometry(
            "900x700"
        )

        preview = tk.Text(
            window,
            wrap="word",
            font=(
                "Times New Roman",
                12
            )
        )

        preview.pack(
            fill="both",
            expand=True,
            padx=20,
            pady=20
        )

        preview.insert(
            "1.0",
            self.get_all_text()
        )

        preview.configure(
            state="disabled"
        )

    # ========================================================
    # PRINT
    # ========================================================

    def print_document(self):

        path = os.path.join(
            AUTOSAVE_DIR,
            "luminia_print.txt"
        )

        try:

            with open(
                path,
                "w",
                encoding="utf-8"
            ) as f:

                f.write(
                    self.get_all_text()
                )

            if platform.system() == "Windows":

                os.startfile(
                    path,
                    "print"
                )

            else:

                subprocess.run(
                    [
                        "lp",
                        path
                    ],
                    check=False
                )

            self.update_status()

        except Exception as e:

            messagebox.showerror(
                "Print Error",
                str(e)
            )

    # ========================================================
    # AUTOSAVE
    # ========================================================

    def autosave(self):

        try:

            path = os.path.join(
                AUTOSAVE_DIR,
                "autosave.lwd"
            )

            with open(
                path,
                "w",
                encoding="utf-8"
            ) as f:

                json.dump(
                    self.document_data(),
                    f,
                    indent=2,
                    ensure_ascii=False
                )

        except Exception:
            pass

        self.root.after(
            30000,
            self.autosave
        )
        
    # ========================================================
    #3D MODEL
    # ========================================================
    def insert_3d_model(self):
        """Parses a standard .obj file and renders a 3D wireframe via Matplotlib."""
        if not MATPLOTLIB_OK:
            messagebox.showerror("Error", "Matplotlib is required to render 3D models.")
            return

        file_path = filedialog.askopenfilename(
            filetypes=[("3D Wavefront OBJ", "*.obj")]
        )
        if not file_path:
            return

        vertices = []
        faces = []

        # Parse basic vertices (v) and faces (f) from the OBJ file
        try:
            with open(file_path, "r") as f:
                for line in f:
                    if line.startswith("v "):
                        vertices.append([float(x) for x in line.split()[1:4]])
                    elif line.startswith("f "):
                        # Extract structural indices (ignoring textures/normals)
                        face = [int(raw.split('/')[0]) - 1 for raw in line.split()[1:]]
                        faces.append(face)
        except Exception as e:
            messagebox.showerror("Parse Error", f"Could not read OBJ file:\n{e}")
            return

        if not vertices:
            messagebox.showwarning("Warning", "No 3D vertex geometries found in file.")
            return

        # Initialize an isolated Toplevel widget window acting as the 3D Inspector canvas
        viewer = tk.Toplevel(self.root)
        viewer.title(f"3D Viewer - {os.path.basename(file_path)}")
        viewer.geometry("500x520")

        # Setup standard 3D projections using Matplotlib axes
        fig = Figure(figsize=(5, 5), dpi=100)
        ax = fig.add_subplot(111, projection='3d')
        
        # Convert parsed properties to numpy array configurations
        import numpy as np
        v_array = np.array(vertices)

        # Plot structural wireframe meshes
        for face in faces:
            # Loop connection segments back to origin vertex point to seal the face perimeter
            if len(face) > 1:
                face_verts = v_array[face + [face[0]]]
                ax.plot(face_verts[:, 0], face_verts[:, 1], face_verts[:, 2], color="blue", linewidth=0.7)

        ax.set_title("3D Object Wireframe Preview")
        ax.axis('off')  # Strip out grid walls for a clean paper document style

        # Render background scene buffer to standard Tkinter images canvas
        from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
        canvas = FigureCanvasTkAgg(fig, master=viewer)
        canvas.draw()
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)

    # ========================================================
    # PAGE / LAYOUT
    # ========================================================

    def set_a4(self):

        self.PAGE_W = 794
        self.PAGE_H = 1123

        self.rebuild_page()

    # --------------------------------------------------------

    def normal_margins(self):

        self.MARGIN_X = 72
        self.MARGIN_Y = 72

        self.rebuild_page()

    # --------------------------------------------------------

    def change_indent(self, amount):

        if not self.has_editor():
            return

        selection = self.get_selection()

        if not selection:
            return

        start, end = selection

        tag = "custom_indent"

        current = 0

        try:

            config = self.text.tag_cget(
                tag,
                "lmargin1"
            )

            if config:
                current = int(
                    float(config)
                )

        except Exception:

            current = 0

        new_margin = max(
            0,
            current + amount
        )

        self.text.tag_configure(
            tag,
            lmargin1=new_margin,
            lmargin2=new_margin
        )

        self.text.tag_add(
            tag,
            start,
            end
        )

        self.modified = True

    # ========================================================
    # ZOOM
    # ========================================================

    def set_zoom(self, value):

        if not self.has_editor():
            return

        value = max(
            0.6,
            min(
                1.5,
                value
            )
        )

        self.zoom = round(
            value,
            2
        )

        self.rebuild_page()

    # --------------------------------------------------------

    def rebuild_page(self):

        if not self.has_editor():
            return

        content = self.text.get(
            "1.0",
            "end-1c"
        )

        inline_data = {"charts": [], "hyperlinks": []}
        for chart in self.charts:
            try:
                position = self.text.count("1.0", chart["mark"], "chars")[0]
                position -= sum(1 for prior in self.charts if prior is not chart and self.text.compare(prior["mark"], "<", chart["mark"]))
                inline_data["charts"].append({
                    "type": chart["type"], "title": chart["title"],
                    "labels": chart["labels"], "values": chart["values"],
                    "index": max(0, position)
                })
            except (tk.TclError, KeyError, IndexError):
                pass
        for link in self.hyperlinks:
            try:
                start = self.text.count("1.0", link["start_mark"], "chars")[0]
                end = self.text.count("1.0", link["end_mark"], "chars")[0]
                start -= sum(1 for chart in self.charts if self.text.compare(chart["mark"], "<", link["start_mark"]))
                end -= sum(1 for chart in self.charts if self.text.compare(chart["mark"], "<", link["end_mark"]))
                inline_data["hyperlinks"].append({"url": link["url"], "start": start, "end": end})
            except (tk.TclError, KeyError, IndexError):
                pass

        insert_position = self.text.index(
            "insert"
        )

        self.create_page(
            "",
            content
        )
        self._restore_inline_objects(inline_data)

        try:

            self.text.mark_set(
                "insert",
                insert_position
            )

        except tk.TclError:

            pass

    # --------------------------------------------------------

    def fit_page(self):

        if not self.has_editor():
            return

        height = max(
            self.canvas.winfo_height()
            - 70,
            400
        )

        zoom = (
            height
            / self.PAGE_H
        )

        self.set_zoom(
            min(
                1.0,
                zoom
            )
        )

    # --------------------------------------------------------

    def fit_width(self):

        if not self.has_editor():
            return

        width = max(
            self.canvas.winfo_width()
            - 100,
            500
        )

        zoom = (
            width
            / self.PAGE_W
        )

        self.set_zoom(
            min(
                1.5,
                zoom
            )
        )

    # ========================================================
    # STATUS
    # ========================================================

    def update_status(self, event=None):

        if not self.text:
            return

        content = self.text.get(
            "1.0",
            "end-1c"
        )

        words = len(
            re.findall(
                r"\S+",
                content
            )
        )

        characters = len(content)
        try:
            display_lines = self.text.count("1.0", "end-1c", "displaylines")[0]
        except (tk.TclError, TypeError, IndexError):
            display_lines = max(1, content.count("\n") + 1)
        try:
            line_height = max(1, self.text.dlineinfo("1.0")[3])
        except (TypeError, IndexError):
            line_height = max(12, int(self.font_size * 1.4))
        usable_height = max(1, self.PAGE_H - self.MARGIN_Y * 2)
        lines_per_page = max(1, usable_height // line_height)
        automatic_pages = max(1, math.ceil(display_lines / lines_per_page))
        manual_pages = content.count(self.PAGE_BREAK_TOKEN) + 1
        self.page_count = max(automatic_pages, manual_pages)

        self.word_status.configure(
            text=(
                f"{words} word"
                + (
                    "s"
                    if words != 1
                    else ""
                )
                + f" · {characters} characters"
            )
        )

        self.page_status.configure(
            text=(
                f"Page {self.page_count}"
                f" of {self.page_count}"
            )
        )

        self.zoom_status.configure(
            text=(
                f"{int(self.zoom * 100)}%"
            )
        )

    # ========================================================
    # KEYBOARD SHORTCUTS
    # ========================================================

    def bind_shortcuts(self):

        self.root.bind_all(
            "<Control-comma>",
            lambda event:
            self.open_constants_browser()
        )

        self.root.bind_all(
            "<Control-n>",
            lambda event:
            self.new_document()
        )

        self.root.bind_all(
            "<Control-o>",
            lambda event:
            self.open_document()
        )

        self.root.bind_all(
            "<Control-s>",
            lambda event:
            self.save_document()
        )

        self.root.bind_all(
            "<Control-Shift-S>",
            lambda event:
            self.save_as()
        )

        self.root.bind_all(
            "<Control-z>",
            lambda event:
            self.undo()
        )

        self.root.bind_all(
            "<Control-y>",
            lambda event:
            self.redo()
        )

        self.root.bind_all(
            "<Control-f>",
            lambda event:
            self.find_text()
        )

        self.root.bind_all(
            "<Control-h>",
            lambda event:
            self.replace_text()
        )

        self.root.bind_all(
            "<Control-b>",
            lambda event:
            self.bold()
        )

        self.root.bind_all(
            "<Control-i>",
            lambda event:
            self.italic()
        )

        self.root.bind_all(
            "<Control-u>",
            lambda event:
            self.underline()
        )

        self.root.bind_all(
            "<Control-period>",
            lambda event:
            self.open_picker()
        )

        self.root.bind_all(
            "<Control-m>",
            lambda event:
            self.pick_and_merge()
        )

        self.root.bind_all(
            "<Control-a>",
            lambda event:
            self.select_all()
        )

        b = self.root.bind_all

        b("<Control-a>", self.select_all)
        b("<Control-p>", self.print_document)
        b("<Control-k>", self.insert_hyperlink)
        b("<Control-Return>", self.page_break)

        b("<Control-l>", lambda: self.align("left"))
        b("<Control-e>", lambda: self.align("center"))
        b("<Control-r>", lambda: self.align("right"))
        b("<Control-j>", lambda: self.align("justify"))

        b("<Control-Shift-L>", self.bullet_list)
        b("<Control-Shift-N>", self.number_list)
        b("<Control-bracketright>", lambda: self.change_indent(20))
        b("<Control-bracketleft>", lambda: self.change_indent(-20))
        b("<Control-Shift-X>", self.strikethrough)

        b("<Control-equal>", lambda: self.set_zoom(self.zoom + 0.1))
        b("<Control-plus>", lambda: self.set_zoom(self.zoom + 0.1))
        b("<Control-minus>", lambda: self.set_zoom(self.zoom - 0.1))
        b("<Control-Key-0>", lambda: self.set_zoom(1.0))
        self.root.bind_all(
            "<Control-MouseWheel>",
            lambda e: (self.set_zoom(self.zoom + (0.1 if e.delta > 0 else -0.1)), "break")[1]
        )

        b("<Control-Shift-D>", self.toggle_dark_mode)
        b("<Alt-Shift-D>", self.insert_date)
        b("<Control-comma>", self.open_constants_browser)

        b("<F3>", self.find_next)
        b("<F11>", self.toggle_fullscreen)
        b("<Control-q>", self.on_close)



    def select_all(self):
        if self.has_editor():
            self.text.tag_add("sel", "1.0", "end-1c")
            self.text.mark_set("insert", "end-1c")
            self.text.focus_set()

    def find_next(self):
        if not self.has_editor():
            return
        if not self.last_find:
            return self.find_text()

        start = self.text.index("insert")
        found = (self.text.search(self.last_find, start, stopindex="end", nocase=True)
                 or self.text.search(self.last_find, "1.0", stopindex=start, nocase=True))
        if not found:
            return

        end = f"{found}+{len(self.last_find)}c"
        self.text.tag_remove("find_match", "1.0", "end")
        self.text.tag_add("find_match", found, end)
        self.text.mark_set("insert", end)
        self.text.see(found)

    def toggle_fullscreen(self):
        self.root.attributes("-fullscreen", not self.root.attributes("-fullscreen"))
        
    def on_close(self):

        if not self.modified:
            self.root.destroy()
            return

        answer = messagebox.askyesnocancel(
            "Unsaved Changes",
            "Save changes before exiting?"
        )

        if answer is None:
            return

        if answer:
            if self.save_document() is not True:
                return

        self.root.destroy()
    


# ============================================================
# START LUMINIA WORD
# ============================================================

if __name__ == "__main__":

    root = tk.Tk()

    app = LuminiaWord(
        root
    )

    root.mainloop()
