import os
import io
import json
import base64
import re
import datetime
import platform
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, colorchooser, simpledialog 
import tkinter.font as tkfont
# ============================================================
# OPTIONAL LIBRARIES
# ============================================================

try:
    from PIL import Image, ImageTk
    PIL_OK = True
except ImportError:
    PIL_OK = False

try:
    import matplotlib
    matplotlib.use("Agg")
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_agg import FigureCanvasAgg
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


# ============================================================
# CONSTANTS
# ============================================================

APP_NAME = "Luminia Word 8.2"

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
AUTOSAVE_DIR = os.path.join(BASE_DIR, "autosave")
os.makedirs(AUTOSAVE_DIR, exist_ok=True)

PAGE_W = 794
PAGE_H = 1123

DEFAULT_FONT = "Arial"
DEFAULT_SIZE = 12

LIGHT_APP = "#e9eaed"
DARK_APP = "#202124"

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




# ============================================================
# DOCUMENT MODEL
# ============================================================

class DocumentModel:

    def __init__(self):
        now = datetime.datetime.now().isoformat(timespec="seconds")

        self.title = "Untitled Document"
        self.author = ""
        self.subject = ""
        self.keywords = ""
        self.comments = ""

        self.created = now
        self.modified = now

        self.orientation = "portrait"

        self.margins = {
            "left": 70,
            "right": 70,
            "top": 70,
            "bottom": 70
        }

        self.header = ""
        self.footer = ""
        self.bookmarks = {}

    def touch(self):
        self.modified = datetime.datetime.now().isoformat(
            timespec="seconds"
        )


# ============================================================
# MAIN APP
# ============================================================

class LuminiaWord:

    def __init__(self, root):

        self.root = root

        self.root.title(APP_NAME)
        self.root.geometry("1280x850")
        self.root.minsize(900, 600)

        self.document = DocumentModel()

        self.current_file = None
        self.modified = False

        self.zoom = 1.0
        self.dark_mode = False

        self.editors = []
        self.pages = []

        self.tables = []
        self.images = []
        
        self.bookmarks=[]

        self.font_family = tk.StringVar(
            value=DEFAULT_FONT
        )

        self.font_size = tk.StringVar(
            value=str(DEFAULT_SIZE)
        )

        self.style_var = tk.StringVar(
            value="Normal"
        )

        self.status_var = tk.StringVar(
            value="Ready"
        )

        self.word_count_var = tk.StringVar(value="Words: 0")
        self.char_count_var = tk.StringVar(value="Chars: 0")
        self.para_count_var = tk.StringVar(value="Paragraphs: 0")

        self.page_var = tk.StringVar(
            value="Page 1"
        )

        # Build the controls before selecting the initial tab. The tab
        # callback needs both the ribbon and its page frames to exist.
        self.build_ribbon()
        self.build_tabs()
        self.build_workspace()
        self._ensure_page_container()
        self.build_statusbar()

        self.bind_shortcuts()

        self.create_page()

        self.root.protocol(
            "WM_DELETE_WINDOW",
            self.on_close
        )

        self.autosave()

        self.update_status()

    # ========================================================
    # FONT LIST
    # ========================================================

    def get_fonts(self):

       return [
    "Abadi MT Condensed Light",
    "Aharoni",
    "Aldhabi",
    "Andalé Mono",
    "Aparajita",
    "Aptos",
    "Aptos Display",
    "Aptos Mono",
    "Arabic Typesetting",
    "Arial",
    "Arial Black",
    "Arial Narrow",
    "Arial Rounded MT Bold",
    "Avantage",
    "BIZ UDGothic",
    "BIZ UDMincho",
    "Bahnschrift",
    "Baskerville Old Face",
    "Batang",
    "BatangChe",
    "Bauhaus 93",
    "Blackadder ITC",
    "Bodoni MT",
    "Book Antiqua",
    "Bookman Old Style",
    "Bookshelf Symbol 7",
    "Bradley Hand ITC",
    "Britannic Bold",
    "Broadway",
    "Browallia New",
    "BrowalliaUPC",
    "Brush Script MT",
    "Calibri",
    "Calibri Light",
    "Californian FB",
    "Calisto MT",
    "Cambria",
    "Cambria Math",
    "Candara",
    "Cascadia Code",
    "Cascadia Mono",
    "Castellar",
    "Centaur",
    "Century Gothic",
    "Century Schoolbook",
    "Chiller",
    "Colonna MT",
    "Comic Sans MS",
    "Consolas",
    "Constantia",
    "Cooper Black",
    "Copperplate Gothic Bold",
    "Corbel",
    "Cordia New",
    "CordiaUPC",
    "Courier New",
    "Curlz MT",
    "DFKai-SB",
    "DaunPenh",
    "David",
    "DengXian",
    "DilleniaUPC",
    "DokChampa",
    "Dotum",
    "DotumChe",
    "Ebrima",
    "Edwardian Script ITC",
    "Elephant",
    "Engravers MT",
    "Eras Bold ITC",
    "Estrangelo Edessa",
    "EucrosiaUPC",
    "Euphemia",
    "FangSong",
    "Felix Titling",
    "Footlight MT Light",
    "Forte",
    "Franka",
    "Franklin Gothic Medium",
    "FreesiaUPC",
    "Freestyle Script",
    "French Script MT",
    "Gabriola",
    "Gadugi",
    "Garamond",
    "Gautami",
    "Georgia",
    "Gigi",
    "Gill Sans MT",
    "Gisha",
    "Gloucester MT Extra Condensed",
    "Goudy Old Style",
    "Goudy Stout",
    "Gulim",
    "GulimChe",
    "Gungsuh",
    "GungsuhChe",
    "Haettenschweiler",
    "Harlow Solid Italic",
    "Harrington",
    "Helvetica",
    "High Tower Text",
    "HoloLens MDL2 Assets",
    "Impact",
    "Imprint MT Shadow",
    "Informal Roman",
    "Ink Free",
    "IrisUPC",
    "Iskoola Pota",
    "Javanese Text",
    "Jokerman",
    "Juice ITC",
    "KaiTi",
    "Kalinga",
    "Kartika",
    "Khmer UI",
    "KodchiangUPC",
    "Kokila",
    "Kunstler Script",
    "Lao UI",
    "Latha",
    "Leelawadee",
    "Leelawadee UI",
    "Levenim MT",
    "LilyUPC",
    "Lucida Bright",
    "Lucida Calligraphy",
    "Lucida Console",
    "Lucida Fax",
    "Lucida Handwriting",
    "Lucida Sans",
    "Lucida Sans Typewriter",
    "Lucida Sans Unicode",
    "MS Gothic",
    "MS Mincho",
    "MS PGothic",
    "MS PMincho",
    "MS Reference Sans Serif",
    "MS Reference Specialty",
    "MS Sans Serif",
    "MS Serif",
    "MS UI Gothic",
    "MT Extra",
    "Magneto",
    "Maiandra GD",
    "Malgun Gothic",
    "Mangal",
    "Marlett",
    "Matura MT Script Capitals",
    "Meiryo",
    "Meiryo UI",
    "Microsoft GothicNeo",
    "Microsoft Himalaya",
    "Microsoft JhengHei",
    "Microsoft JhengHei UI",
    "Microsoft New Tai Lue",
    "Microsoft PhagsPa",
    "Microsoft Sans Serif",
    "Microsoft Tai Le",
    "Microsoft Uighur",
    "Microsoft YaHei",
    "Microsoft YaHei UI",
    "Microsoft Yi Baiti",
    "MingLiU",
    "MingLiU-ExtB",
    "MingLiU_HKSCS",
    "MingLiU_HKSCS-ExtB",
    "Miriam",
    "Miriam Fixed",
    "Mistral",
    "Modern No. 20",
    "Mongolian Baiti",
    "Monospace",
    "MoolBoran",
    "Mv Boli",
    "Myanmar Text",
    "Narkisim",
    "Niagara Engraved",
    "Niagara Solid",
    "Nirmala UI",
    "Nyala",
    "Old English Text MT",
    "Onyx",
    "PMingLiU",
    "PMingLiU-ExtB",
    "Palatino Linotype",
    "Papyrus",
    "Parchment",
    "Perpetua",
    "Perpetua Titling MT",
    "Plantagenet Cherokee",
    "Playbill",
    "Poor Richard",
    "Pristina",
    "Rage Italic",
    "Ravie",
    "Rockwell",
    "Rod",
    "Sakkal Majalla",
    "Sanskrit Text",
    "Script MT Bold",
    "Segoe MDL2 Assets",
    "Segoe Print",
    "Segoe Script",
    "Segoe UI",
    "Segoe UI Emoji",
    "Segoe UI Historic",
    "Segoe UI Symbol",
    "Segoe UI Variable",
    "Shonar Bangla",
    "Showcard Gothic",
    "SimHei",
    "SimSun",
    "SimSun-ExtB",
    "Sitka Banner",
    "Sitka Display",
    "Sitka Heading",
    "Sitka Small",
    "Sitka Subheading",
    "Sitka Text",
    "Snap ITC",
    "Sylfaen",
    "Symbol",
    "Tahoma",
    "Times New Roman",
    "Traditional Arabic",
    "Trebuchet MS",
    "Tunga",
    "Tw Cen MT",
    "Urdu Typesetting",
    "Utsaah",
    "Vani",
    "Verdana",
    "Viner Hand ITC",
    "Vivaldi",
    "Vladimir Script",
    "Webdings",
    "Wide Latin",
    "Wingdings",
    "Wingdings 2",
    "Wingdings 3",
    "Yonin",
    "Yu Gothic",
    "Yu Gothic UI",
    "Yu Mincho"
]

    # ========================================================
    # MENU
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

        page = tk.Frame(
            self.ribbon,
            bg="white"
        )

        self.ribbon_pages["Home"] = page

        # Clipboard

        group = self.ribbon_group(
            page,
            "Clipboard"
        )

        self.ribbon_button(
            group,
            "Cut",
            self.cut
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "Copy",
            self.copy
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "Paste",
            self.paste
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        # History

        group = self.ribbon_group(
            page,
            "History"
        )

        self.ribbon_button(
            group,
            "Undo",
            self.undo
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "Redo",
            self.redo
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        # Font

        group = self.ribbon_group(
            page,
            "Font"
        )

        self.font_box = ttk.Combobox(
            group,
            values=sorted(
                tkfont.families(self.root)
            ),
            width=15,
            state="readonly"
        )

        self.font_box.set(
            self.font_family
        )

        self.font_box.pack(
            side="left",
            padx=3,
            pady=9
        )

        self.font_box.bind(
            "<<ComboboxSelected>>",
            self.change_font
        )

        self.size_box = ttk.Combobox(
            group,
            values=[
                str(x)
                for x in (
                    8, 9, 10, 11, 12,
                    14, 16, 18, 20,
                    24, 28, 32, 36,
                    48, 72
                )
            ],
            width=4,
            state="readonly"
        )

        self.size_box.set(
            str(self.font_size)
        )

        self.size_box.pack(
            side="left",
            padx=3,
            pady=9
        )

        self.size_box.bind(
            "<<ComboboxSelected>>",
            self.change_size
        )

        for name, command in (
            ("B", self.bold),
            ("I", self.italic),
            ("U", self.underline)
        ):

            self.ribbon_button(
                group,
                name,
                command,
                width=3
            ).pack(
                side="left",
                padx=1,
                pady=12
            )

        self.ribbon_button(
            group,
            "Text",
            self.choose_text_color,
            width=5
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "Highlight",
            self.choose_highlight,
            width=8
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        # Paragraph

        group = self.ribbon_group(
            page,
            "Paragraph"
        )

        for name, command in (
            ("Left", lambda: self.align("left")),
            ("Center", lambda: self.align("center")),
            ("Right", lambda: self.align("right")),
            ("Justify", lambda: self.align("justify")),
            ("Bullets", self.bullet_list),
            ("Numbers", self.number_list)
        ):

            self.ribbon_button(
                group,
                name,
                command,
                width=8
            ).pack(
                side="left",
                padx=2,
                pady=12
            )

        # Editing

        group = self.ribbon_group(
            page,
            "Editing"
        )

        self.ribbon_button(
            group,
            "Find",
            self.find_text
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "Replace",
            self.replace_text
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

    # ========================================================
    # INSERT RIBBON
    # ========================================================

    def build_insert_ribbon(self):

        page = tk.Frame(
            self.ribbon,
            bg="white"
        )

        self.ribbon_pages["Insert"] = page

        group = self.ribbon_group(
            page,
            "Pages"
        )

        self.ribbon_button(
            group,
            "Page Break",
            self.page_break,
            width=10
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        group = self.ribbon_group(
            page,
            "Items"
        )

        self.ribbon_button(
            group,
            "Date",
            self.insert_date
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "Image",
            self.insert_image
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "Table",
            self.insert_table
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        group = self.ribbon_group(
            page,
            "Symbols"
        )

        self.ribbon_button(
            group,
            "π",
            lambda: self.insert_text("π"),
            width=4
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "©",
            lambda: self.insert_text("©"),
            width=4
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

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
            self.set_a4,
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
            "Export DOCX",
            self.export_docx,
            width=11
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

    def _ensure_page_container(self):
        # The second workspace definition is the active one. Add the page
        # frame after it has created the canvas and scrollbars.
        self.page_container = tk.Frame(self.canvas, bg="#e9eaec")
        self.page_window = self.canvas.create_window(
            0, 0, anchor="nw", window=self.page_container
        )
        self.page_container.bind(
            "<Configure>",
            lambda event: self.canvas.configure(
                scrollregion=self.canvas.bbox("all")
            )
        )
        self.page_container.bind(
            "<Configure>",
            self._fit_page_container,
            add="+"
        )

    def _fit_page_container(self, event=None):
        if not hasattr(self, "canvas") or not hasattr(self, "page_container"):
            return
        self.canvas.itemconfigure(
            self.page_window,
            width=max(self.canvas.winfo_width(), int(PAGE_W * self.zoom))
        )
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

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

        page = tk.Frame(
            self.ribbon,
            bg="white"
        )

        self.ribbon_pages["Home"] = page

        # Clipboard

        group = self.ribbon_group(
            page,
            "Clipboard"
        )

        self.ribbon_button(
            group,
            "Cut",
            self.cut
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "Copy",
            self.copy
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "Paste",
            self.paste
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        # History

        group = self.ribbon_group(
            page,
            "History"
        )

        self.ribbon_button(
            group,
            "Undo",
            self.undo
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "Redo",
            self.redo
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        # Font

        group = self.ribbon_group(
            page,
            "Font"
        )

        self.font_box = ttk.Combobox(
            group,
            values=sorted(
                tkfont.families(self.root)
            ),
            width=15,
            state="readonly"
        )

        self.font_box.set(
            self.font_family
        )

        self.font_box.pack(
            side="left",
            padx=3,
            pady=9
        )

        self.font_box.bind(
            "<<ComboboxSelected>>",
            self.change_font
        )

        self.size_box = ttk.Combobox(
            group,
            values=[
                str(x)
                for x in (
                    8, 9, 10, 11, 12,
                    14, 16, 18, 20,
                    24, 28, 32, 36,
                    48, 72
                )
            ],
            width=4,
            state="readonly"
        )

        self.size_box.set(
            str(self.font_size)
        )

        self.size_box.pack(
            side="left",
            padx=3,
            pady=9
        )

        self.size_box.bind(
            "<<ComboboxSelected>>",
            self.change_size
        )

        for name, command in (
            ("B", self.bold),
            ("I", self.italic),
            ("U", self.underline)
        ):

            self.ribbon_button(
                group,
                name,
                command,
                width=3
            ).pack(
                side="left",
                padx=1,
                pady=12
            )

        self.ribbon_button(
            group,
            "Text",
            self.choose_text_color,
            width=5
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "Highlight",
            self.choose_highlight,
            width=8
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        # Paragraph

        group = self.ribbon_group(
            page,
            "Paragraph"
        )

        for name, command in (
            ("Left", lambda: self.align("left")),
            ("Center", lambda: self.align("center")),
            ("Right", lambda: self.align("right")),
            ("Justify", lambda: self.align("justify")),
            ("Bullets", self.bullet_list),
            ("Numbers", self.number_list)
        ):

            self.ribbon_button(
                group,
                name,
                command,
                width=8
            ).pack(
                side="left",
                padx=2,
                pady=12
            )

        # Editing

        group = self.ribbon_group(
            page,
            "Editing"
        )

        self.ribbon_button(
            group,
            "Find",
            self.find_text
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "Replace",
            self.replace_text
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

    # ========================================================
    # INSERT RIBBON
    # ========================================================

    def build_insert_ribbon(self):

        page = tk.Frame(
            self.ribbon,
            bg="white"
        )

        self.ribbon_pages["Insert"] = page

        group = self.ribbon_group(
            page,
            "Pages"
        )

        self.ribbon_button(
            group,
            "Page Break",
            self.page_break,
            width=10
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        group = self.ribbon_group(
            page,
            "Items"
        )

        self.ribbon_button(
            group,
            "Date",
            self.insert_date
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "Image",
            self.insert_image
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "Table",
            self.insert_table
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        group = self.ribbon_group(
            page,
            "Symbols"
        )

        self.ribbon_button(
            group,
            "π",
            lambda: self.insert_text("π"),
            width=4
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

        self.ribbon_button(
            group,
            "©",
            lambda: self.insert_text("©"),
            width=4
        ).pack(
            side="left",
            padx=2,
            pady=12
        )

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
            self.set_a4,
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
            "Export DOCX",
            self.export_docx,
            width=11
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
    # SHORTCUTS
    # ========================================================

    def bind_shortcuts(self):

        shortcuts = {
            "<Control-s>": self.save_document,
            "<Control-o>": self.open_document,
            "<Control-n>": self.new_document,
            "<Control-f>": self.find_replace,
            "<Control-z>": self.undo,
            "<Control-y>": self.redo,
            "<Control-x>": self.cut,
            "<Control-c>": self.copy,
            "<Control-v>": self.paste,
            "<Control-a>": self.select_all,
            "<Control-b>": lambda: self.toggle_tag("bold"),
            "<Control-i>": lambda: self.toggle_tag("italic"),
            "<Control-u>": lambda: self.toggle_tag("underline"),
        }

        for key, command in shortcuts.items():

            self.root.bind(
                key,
                lambda event, cmd=command: (
                    cmd(),
                    "break"
                )[1]
            )

        self.root.bind(
            "<Control-Shift-S>",
            lambda e: (
                self.save_as(),
                "break"
            )[1]
        )

    # ========================================================
    # PAGE CREATION
    # ========================================================

    def create_page(self, page_data=None):

        wrapper = tk.Frame(
            self.page_container,
            bg="#c5c7ca",
            padx=12,
            pady=12
        )

        wrapper.pack(
            pady=10
        )

        page = tk.Frame(
            wrapper,
            bg="white",
            width=int(PAGE_W * self.zoom),
            height=int(PAGE_H * self.zoom),
            bd=1,
            relief="solid"
        )

        page.pack()

        page.pack_propagate(False)

        editor = tk.Text(
            page,
            wrap="word",
            undo=True,
            maxundo=-1,
            font=(
                DEFAULT_FONT,
                DEFAULT_SIZE
            ),
            bg="white",
            fg="#202124",
            insertbackground="#202124",
            relief="flat",
            bd=0,
            padx=70,
            pady=70,
            spacing1=0,
            spacing2=0,
            spacing3=0
        )

        editor.pack(
            fill="both",
            expand=True
        )

        self.configure_tags(
            editor
        )

        editor.bind(
            "<KeyRelease>",
            lambda e: self.on_text_change()
        )

        editor.bind(
            "<Button-1>",
            lambda e, ed=editor: self.focus_page(ed)
        )

        editor.bind(
            "<FocusIn>",
            lambda e, ed=editor: self.focus_page(ed)
        )

        self.pages.append(page)
        self.editors.append(editor)

        if page_data:

            self.restore_editor(
                editor,
                page_data
            )

        self.update_page_indicator()
        self.update_live_counts()

        return editor

    # ========================================================
    # TAGS
    # ========================================================

    def configure_tags(self, editor):

        editor.tag_configure(
            "bold",
            font=(DEFAULT_FONT, DEFAULT_SIZE, "bold")
        )

        editor.tag_configure(
            "italic",
            font=(DEFAULT_FONT, DEFAULT_SIZE, "italic")
        )

        editor.tag_configure(
            "underline",
            underline=True
        )

        editor.tag_configure(
            "strike",
            overstrike=True
        )

        editor.tag_configure(
            "sup",
            offset=5,
            font=(DEFAULT_FONT, 8)
        )

        editor.tag_configure(
            "sub",
            offset=-5,
            font=(DEFAULT_FONT, 8)
        )

        editor.tag_configure(
            "title",
            font=(DEFAULT_FONT, 30, "bold"),
            spacing3=18
        )

        editor.tag_configure(
            "subtitle",
            font=(DEFAULT_FONT, 18),
            spacing3=12
        )

        editor.tag_configure(
            "heading1",
            font=(DEFAULT_FONT, 22, "bold"),
            spacing1=10,
            spacing3=8
        )

        editor.tag_configure(
            "heading2",
            font=(DEFAULT_FONT, 18, "bold"),
            spacing1=8,
            spacing3=6
        )

        editor.tag_configure(
            "heading3",
            font=(DEFAULT_FONT, 15, "bold"),
            spacing1=6,
            spacing3=5
        )

        editor.tag_configure(
            "heading4",
            font=(DEFAULT_FONT, 13, "bold"),
            spacing1=5,
            spacing3=4
        )

        editor.tag_configure(
            "quote",
            font=(DEFAULT_FONT, 12, "italic"),
            lmargin1=30,
            lmargin2=45,
            foreground="#666666"
        )

        editor.tag_configure(
            "caption",
            font=(DEFAULT_FONT, 10, "italic"),
            foreground="#666666"
        )

        # IMPORTANT:
        # Tkinter accepts ONLY left, center and right.
        # "justify" is NOT a valid Tkinter Text tag value.
        editor.tag_configure(
            "align_left",
            justify="left"
        )

        editor.tag_configure(
            "align_center",
            justify="center"
        )

        editor.tag_configure(
            "align_right",
            justify="right"
        )

        editor.tag_configure(
            "bullet",
            lmargin1=25,
            lmargin2=45
        )

        editor.tag_configure(
            "numbered",
            lmargin1=25,
            lmargin2=45
        )

        editor.tag_configure(
            "hyperlink",
            foreground="#1a73e8",
            underline=True
        )

    # ========================================================
    # FOCUS
    # ========================================================

    def focus_page(self, editor):

        try:

            index = self.editors.index(
                editor
            )

            self.page_var.set(
                f"Page {index + 1}"
            )

        except Exception:
            pass

    def current_editor(self):

        focused = self.root.focus_get()

        for editor in self.editors:

            if focused == editor:
                return editor

        if self.editors:
            return self.editors[0]

        return None

    # ========================================================
    # CHANGE TRACKING
    # ========================================================

    def on_text_change(self):

        self.modified = True

        self.document.touch()

        self.update_status()

    def update_status(self):

        self.update_live_counts()

    def update_live_counts(self, event=None):

        total_chars = 0
        total_words = 0
        total_paragraphs = 0

        for editor in self.editors:
            text = editor.get("1.0", "end-1c")
            total_chars += len(text)
            total_words += len(re.findall(r"\b\w+\b", text))
            if text.strip():
                total_paragraphs += sum(
                    1 for paragraph in text.split("\n")
                    if paragraph.strip()
                )

        self.char_count_var.set(f"Chars: {total_chars}")
        self.word_count_var.set(f"Words: {total_words}")
        self.para_count_var.set(f"Paragraphs: {total_paragraphs}")
        if hasattr(self, "word_status"):
            self.word_status.configure(text=f"{total_words} words · {total_chars} characters")
        if hasattr(self, "zoom_status"):
            self.zoom_status.configure(text=f"{int(self.zoom * 100)}%")
        if hasattr(self, "page_status"):
            self.page_status.configure(
                text=f"Page {len(self.editors)} of {max(1, len(self.editors))}"
            )

    def update_page_indicator(self):

        self.page_var.set(
            f"Page {len(self.editors)}"
        )

    # ========================================================
    # EDITING
    # ========================================================

    def undo(self):

        editor = self.current_editor()

        if editor:

            try:
                editor.edit_undo()
                self.on_text_change()
            except tk.TclError:
                pass

    def redo(self):

        editor = self.current_editor()

        if editor:

            try:
                editor.edit_redo()
                self.on_text_change()
            except tk.TclError:
                pass

    def cut(self):

        editor = self.current_editor()

        if editor:
            editor.event_generate("<<Cut>>")
            self.on_text_change()

    def copy(self):

        editor = self.current_editor()

        if editor:
            editor.event_generate("<<Copy>>")

    def paste(self):

        editor = self.current_editor()

        if editor:
            editor.event_generate("<<Paste>>")
            self.on_text_change()

    def select_all(self):

        editor = self.current_editor()

        if editor:

            editor.tag_add(
                "sel",
                "1.0",
                "end-1c"
            )

    # ========================================================
    # SELECTION
    # ========================================================

    def has_selection(self, editor):

        try:
            return bool(
                editor.tag_ranges("sel")
            )
        except Exception:
            return False

    # ========================================================
    # FORMATTING
    # ========================================================

    def toggle_tag(self, tag):

        editor = self.current_editor()

        if not editor or not self.has_selection(editor):
            return

        start = "sel.first"
        end = "sel.last"

        active = False

        ranges = editor.tag_ranges(tag)

        for i in range(
            0,
            len(ranges),
            2
        ):

            a = ranges[i]
            b = ranges[i + 1]

            if (
                editor.compare(a, "<=", start)
                and
                editor.compare(b, ">=", end)
            ):

                active = True
                break

        if active:

            editor.tag_remove(
                tag,
                start,
                end
            )

        else:

            editor.tag_add(
                tag,
                start,
                end
            )

        self.on_text_change()

    def apply_font(self):

        editor = self.current_editor()

        if not editor or not self.has_selection(editor):
            return

        font = self.font_family.get()

        tag = (
            "font_"
            + re.sub(
                r"[^A-Za-z0-9_]",
                "_",
                font
            )
        )

        editor.tag_configure(
            tag,
            font=(
                font,
                DEFAULT_SIZE
            )
        )

        editor.tag_add(
            tag,
            "sel.first",
            "sel.last"
        )

        self.on_text_change()

    def apply_size(self):

        editor = self.current_editor()

        if not editor or not self.has_selection(editor):
            return

        try:
            size = int(
                self.font_size.get()
            )
        except ValueError:
            return

        tag = f"size_{size}"

        editor.tag_configure(
            tag,
            font=(
                self.font_family.get(),
                size
            )
        )

        editor.tag_add(
            tag,
            "sel.first",
            "sel.last"
        )

        self.on_text_change()

    def change_font_size(self, amount):

        try:
            size = int(
                self.font_size.get()
            )
        except ValueError:
            size = 12

        size += amount * 2

        size = max(
            6,
            min(
                96,
                size
            )
        )

        self.font_size.set(
            str(size)
        )

        self.apply_size()

    def text_color(self):

        editor = self.current_editor()

        if not editor or not self.has_selection(editor):
            return

        result = colorchooser.askcolor(
            title="Text Color"
        )

        if not result or not result[1]:
            return

        color = result[1]

        tag = "color_" + color.replace(
            "#",
            ""
        )

        editor.tag_configure(
            tag,
            foreground=color
        )

        editor.tag_add(
            tag,
            "sel.first",
            "sel.last"
        )

        self.on_text_change()

    def highlight(self):

        editor = self.current_editor()

        if not editor or not self.has_selection(editor):
            return

        result = colorchooser.askcolor(
            title="Highlight Color"
        )

        if not result or not result[1]:
            return

        color = result[1]

        tag = "highlight_" + color.replace(
            "#",
            ""
        )

        editor.tag_configure(
            tag,
            background=color
        )

        editor.tag_add(
            tag,
            "sel.first",
            "sel.last"
        )

        self.on_text_change()

    def clear_formatting(self):

        editor = self.current_editor()

        if not editor or not self.has_selection(editor):
            return

        start = "sel.first"
        end = "sel.last"

        for tag in editor.tag_names():

            if tag != "sel":

                try:

                    editor.tag_remove(
                        tag,
                        start,
                        end
                    )

                except Exception:
                    pass

        self.on_text_change()

    # ========================================================
    # STYLES
    # ========================================================

    def apply_style(self, style):

        editor = self.current_editor()

        if not editor:
            return

        if self.has_selection(editor):

            start = "sel.first"
            end = "sel.last"

        else:

            start = "insert linestart"
            end = "insert lineend"

        mapping = {
            "Title": "title",
            "Subtitle": "subtitle",
            "Heading 1": "heading1",
            "Heading 2": "heading2",
            "Heading 3": "heading3",
            "Heading 4": "heading4",
            "Quote": "quote",
            "Caption": "caption"
        }

        tag = mapping.get(
            style
        )

        if tag:

            editor.tag_add(
                tag,
                start,
                end
            )

        self.style_var.set(
            style
        )

        self.on_text_change()

    # ========================================================
    # ALIGNMENT
    # ========================================================

    def align(self, alignment):

        editor = self.current_editor()

        if not editor:
            return

        # Tkinter Text does not support full "justify".
        # We safely map it to left instead of crashing.
        if alignment == "justify":
            alignment = "left"

        if alignment not in (
            "left",
            "center",
            "right"
        ):
            return

        if self.has_selection(editor):

            start = "sel.first linestart"
            end = "sel.last lineend"

        else:

            start = "insert linestart"
            end = "insert lineend"

        # Remove other alignment tags first.
        for old in (
            "align_left",
            "align_center",
            "align_right"
        ):

            editor.tag_remove(
                old,
                start,
                end
            )

        tag = f"align_{alignment}"

        editor.tag_add(
            tag,
            start,
            end
        )

        self.on_text_change()

    # ========================================================
    # LISTS
    # ========================================================

    def prefix_lines(self, prefix):

        editor = self.current_editor()

        if not editor:
            return

        if self.has_selection(editor):

            first = int(
                editor.index(
                    "sel.first"
                ).split(".")[0]
            )

            last = int(
                editor.index(
                    "sel.last"
                ).split(".")[0]
            )

        else:

            first = int(
                editor.index(
                    "insert"
                ).split(".")[0]
            )

            last = first

        for line in range(
            first,
            last + 1
        ):

            editor.insert(
                f"{line}.0",
                prefix
            )

        self.on_text_change()

    def bullet_list(self):

        self.prefix_lines(
            "• "
        )

    def numbered_list(self):

        editor = self.current_editor()

        if not editor:
            return

        if self.has_selection(editor):

            first = int(
                editor.index(
                    "sel.first"
                ).split(".")[0]
            )

            last = int(
                editor.index(
                    "sel.last"
                ).split(".")[0]
            )

        else:

            first = int(
                editor.index(
                    "insert"
                ).split(".")[0]
            )

            last = first

        number = 1

        for line in range(
            first,
            last + 1
        ):

            editor.insert(
                f"{line}.0",
                f"{number}. "
            )

            number += 1

        self.on_text_change()

    def indent(self):

        self.prefix_lines(
            "    "
        )

    def outdent(self):

        editor = self.current_editor()

        if not editor:
            return

        if self.has_selection(editor):

            first = int(
                editor.index(
                    "sel.first"
                ).split(".")[0]
            )

            last = int(
                editor.index(
                    "sel.last"
                ).split(".")[0]
            )

        else:

            first = int(
                editor.index(
                    "insert"
                ).split(".")[0]
            )

            last = first

        for line in range(
            first,
            last + 1
        ):

            start = f"{line}.0"
            text = editor.get(
                start,
                f"{line}.4"
            )

            if text == "    ":

                editor.delete(
                    start,
                    f"{line}.4"
                )

        self.on_text_change()

    def line_spacing(self):

        editor = self.current_editor()

        if not editor:
            return

        value = simpledialog.askinteger(
            "Line Spacing",
            "Enter spacing:",
            initialvalue=4,
            minvalue=0,
            maxvalue=100
        )

        if value is None:
            return

        tag = f"line_spacing_{value}"

        editor.tag_configure(
            tag,
            spacing2=value
        )

        if self.has_selection(editor):

            editor.tag_add(
                tag,
                "sel.first",
                "sel.last"
            )

        else:

            editor.tag_add(
                tag,
                "insert linestart",
                "insert lineend"
            )

        self.on_text_change()

    def paragraph_spacing(self):

        editor = self.current_editor()

        if not editor:
            return

        value = simpledialog.askinteger(
            "Paragraph Spacing",
            "Enter space after paragraph:",
            initialvalue=8,
            minvalue=0,
            maxvalue=100
        )

        if value is None:
            return

        tag = f"paragraph_spacing_{value}"

        editor.tag_configure(
            tag,
            spacing3=value
        )

        if self.has_selection(editor):

            editor.tag_add(
                tag,
                "sel.first",
                "sel.last"
            )

        else:

            editor.tag_add(
                tag,
                "insert linestart",
                "insert lineend"
            )

        self.on_text_change()

    # ========================================================
    # INSERT DATE / LINE / PAGE
    # ========================================================

    def insert_datetime(self):

        editor = self.current_editor()

        if editor:

            editor.insert(
                "insert",
                datetime.datetime.now().strftime(
                    "%d/%m/%Y %H:%M"
                )
            )

            self.on_text_change()

    def insert_line(self):

        editor = self.current_editor()

        if editor:

            editor.insert(
                "insert",
                "\n" + ("─" * 70) + "\n"
            )

            self.on_text_change()

    def insert_page_number(self):

        editor = self.current_editor()

        if editor:

            number = (
                self.editors.index(editor)
                + 1
            )

            editor.insert(
                "insert",
                str(number)
            )

            self.on_text_change()

    # ========================================================
    # IMAGE
    # ========================================================

    def _embed_image_bytes(
        self,
        editor,
        image_bytes,
        target_width_px=520
    ):

        if not PIL_OK:

            messagebox.showerror(
                "Pillow Required",
                "Install Pillow:\n\n"
                "py -3.13 -m pip install pillow"
            )

            return None

        try:

            image = Image.open(
                io.BytesIO(image_bytes)
            )

            original_w, original_h = image.size

            if original_w > target_width_px:

                ratio = (
                    target_width_px
                    / original_w
                )

                image = image.resize(
                    (
                        target_width_px,
                        int(
                            original_h * ratio
                        )
                    ),
                    Image.LANCZOS
                )

            photo = ImageTk.PhotoImage(
                image
            )

            editor.image_create(
                "insert",
                image=photo
            )

            editor.insert(
                "insert",
                "\n"
            )

            if not hasattr(
                editor,
                "_luminia_images"
            ):

                editor._luminia_images = []

            editor._luminia_images.append(
                photo
            )

            record = {
                "page": self.editors.index(editor),
                "data": base64.b64encode(
                    image_bytes
                ).decode("ascii"),
                "width": target_width_px
            }

            self.images.append(
                record
            )

            self.on_text_change()

            return record

        except Exception as e:

            messagebox.showerror(
                "Image Error",
                str(e)
            )

            return None

    def insert_image(self):

        editor = self.current_editor()

        if not editor:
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

            with open(
                path,
                "rb"
            ) as f:

                data = f.read()

            self._embed_image_bytes(
                editor,
                data
            )

            self.status_var.set(
                "Image inserted."
            )

        except Exception as e:

            messagebox.showerror(
                "Image Error",
                str(e)
            )

    # ========================================================
    # CHART
    # ========================================================

    def insert_chart(self):

        editor = self.current_editor()

        if not editor:
            return

        if not MATPLOTLIB_OK:

            messagebox.showerror(
                "Matplotlib Required",
                "Install matplotlib:\n\n"
                "py -3.13 -m pip install matplotlib"
            )

            return

        title = simpledialog.askstring(
            "Chart",
            "Chart title:",
            initialvalue="Sales Performance"
        )

        if not title:
            return

        labels_raw = simpledialog.askstring(
            "Chart",
            "Labels separated by commas:",
            initialvalue="Q1,Q2,Q3,Q4"
        )

        if not labels_raw:
            return

        values_raw = simpledialog.askstring(
            "Chart",
            "Values separated by commas:",
            initialvalue="120,180,240,310"
        )

        if not values_raw:
            return

        try:

            labels = [
                x.strip()
                for x in labels_raw.split(",")
            ]

            values = [
                float(x.strip())
                for x in values_raw.split(",")
            ]

            if len(labels) != len(values):
                raise ValueError(
                    "Labels and values must have the same count."
                )

            if len(labels) == 0:
                raise ValueError(
                    "No data entered."
                )

        except Exception as e:

            messagebox.showerror(
                "Chart Data Error",
                str(e)
            )

            return

        try:

            fig = Figure(
                figsize=(6, 3.8),
                dpi=100
            )

            ax = fig.add_subplot(111)

            bars = ax.bar(
                labels,
                values,
                color="#1a73e8",
                edgecolor="#1557b0"
            )

            ax.set_title(
                title,
                fontsize=14,
                fontweight="bold"
            )

            ax.grid(
                axis="y",
                linestyle="--",
                alpha=0.35
            )

            for bar in bars:

                height = bar.get_height()

                ax.annotate(
                    f"{height:g}",
                    (
                        bar.get_x()
                        + bar.get_width() / 2,
                        height
                    ),
                    xytext=(0, 4),
                    textcoords="offset points",
                    ha="center",
                    va="bottom",
                    fontsize=9
                )

            fig.tight_layout()

            buffer = io.BytesIO()

            canvas = FigureCanvasAgg(
                fig
            )

            canvas.print_png(
                buffer
            )

            data = buffer.getvalue()

            buffer.close()

            self._embed_image_bytes(
                editor,
                data,
                520
            )

            self.status_var.set(
                "Chart inserted."
            )

        except Exception as e:

            messagebox.showerror(
                "Chart Error",
                str(e)
            )

    # ========================================================
    # TABLE
    # ========================================================

    def insert_table(self):

        editor = self.current_editor()

        if not editor:
            return

        rows = simpledialog.askinteger(
            "Insert Table",
            "Rows:",
            initialvalue=3,
            minvalue=1,
            maxvalue=20
        )

        if rows is None:
            return

        cols = simpledialog.askinteger(
            "Insert Table",
            "Columns:",
            initialvalue=3,
            minvalue=1,
            maxvalue=10
        )

        if cols is None:
            return

        values = [
            [
                ""
                for _ in range(cols)
            ]
            for _ in range(rows)
        ]

        self.create_table(
            editor,
            rows,
            cols,
            values
        )

    def create_table(
        self,
        editor,
        rows,
        cols,
        values
    ):

        frame = tk.Frame(
            editor,
            bg="#777777",
            bd=1,
            relief="solid"
        )

        entries = []

        for r in range(rows):

            row = []

            for c in range(cols):

                entry = tk.Entry(
                    frame,
                    width=14,
                    relief="flat",
                    bd=0,
                    font=(
                        self.font_family.get(),
                        10
                    ),
                    bg="white",
                    fg="#202124"
                )

                try:
                    value = values[r][c]
                except Exception:
                    value = ""

                entry.insert(
                    0,
                    value
                )

                entry.grid(
                    row=r,
                    column=c,
                    padx=1,
                    pady=1,
                    sticky="nsew"
                )

                frame.grid_rowconfigure(
                    r,
                    weight=1
                )

                frame.grid_columnconfigure(
                    c,
                    weight=1
                )

                entry.bind(
                    "<KeyRelease>",
                    lambda e: self.on_text_change()
                )

                row.append(
                    entry
                )

            entries.append(
                row
            )

        editor.window_create(
            "insert",
            window=frame
        )

        editor.insert(
            "insert",
            "\n"
        )

        record = {
            "page": self.editors.index(editor),
            "rows": rows,
            "cols": cols,
            "values": values,
            "entries": entries,
            "frame": frame
        }

        self.tables.append(
            record
        )

        self.on_text_change()

        self.status_var.set(
            f"Table inserted: {rows} × {cols}"
        )

    def serialize_tables(self):

        result = []

        for table in self.tables:

            values = []

            for row in table["entries"]:

                values.append(
                    [
                        entry.get()
                        for entry in row
                    ]
                )

            result.append(
                {
                    "page": table["page"],
                    "rows": table["rows"],
                    "cols": table["cols"],
                    "values": values
                }
            )

        return result
    
    #=======================================================
    # BOOKMARK
    #=======================================================
    
    def get_current_page_and_editor(self):
        """Helper to find which page/editor currently has focus."""
        for i, editor in enumerate(self.editors):
            if self.root.focus_get() == editor:
                return i, editor
        # Fallback to the last page if none are explicitly focused
        if self.editors:
            return len(self.editors) - 1, self.editors[-1]
        return None, None

    def add_bookmark(self):
        """Captures the selected text or cursor position as a named bookmark."""
        page_idx, editor = self.get_current_page_and_editor()
        if editor is None:
            messagebox.showwarning("Bookmark Error", "No active page found to place a bookmark.")
            return

        # Prompt the user for a unique bookmark label
        name = simpledialog.askstring("New Bookmark", "Enter a name for this bookmark:")
        if not name:
            return
            
        name = name.strip()
        if not name:
            messagebox.showerror("Error", "Bookmark name cannot be empty.")
            return

        # Get the exact cursor position index in the active Text widget
        cursor_pos = editor.index(tk.INSERT)

        # Save to the document model data
        self.document.bookmarks[name] = {
            "page": page_idx,
            "index": cursor_pos
        }
        self.modified = True
        self.update_status()
        messagebox.showinfo("Success", f"Bookmark '{name}' added successfully!")

    def go_to_bookmark(self):
        """Open the bookmark list so the user can navigate to a saved bookmark."""
        self.show_bookmarks_manager()

    def show_bookmarks_manager(self):
        """Opens a quick window listing all bookmarks for rapid navigation."""
        if not self.document.bookmarks:
            messagebox.showinfo("Bookmarks", "No bookmarks found in this document.")
            return

        # Create management pop-up window
        bm_win = tk.Toplevel(self.root)
        bm_win.title("Navigate Bookmarks")
        bm_win.geometry("350x400")
        bm_win.transient(self.root)
        bm_win.grab_set()

        # Listbox layout to showcase bookmark entries
        lb = tk.Listbox(bm_win, font=("Segoe UI", 10))
        lb.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        for name in self.document.bookmarks.keys():
            lb.insert(tk.END, name)

        def jump_to_selected():
            selection = lb.curselection()
            if not selection:
                return
            name = lb.get(selection[0])
            data = self.document.bookmarks[name]
            
            page_idx = data["page"]
            text_idx = data["index"]

            # Ensure target page exists and shift focus
            if page_idx < len(self.editors):
                target_editor = self.editors[page_idx]
                target_editor.focus_set()
                target_editor.mark_set(tk.INSERT, text_idx)
                target_editor.see(tk.INSERT)
                bm_win.destroy()
            else:
                messagebox.showerror("Error", "The page this bookmark belonged to no longer exists.")

        def delete_selected():
            selection = lb.curselection()
            if not selection:
                return
            name = lb.get(selection[0])
            if messagebox.askyesno("Delete", f"Remove bookmark '{name}'?"):
                del self.document.bookmarks[name]
                lb.delete(selection[0])
                self.modified = True

        # Action Buttons configuration panel
        btn_frame = ttk.Frame(bm_win)
        btn_frame.pack(fill=tk.X, padx=10, pady=(0, 10))

        ttk.Button(btn_frame, text="Jump To", command=jump_to_selected).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_frame, text="Delete", command=delete_selected).pack(side=tk.RIGHT, padx=2)


    # ========================================================
    # HYPERLINK
    # ========================================================

    def insert_hyperlink(self):

        editor = self.current_editor()

        if not editor:
            return

        url = simpledialog.askstring(
            "Hyperlink",
            "URL:"
        )

        if not url:
            return

        text = simpledialog.askstring(
            "Hyperlink",
            "Display text:",
            initialvalue=url
        )

        if not text:
            return

        start = editor.index(
            "insert"
        )

        editor.insert(
            "insert",
            text
        )

        end = editor.index(
            "insert"
        )

        tag = "link_" + str(
            abs(hash(url))
        )

        editor.tag_configure(
            tag,
            foreground="#1a73e8",
            underline=True
        )

        editor.tag_add(
            tag,
            start,
            end
        )

        editor.tag_bind(
            tag,
            "<Button-1>",
            lambda e, u=url: self.open_url(u)
        )

        self.on_text_change()

    def open_url(self, url):

        import webbrowser

        try:
            webbrowser.open(url)
        except Exception:
            pass

    # ========================================================
    # PAGE BREAK
    # ========================================================

    def page_break(self):

        editor = self.current_editor()

        if not editor:
            return

        editor.insert(
            "insert",
            "\n"
        )

        new_editor = self.create_page()

        new_editor.focus_set()

        self.on_text_change()

    # ========================================================
    # FIND / REPLACE
    # ========================================================

    def find_replace(self):

        window = tk.Toplevel(
            self.root
        )

        window.title(
            "Find / Replace"
        )

        window.geometry(
            "430x210"
        )

        window.transient(
            self.root
        )

        tk.Label(
            window,
            text="Find"
        ).pack(
            pady=(15, 3)
        )

        find_entry = tk.Entry(
            window,
            width=45
        )

        find_entry.pack()

        tk.Label(
            window,
            text="Replace with"
        ).pack(
            pady=(10, 3)
        )

        replace_entry = tk.Entry(
            window,
            width=45
        )

        replace_entry.pack()

        def replace_all():

            old = find_entry.get()
            new = replace_entry.get()

            if not old:
                return

            total = 0

            for editor in self.editors:

                text = editor.get(
                    "1.0",
                    "end-1c"
                )

                total += text.count(
                    old
                )

                editor.delete(
                    "1.0",
                    "end"
                )

                editor.insert(
                    "1.0",
                    text.replace(
                        old,
                        new
                    )
                )

            self.on_text_change()

            messagebox.showinfo(
                "Replace",
                f"Replaced {total} occurrence(s)."
            )

        tk.Button(
            window,
            text="Replace All",
            command=replace_all
        ).pack(
            pady=18
        )

    # Button handlers used by the ribbon.
    def insert_text(self, value):
        editor = self.current_editor()
        if editor is not None:
            editor.insert(tk.INSERT, value)
            self.on_text_change()

    def insert_date(self):
        self.insert_datetime()

    def choose_text_color(self):
        self.text_color()

    def choose_highlight(self):
        self.highlight()

    def find_text(self):
        editor = self.current_editor()
        if editor is None:
            return
        query = simpledialog.askstring("Find", "Find text:", parent=self.root)
        if not query:
            return
        start = editor.index(tk.INSERT)
        found = editor.search(query, start, stopindex=tk.END, nocase=True)
        if not found:
            found = editor.search(query, "1.0", stopindex=start, nocase=True)
        editor.tag_remove("sel", "1.0", tk.END)
        if found:
            end = f"{found}+{len(query)}c"
            editor.tag_add("sel", found, end)
            editor.mark_set(tk.INSERT, end)
            editor.see(found)
        else:
            messagebox.showinfo("Find", f'Could not find "{query}".', parent=self.root)

    def replace_text(self):
        editor = self.current_editor()
        if editor is None:
            return
        old = simpledialog.askstring("Replace", "Find:", parent=self.root)
        if not old:
            return
        new = simpledialog.askstring("Replace", "Replace with:", parent=self.root)
        if new is None:
            return
        start = "1.0"
        count = 0
        while True:
            found = editor.search(old, start, stopindex=tk.END, nocase=False)
            if not found:
                break
            end = f"{found}+{len(old)}c"
            editor.delete(found, end)
            editor.insert(found, new)
            start = f"{found}+{len(new)}c"
            count += 1
        if count:
            self.on_text_change()
        messagebox.showinfo("Replace", f"Replaced {count} occurrence(s).", parent=self.root)

    def set_a4(self):
        self.document.orientation = "portrait"
        self.set_zoom(self.zoom)
        self.status_var.set("Page size: A4 portrait")

    def normal_margins(self):
        self.document.margins = {"left": 70, "right": 70, "top": 70, "bottom": 70}
        self.status_var.set("Normal margins applied")
        self.on_text_change()

    def change_indent(self, amount):
        editor = self.current_editor()
        if editor is None:
            return
        if not hasattr(self, "paragraph_indent"):
            self.paragraph_indent = 0
        self.paragraph_indent = max(0, self.paragraph_indent + amount)
        first = editor.index("sel.first linestart") if self.has_selection(editor) else editor.index("insert linestart")
        last = editor.index("sel.last lineend") if self.has_selection(editor) else editor.index("insert lineend")
        tag = f"indent_{self.paragraph_indent}"
        editor.tag_configure(tag, lmargin1=self.paragraph_indent, lmargin2=self.paragraph_indent)
        for old_tag in editor.tag_names():
            if old_tag.startswith("indent_"):
                editor.tag_remove(old_tag, first, last)
        editor.tag_add(tag, first, last)
        self.on_text_change()

    def fit_page(self):
        self.root.update_idletasks()
        available_w = max(200, self.canvas.winfo_width() - 50)
        available_h = max(200, self.canvas.winfo_height() - 50)
        self.set_zoom(min(available_w / PAGE_W, available_h / PAGE_H))

    def fit_width(self):
        self.root.update_idletasks()
        available_w = max(200, self.canvas.winfo_width() - 50)
        self.set_zoom(available_w / PAGE_W)

    # ========================================================
    # GO TO PAGE
    # ========================================================

    def go_to_page(self):

        if not self.editors:
            return

        number = simpledialog.askinteger(
            "Go To Page",
            "Page:",
            minvalue=1,
            maxvalue=len(self.editors)
        )

        if number is None:
            return

        editor = self.editors[
            number - 1
        ]

        editor.focus_set()

        self.page_var.set(
            f"Page {number}"
        )

    # ========================================================
    # SERIALIZATION
    # ========================================================

    def serialize_editor(self, editor):

        tags = []

        for tag in editor.tag_names():

            if tag == "sel":
                continue

            ranges = editor.tag_ranges(
                tag
            )

            for i in range(
                0,
                len(ranges),
                2
            ):

                tags.append(
                    {
                        "tag": tag,
                        "start": str(
                            ranges[i]
                        ),
                        "end": str(
                            ranges[i + 1]
                        )
                    }
                )

        return {
            "text": editor.get(
                "1.0",
                "end-1c"
            ),
            "tags": tags
        }

    def restore_editor(
        self,
        editor,
        data
    ):

        editor.insert(
            "1.0",
            data.get(
                "text",
                ""
            )
        )

        for item in data.get(
            "tags",
            []
        ):

            tag = item.get(
                "tag"
            )

            start = item.get(
                "start"
            )

            end = item.get(
                "end"
            )

            if not tag or not start or not end:
                continue

            # Recreate dynamic formatting tags.
            if tag.startswith("size_"):

                try:
                    size = int(
                        tag.split(
                            "_",
                            1
                        )[1]
                    )
                except Exception:
                    size = 12

                editor.tag_configure(
                    tag,
                    font=(
                        DEFAULT_FONT,
                        size
                    )
                )

            elif tag.startswith("color_"):

                editor.tag_configure(
                    tag,
                    foreground="#"
                    + tag.split(
                        "_",
                        1
                    )[1]
                )

            elif tag.startswith("highlight_"):

                editor.tag_configure(
                    tag,
                    background="#"
                    + tag.split(
                        "_",
                        1
                    )[1]
                )

            elif tag.startswith("font_"):

                font = tag[
                    len("font_"):
                ].replace(
                    "_",
                    " "
                )

                editor.tag_configure(
                    tag,
                    font=(
                        font,
                        DEFAULT_SIZE
                    )
                )

            try:

                editor.tag_add(
                    tag,
                    start,
                    end
                )

            except Exception:
                pass

    def document_data(self):

        self.document.touch()

        return {
            "application": APP_NAME,
            "format": "lwd",
            "version": 8,

            "document": {
                "title": self.document.title,
                "author": self.document.author,
                "subject": self.document.subject,
                "keywords": self.document.keywords,
                "comments": self.document.comments,
                "created": self.document.created,
                "modified": self.document.modified,
                "orientation": self.document.orientation,
                "margins": self.document.margins,
                "header": self.document.header,
                "footer": self.document.footer
            },

            "pages": [
                self.serialize_editor(
                    editor
                )
                for editor in self.editors
            ],

            "tables": self.serialize_tables(),

            "images": self.images
        }

    # ========================================================
    # NEW
    # ========================================================

    def clear_document_ui(self):

        for child in self.page_container.winfo_children():
            child.destroy()

        self.editors.clear()
        self.pages.clear()
        self.tables.clear()
        self.images.clear()

    def new_document(self):

        if self.modified:

            answer = messagebox.askyesnocancel(
                "Unsaved Changes",
                "Save changes before creating a new document?"
            )

            if answer is None:
                return

            if answer:
                if not self.save_document():
                    return

        # Open the template chooser
        TemplateChooser(
            self.root,
            self.create_from_template
        )

    def save_document(self):

        if self.current_file:
            return self.save_to_path(self.current_file)

        return self.save_as()

    def create_from_template(self, name, title, body):

        # Clear the current document
        self.clear_document_ui()

        # Create a fresh document
        self.document = DocumentModel()

        self.current_file = None
        self.modified = False

        # Set document title
        if title:
            self.document.title = title
        else:
            self.document.title = "Untitled Document"

        # Create the first page
        editor = self.create_page()

        # Put template text into the page
        if body:
            editor.insert("1.0", body)

        # Move cursor to the beginning
        editor.mark_set("insert", "1.0")
        editor.focus_set()

        self.root.title(
            f"{APP_NAME} - {self.document.title}"
        )

        self.modified = True
        self.update_status()

    def save_as(self):

        path = filedialog.asksaveasfilename(
            title="Save Luminia Word",
            defaultextension=".lwd",
            filetypes=[
                (
                    "Luminia Word Document",
                    "*.lwd"
                ),
                (
                    "Word Document",
                    "*.docx"
                ),
                (
                    "Text",
                    "*.txt"
                ),
                (
                    "All Files",
                    "*.*"
                )
            ]
        )

        if not path:
            return False

        return self.save_to_path(
            path
        )

    def save_to_path(self, path):

        try:

            ext = os.path.splitext(
                path
            )[1].lower()

            if ext == ".lwd":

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

            elif ext == ".docx":

                if not self.export_docx_to(path):
                    return False

            elif ext == ".txt":

                self.export_txt_to(
                    path
                )

            else:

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

            self.current_file = path
            self.modified = False

            self.root.title(
                f"{APP_NAME} - "
                f"{os.path.basename(path)}"
            )

            self.status_var.set(
                "Saved."
            )

            return True

        except Exception as e:

            messagebox.showerror(
                "Save Error",
                str(e)
            )

            return False

    # ========================================================
    # OPEN
    # ========================================================
    
    def _parse_odt_bytes(self, file_path):
        """Extracts text components from an ODT compressed package structure."""
        import zipfile
        import xml.etree.ElementTree as ET

        paragraphs = []
        with zipfile.ZipFile(file_path, 'r') as odt:
            content_xml = odt.read('content.xml')
            root = ET.fromstring(content_xml)
            ns = {
                'office': 'urn:oasis:names:tc:opendocument:xmlns:office:1.0',
                'text': 'urn:oasis:names:tc:opendocument:xmlns:text:1.0'
            }
            for body in root.findall('office:body', ns):
                for text in body.findall('office:text', ns):
                    for p in text.findall('text:p', ns):
                        p_text = "".join(p.itertext())
                        paragraphs.append(p_text)
        return "\n".join(paragraphs)

    def _parse_rtf_bytes(self, file_path):
        """A safe, clean native RegEx engine parser to drop RTF code control words."""
        with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
            content = f.read()
        pattern = re.compile(r"\\([a-z]{1,32})(-?\d+)? ?|\\\'[0-9a-fA-F]{2}|([^\\{}]+)|[{}]")
        text_blocks = []
        for match in pattern.finditer(content):
            word, param, text = match.groups()
            if text:
                text_blocks.append(text)
        return "".join(text_blocks)

    def _parse_pdf_bytes(self, file_path):
        """Extracts text from compressed PDFs using pypdf, auto-installing it if missing."""
        try:
            import pymupdf
        except ImportError:
            # Update the status bar to show progress
            if hasattr(self, 'status_var'):
                self.status_var.set("Configuring PDF layout engine components...")
                self.root.update_idletasks()
            
            try:
                # Silently install pypdf in the background using python's package manager
                creation_flags = 0x08000000 if platform.system() == "Windows" else 0  # CREATE_NO_WINDOW
                subprocess.run(
                    [os.sys.executable, "-m", "pip", "install", "pypdf"],
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    creationflags=creation_flags,
                    check=True
                )
                import pymupdf
            except Exception as e:
                return f"--- Layout Engine Error: Could not parse compressed PDF structure natively ({e}). Please run 'pip install pypdf' manually. ---"

        # Read the document with the production-ready engine
        text_blocks = []
        try:
            with open(file_path, "rb") as f:
                reader = pymupdf.PdfReader(f)
                for i, page in enumerate(reader.pages):
                    page_text = page.extract_text()
                    if page_text:
                        text_blocks.append(page_text)
                    else:
                        text_blocks.append(f"--- [Page {i+1} Empty or Contains Graphical Elements Only] ---")
            
            return "\n\n".join(text_blocks)
        except Exception as err:
            return f"--- Error parsing PDF structure: {err} ---"

    def open_document(self):

        path = filedialog.askopenfilename(
            title="Open Document",
            filetypes=[
                (
                    "Luminia Word",
                    "*.lwd"
                ),
                (
                    "Word",
                    "*.docx"
                ),
                (
                    "Text",
                    "*.txt"
                ),
                (
                    "OpenDocument",
                    "*.odt"
                ),
                (
                    "Rich Text",
                    "*.rtf"
                ),
                (
                    "Portable Document",
                    "*.pdf"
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
                ) as f:

                    data = json.load(f)

                self.load_lwd(
                    data
                )

            elif ext == ".docx":

                if not DOCX_OK:

                    messagebox.showerror(
                        "Missing Package",
                        "Install python-docx."
                    )

                    return

                self.load_docx(
                    path
                )

            elif ext in {".odt", ".rtf", ".pdf"}:

                parsers = {
                    ".odt": self._parse_odt_bytes,
                    ".rtf": self._parse_rtf_bytes,
                    ".pdf": self._parse_pdf_bytes,
                }
                extracted_text = parsers[ext](path)

                editor = self.root.focus_get()
                if editor not in self.editors:
                    editor = self.editors[0] if self.editors else None
                if editor is None:
                    editor = self.create_page()

                editor.delete("1.0", tk.END)
                editor.insert("1.0", extracted_text.strip())
                self.update_live_counts()

            else:

                with open(
                    path,
                    "r",
                    encoding="utf-8",
                    errors="replace"
                ) as f:

                    text = f.read()

                self.clear_document_ui()

                editor = self.create_page()

                editor.insert(
                    "1.0",
                    text
                )

            self.current_file = path
            self.modified = False

            self.root.title(
                f"{APP_NAME} - "
                f"{os.path.basename(path)}"
            )

            self.update_status()

        except Exception as e:

            messagebox.showerror(
                "Open Error",
                str(e)
            )

    def load_lwd(self, data):

        self.clear_document_ui()

        doc = data.get(
            "document",
            {}
        )

        self.document.title = doc.get(
            "title",
            "Untitled Document"
        )

        self.document.author = doc.get(
            "author",
            ""
        )

        self.document.subject = doc.get(
            "subject",
            ""
        )

        self.document.keywords = doc.get(
            "keywords",
            ""
        )

        self.document.comments = doc.get(
            "comments",
            ""
        )

        self.document.created = doc.get(
            "created",
            self.document.created
        )

        self.document.modified = doc.get(
            "modified",
            self.document.modified
        )

        self.document.orientation = doc.get(
            "orientation",
            "portrait"
        )

        self.document.margins = doc.get(
            "margins",
            self.document.margins
        )

        self.document.header = doc.get(
            "header",
            ""
        )

        self.document.footer = doc.get(
            "footer",
            ""
        )

        pages = data.get(
            "pages",
            []
        )

        if not pages:

            pages = [
                {
                    "text": "",
                    "tags": []
                }
            ]

        for page in pages:

            self.create_page(
                page
            )

        # Restore tables.
        for table in data.get(
            "tables",
            []
        ):

            page = table.get(
                "page",
                0
            )

            if page >= len(
                self.editors
            ):
                continue

            editor = self.editors[
                page
            ]

            self.create_table(
                editor,
                table.get(
                    "rows",
                    1
                ),
                table.get(
                    "cols",
                    1
                ),
                table.get(
                    "values",
                    []
                )
            )

        # Restore images.
        for image in data.get(
            "images",
            []
        ):

            try:

                page = image.get(
                    "page",
                    0
                )

                if page >= len(
                    self.editors
                ):
                    continue

                raw = base64.b64decode(
                    image.get(
                        "data",
                        ""
                    )
                )

                self._embed_image_bytes(
                    self.editors[page],
                    raw,
                    image.get(
                        "width",
                        520
                    )
                )

            except Exception:
                pass

        self.modified = False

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

    def export_docx(self):

        if not DOCX_OK:

            messagebox.showerror(
                "python-docx Required",
                "Install with:\n\n"
                "py -3.13 -m pip install python-docx"
            )

            return

        path = filedialog.asksaveasfilename(
            title="Export DOCX",
            defaultextension=".docx",
            filetypes=[
                (
                    "Word Document",
                    "*.docx"
                )
            ]
        )

        if path:
            self.export_docx_to(
                path
            )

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

            for editor in self.editors:

                text = editor.get(
                    "1.0",
                    "end-1c"
                )

                for line in text.splitlines():

                    paragraph = doc.add_paragraph()

                    paragraph.add_run(
                        line
                    )

            doc.save(
                path
            )

            self.status_var.set(
                "DOCX exported."
            )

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

        self.status_var.set(
            "TXT exported."
        )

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

        self.status_var.set(
            "RTF exported."
        )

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

            if self.document.orientation == "landscape":
                size = landscape(A4)
            else:
                size = A4

            pdf = pdf_canvas.Canvas(
                path,
                pagesize=size
            )

            width, height = size

            margin = 55
            y = height - margin

            pdf.setTitle(
                self.document.title
            )

            for editor in self.editors:

                text = editor.get(
                    "1.0",
                    "end-1c"
                )

                for line in text.splitlines():

                    if y < margin:

                        pdf.showPage()

                        y = height - margin

                    pdf.setFont(
                        "Helvetica",
                        11
                    )

                    pdf.drawString(
                        margin,
                        y,
                        line[:120]
                    )

                    y -= 16

                pdf.showPage()

                y = height - margin

            pdf.save()

            self.status_var.set(
                "PDF exported."
            )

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
            xml_paragraphs = []
            for editor in self.editors:
                text_content = editor.get("1.0", "end-1c")
                # Split content into paragraphs, preserving blank breaks cleanly
                lines = text_content.split('\n')
                for line in lines:
                    # Escape basic XML special characters to prevent document corruption
                    escaped_line = (line.replace("&", "&amp;")
                                        .replace("<", "&lt;")
                                        .replace(">", "&gt;"))
                    xml_paragraphs.append(f"        <text:p text:style-name=\"Standard\">{escaped_line}</text:p>")
            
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
            self.status_var.set("Exported to ODT successfully.")
            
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

        self.status_var.set(
            f"Orientation: {orientation}"
        )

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

        if self.dark_mode:

            self.canvas.configure(
                bg=DARK_APP
            )

            self.page_container.configure(
                bg=DARK_APP
            )

            for editor in self.editors:

                editor.configure(
                    bg="#292a2d",
                    fg="#f1f3f4",
                    insertbackground="white"
                )

        else:

            self.canvas.configure(
                bg=LIGHT_APP
            )

            self.page_container.configure(
                bg=LIGHT_APP
            )

            for editor in self.editors:

                editor.configure(
                    bg="white",
                    fg="#202124",
                    insertbackground="#202124"
                )

    # ========================================================
    # TEXT
    # ========================================================

    def get_all_text(self):

        return "\n\n".join(
            editor.get(
                "1.0",
                "end-1c"
            )
            for editor in self.editors
        )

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

            self.status_var.set(
                "Print sent."
            )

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
    # CLOSE
    # ========================================================

    def on_close(self):

        if self.modified:

            answer = messagebox.askyesnocancel(
                "Unsaved Changes",
                "Save changes before exiting?"
            )

            if answer is None:
                return

            if answer:

                if not self.save_document():
                    return

        self.root.destroy()


# ============================================================
# START
# ============================================================

if __name__ == "__main__":

    root = tk.Tk()

    app = LuminiaWord(
        root
    )

    root.mainloop()
