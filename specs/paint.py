import os
import tkinter as tk
from tkinter import colorchooser, filedialog, messagebox, ttk, simpledialog

from PIL import Image, ImageDraw, ImageTk, ImageFont
import struct
import io

DEFAULT_W, DEFAULT_H = 900, 600
MAX_UNDO = 30

PALETTE = [
    "#000000", "#ffffff", "#ff0000", "#00ff00", "#0000ff", "#ffff00",
    "#ff7f00", "#800080", "#7f7f7f", "#fc9aaa", "#ff0090", "#8b4513",
    "#00ffff", "#006400", "#000080", "#c0c0c0",
]

TOOLS = [
    ("Brush", "brush"), ("Eraser", "eraser"), ("Line", "line"),
    ("Rectangle", "rectangle"), ("Ellipse", "ellipse"),
    ("Polygon", "polygon"), ("Fill", "fill"), ("Picker", "picker"),
    ("Typewriter", "type")
]

OPEN_TYPES = [
    ("Images", "*.png *.jpg *.jpeg *.bmp *.gif *.webp *.tif *.tiff"),
    ("All files", "*.*"),
]

SAVE_TYPES = [
    ("PNG Image", "*.png"),
    ("JPEG Image", "*.jpg *.jpeg"),
    ("Bitmap Image", "*.bmp"),
    ("WebPicture", "*.webp"),
    ("All files", "*.*"),
]


def hex_to_rgb(value):
    value = value.strip().lstrip("#")

    if len(value) == 3:
        value = "".join(c * 2 for c in value)

    if len(value) != 6:
        raise ValueError("bad hex")

    return tuple(
        int(value[i:i + 2], 16)
        for i in (0, 2, 4)
    )


def rgb_to_hex(rgb):
    return "#%02x%02x%02x" % tuple(rgb)


class TigerPaint:

    def __init__(self, root):
        self.root = root

        root.geometry("1100x760")
        root.minsize(800, 560)

        # --------------------------------------------------
        # ttk theme and styling
        # --------------------------------------------------

        self.style = ttk.Style(root)
        self.text_size = tk.IntVar(value=24)

        themes = self.style.theme_names()

        if "vista" in themes:
            self.style.theme_use("vista")
        elif "clam" in themes:
            self.style.theme_use("clam")

        self.style.configure(
            "TNotebook",
            padding=4
        )

        self.style.configure(
            "TNotebook.Tab",
            padding=(14, 7)
        )

        self.style.configure(
            "TLabelframe",
            padding=(8, 6)
        )

        self.style.configure(
            "TLabelframe.Label",
            font=("Segoe UI", 9, "bold")
        )

        self.style.configure(
            "TButton",
            padding=(9, 5),
            font=("Segoe UI", 9)
        )

        self.style.configure(
            "TLabel",
            font=("Segoe UI", 9)
        )

        self.style.configure(
            "TCheckbutton",
            padding=2
        )

        self.style.configure(
            "TRadiobutton",
            padding=3
        )

        self.style.configure(
            "Status.TLabel",
            padding=(7, 4)
        )

        # --------------------------------------------------
        # Document state
        # --------------------------------------------------

        self.image = Image.new(
            "RGB",
            (DEFAULT_W, DEFAULT_H),
            "white"
        )

        self.path = None
        self.dirty = False

        self.undo_stack = []
        self.redo_stack = []

        # --------------------------------------------------
        # Tool state
        # --------------------------------------------------

        self.color = (0, 0, 0)
        self.size = 6
        self.tool = "brush"

        self.fill_shapes = tk.BooleanVar(value=False)
        self.tool_var = tk.StringVar(value="brush")

        self.zoom = 1.0

        # --------------------------------------------------
        # Drawing state
        # --------------------------------------------------

        self.last = None
        self.start = None
        self.base = None
        self.poly = []

        # --------------------------------------------------
        # Build application
        # --------------------------------------------------

        self._build_ui()
        self._bind_keys()

        self.render()
        self._update_title()

    # ======================================================
    # UI
    # ======================================================

    def _build_ui(self):

        self.ribbon = ttk.Notebook(self.root)
        self.ribbon.pack(
            side="top",
            fill="x"
        )

        self._file_tab()
        self._draw_tab()
        self._view_tab()

        self.ribbon.select(1)

        # Status bar

        self.status = tk.StringVar(value="Ready")

        bar = ttk.Label(
            self.root,
            textvariable=self.status,
            style="Status.TLabel",
            anchor="w",
            relief="sunken"
        )

        bar.pack(
            side="bottom",
            fill="x"
        )

        # Drawing area

        frame = ttk.Frame(self.root)

        frame.pack(
            fill="both",
            expand=True
        )

        self.canvas = tk.Canvas(
            frame,
            bg="#8a8a8a",
            highlightthickness=0,
            cursor="crosshair"
        )

        hbar = ttk.Scrollbar(
            frame,
            orient="horizontal",
            command=self.canvas.xview
        )

        vbar = ttk.Scrollbar(
            frame,
            orient="vertical",
            command=self.canvas.yview
        )

        self.canvas.configure(
            xscrollcommand=hbar.set,
            yscrollcommand=vbar.set
        )

        hbar.pack(
            side="bottom",
            fill="x"
        )

        vbar.pack(
            side="right",
            fill="y"
        )

        self.canvas.pack(
            side="left",
            fill="both",
            expand=True
        )

        self.canvas_img_id = None

        # Mouse events

        self.canvas.bind(
            "<ButtonPress-1>",
            self.on_press
        )

        self.canvas.bind(
            "<B1-Motion>",
            self.on_drag
        )

        self.canvas.bind(
            "<ButtonRelease-1>",
            self.on_release
        )

        self.canvas.bind(
            "<Double-Button-1>",
            lambda e: self.finish_polygon()
        )

        self.canvas.bind(
            "<Button-3>",
            lambda e: self.finish_polygon()
        )

        self.canvas.bind(
            "<Motion>",
            self.on_motion
        )

        self.canvas.bind(
            "<Control-MouseWheel>",
            self.on_ctrl_wheel
        )

        self.canvas.bind(
            "<Control-Button-4>",
            lambda e: self.change_zoom(1.15)
        )

        self.canvas.bind(
            "<Control-Button-5>",
            lambda e: self.change_zoom(1 / 1.15)
        )

    def _group(self, page, title):

        group = ttk.LabelFrame(
            page,
            text=title
        )

        group.pack(
            side="left",
            fill="y",
            padx=4,
            pady=4
        )

        return group

    def _btn(self, parent, text, cmd, width=9):

        button = ttk.Button(
            parent,
            text=text,
            command=cmd,
            width=width
        )

        button.pack(
            side="left",
            padx=2,
            pady=4
        )

        return button

    # ======================================================
    # File tab
    # ======================================================

    def _file_tab(self):

        page = ttk.Frame(
            self.ribbon,
            padding=5
        )

        self.ribbon.add(
            page,
            text="File"
        )

        group = self._group(
            page,
            "Painting"
        )

        self._btn(group, "New", self.new_picture)
        self._btn(group, "Open", self.open_file)
        self._btn(group, "Save", self.save)
        self._btn(group, "Save As", self.save_as)

        group = self._group(
            page,
            "Edit"
        )

        self._btn(group, "Undo", self.undo)
        self._btn(group, "Redo", self.redo)
        self._btn(group, "Clear", self.clear)

    # ======================================================
    # Draw tab
    # ======================================================

    def _draw_tab(self):

        page = ttk.Frame(
            self.ribbon,
            padding=5
        )

        self.ribbon.add(
            page,
            text="Draw"
        )

        # Tools

        group = self._group(
            page,
            "Tools"
        )

        for i, (label, name) in enumerate(TOOLS):

            ttk.Radiobutton(
                group,
                text=label,
                value=name,
                variable=self.tool_var,
                command=lambda n=name: self.set_tool(n)
            ).grid(
                row=i // 4,
                column=i % 4,
                padx=3,
                pady=2,
                sticky="w"
            )

        # Size

        group = self._group(
            page,
            "Size"
        )

        self.size_scale = ttk.Scale(
            group,
            from_=1,
            to=60,
            orient="horizontal",
            length=150,
            command=self.set_size
        )

        self.size_scale.set(self.size)

        self.size_scale.pack(
            fill="x",
            pady=(2, 5)
        )

        ttk.Checkbutton(
            group,
            text="Fill shapes",
            variable=self.fill_shapes
        ).pack(
            anchor="w"
        )

        # Palette

        group = self._group(
            page,
            "Colors"
        )

        for i, hx in enumerate(PALETTE):

            tk.Button(
                group,
                bg=hx,
                width=2,
                relief="raised",
                command=lambda h=hx: self.set_color(hex_to_rgb(h))
            ).grid(
                row=i // 8,
                column=i % 8,
                padx=1,
                pady=1
            )

               # Custom colors

        group = self._group(page, "Custom")

        self.hex_entry = ttk.Entry(group, width=11)
        self.hex_entry.insert(0, "#000000")
        self.hex_entry.grid(row=0, column=0, padx=3, pady=3)

        ttk.Button(
            group,
            text="Use HEX",
            command=self.use_hex
        ).grid(row=0, column=1, padx=3)

        self.rgb_vars = [
            tk.IntVar(value=0),
            tk.IntVar(value=0),
            tk.IntVar(value=0)
        ]

        self.rgb_scales = []

        for i, (name, variable) in enumerate(
            zip(("R", "G", "B"), self.rgb_vars)
        ):
            ttk.Label(group, text=name).grid(
                row=i + 1, column=0, sticky="w"
            )

            scale = ttk.Scale(
                group,
                from_=0,
                to=255,
                variable=variable,
                command=self.update_rgb
            )

            scale.grid(
                row=i + 1,
                column=1,
                padx=3,
                pady=2,
                sticky="ew"
            )

            self.rgb_scales.append(scale)

        self.preview = tk.Label(
            group,
            text="RGB",
            bg="#000000",
            fg="white",
            width=10,
            relief="sunken"
        )

        self.preview.grid(
            row=4,
            column=0,
            columnspan=2,
            pady=5
        )

        group.columnconfigure(1, weight=1)

        ttk.Label(page, text="Brush size:").pack(anchor="w", padx=5)

        self.brush_size = tk.IntVar(value=5)

        ttk.Scale(
            page,
            from_=1,
            to=100,
            variable=self.brush_size,
            orient="horizontal"
        ).pack(fill="x", padx=5)

        self.brush_size_label = ttk.Label(page, text="5 px")
        self.brush_size_label.pack()

                # Text settings

        group = self._group(page, "Text")

        ttk.Label(
            group,
            text="Font size (px):"
        ).pack(anchor="w")

        ttk.Spinbox(
            group,
            from_=8,
            to=150,
            increment=2,
            textvariable=self.text_size,
            width=7
        ).pack(anchor="w", pady=3)

    # ======================================================
    # View tab
    # ======================================================

    def _view_tab(self):

        page = ttk.Frame(
            self.ribbon,
            padding=5
        )

        self.ribbon.add(
            page,
            text="View"
        )

        group = self._group(
            page,
            "Zoom"
        )

        self._btn(
            group,
            "Zoom In",
            lambda: self.change_zoom(1.25)
        )

        self._btn(
            group,
            "Zoom Out",
            lambda: self.change_zoom(0.8)
        )

        self._btn(
            group,
            "100%",
            lambda: self.set_zoom(1.0)
        )

        self._btn(
            group,
            "Fit",
            self.fit_zoom
        )

    # ======================================================
    # Keyboard shortcuts
    # ======================================================

    def _bind_keys(self):

        r = self.root

        r.bind(
            "<Control-n>",
            lambda e: self.new_picture()
        )

        r.bind(
            "<Control-o>",
            lambda e: self.open_file()
        )

        r.bind(
            "<Control-s>",
            lambda e: self.save()
        )

        r.bind(
            "<Control-Shift-S>",
            lambda e: self.save_as()
        )

        r.bind(
            "<Control-Shift-s>",
            lambda e: self.save_as()
        )

        r.bind(
            "<Control-z>",
            lambda e: self.undo()
        )

        r.bind(
            "<Control-y>",
            lambda e: self.redo()
        )

        r.bind(
            "<Control-0>",
            lambda e: self.set_zoom(1.0)
        )

        r.bind(
            "<Return>",
            lambda e: self.finish_polygon()
        )

        r.bind(
            "<Escape>",
            lambda e: self.cancel_polygon()
        )

        r.protocol(
            "WM_DELETE_WINDOW",
            self.on_close
        )

    # ======================================================
    # Rendering and coordinates
    # ======================================================

    def render(self):

        w, h = self.image.size

        zw = max(1, int(w * self.zoom))
        zh = max(1, int(h * self.zoom))

        if self.zoom == 1.0:
            view = self.image
        else:
            view = self.image.resize(
                (zw, zh),
                Image.NEAREST if self.zoom > 1 else Image.BILINEAR
            )

        self.tk_img = ImageTk.PhotoImage(view)

        if self.canvas_img_id is None:

            self.canvas_img_id = self.canvas.create_image(
                0,
                0,
                anchor="nw",
                image=self.tk_img
            )

        else:

            self.canvas.itemconfig(
                self.canvas_img_id,
                image=self.tk_img
            )

        self.canvas.configure(
            scrollregion=(0, 0, zw, zh)
        )

    def to_img(self, event):

        x = self.canvas.canvasx(event.x) / self.zoom
        y = self.canvas.canvasy(event.y) / self.zoom

        return int(x), int(y)

    def in_bounds(self, p):

        return (
            0 <= p[0] < self.image.width
            and 0 <= p[1] < self.image.height
        )

    # ======================================================
    # Undo and redo
    # ======================================================

    def push_undo(self):

        self.undo_stack.append(
            self.image.copy()
        )

        if len(self.undo_stack) > MAX_UNDO:
            self.undo_stack.pop(0)

        self.redo_stack.clear()

        self.mark_dirty()

    def undo(self):

        self.cancel_polygon(silent=True)

        if not self.undo_stack:
            return

        self.redo_stack.append(
            self.image.copy()
        )

        self.image = self.undo_stack.pop()

        self.mark_dirty()
        self.render()

    def redo(self):

        self.cancel_polygon(silent=True)

        if not self.redo_stack:
            return

        self.undo_stack.append(
            self.image.copy()
        )

        self.image = self.redo_stack.pop()

        self.mark_dirty()
        self.render()

    def mark_dirty(self):

        self.dirty = True
        self._update_title()

    def _update_title(self):

        name = (
            os.path.basename(self.path)
            if self.path
            else "Untitled"
        )

        self.root.title(
            f"Tiger Paint - {name}{'*' if self.dirty else ''}"
        )

    # ======================================================
    # Tool settings
    # ======================================================

    def set_tool(self, name):

        if self.tool == "polygon" and name != "polygon":
            self.finish_polygon()

        self.tool = name
        self.tool_var.set(name)

        cursors = {
            "fill": "spraycan",
            "picker": "target"
        }

        self.canvas.configure(
            cursor=cursors.get(name, "crosshair")
        )

        self.status.set(
            f"Tool: {name}"
        )

    def set_size(self, value):

        self.size = max(
            1,
            int(float(value))
        )

    def set_color(self, rgb):

        self.color = tuple(rgb)
        for variable, component in zip(self.rgb_vars, self.color):
            variable.set(component)

        hx = rgb_to_hex(self.color)

        self.preview.config(
            bg=hx
        )

        self.hex_entry.delete(
            0,
            tk.END
        )

        self.hex_entry.insert(
            0,
            hx
        )

        if self.tool == "eraser":
            self.set_tool("brush")

    def use_hex(self):

        try:
            self.set_color(
                hex_to_rgb(self.hex_entry.get())
            )

        except ValueError:

            messagebox.showerror(
                "Tiger Paint",
                "Invalid hex colour.\nExample: #ff6600"
            )

    def update_rgb(self, value=None):
        rgb = tuple(
            max(0, min(255, int(round(v.get()))))
            for v in self.rgb_vars
        )

        self.color = rgb
        hx = rgb_to_hex(rgb)

        self.preview.config(bg=hx)

        self.hex_entry.delete(0, tk.END)
        self.hex_entry.insert(0, hx)

    def pick_color_dialog(self):

        rgb, _ = colorchooser.askcolor(
            color=rgb_to_hex(self.color),
            parent=self.root
        )

        if rgb:
            self.set_color(
                tuple(int(c) for c in rgb)
            )

    # ======================================================
    # Mouse handling
    # ======================================================

    def stroke_color(self):

        return (
            (255, 255, 255)
            if self.tool == "eraser"
            else self.color
        )

    def dot(self, draw, p, color):

        r = self.size / 2

        draw.ellipse(
            [
                p[0] - r,
                p[1] - r,
                p[0] + r,
                p[1] + r
            ],
            fill=color
        )

    def on_press(self, event):

        p = self.to_img(event)
        t = self.tool

        if t in ("brush", "eraser"):

            if not self.in_bounds(p):
                return

            self.push_undo()

            self.last = p

            draw = ImageDraw.Draw(self.image)

            self.dot(
                draw,
                p,
                self.stroke_color()
            )

            self.render()

        elif t in ("line", "rectangle", "ellipse"):

            if not self.in_bounds(p):
                return

            self.push_undo()

            self.start = p
            self.base = self.image.copy()

        elif t == "fill":

            if self.in_bounds(p):

                self.push_undo()

                ImageDraw.floodfill(
                    self.image,
                    p,
                    self.color,
                    thresh=30
                )

                self.render()

        elif t == "picker":

            if self.in_bounds(p):

                self.set_color(
                    self.image.getpixel(p)
                )

                self.set_tool("brush")

        elif t == "polygon":

            if not self.in_bounds(p):
                return

            if not self.poly:

                self.push_undo()
                self.base = self.image.copy()

            self.poly.append(p)

            self.draw_polygon_preview(p)

        elif t == "type":

            if not self.in_bounds(p):
                return

            text = simpledialog.askstring(
                "Insert Text",
                "Enter your text:",
                parent=self.root
            )

            if not text:
                return

            self.push_undo()

            font = ImageFont.truetype(
                "C:/Windows/Fonts/arial.ttf",
                self.text_size.get()
            )

            draw = ImageDraw.Draw(self.image)

            draw.text(
                p,
                text,
                fill=self.color,
                font=font
            )

            self.render()
            self.update_status(p)


    def on_drag(self, event):

        p = self.to_img(event)

        self.update_status(p)

        t = self.tool

        if t in ("brush", "eraser") and self.last:

            draw = ImageDraw.Draw(self.image)

            color = self.stroke_color()

            draw.line(
                [self.last, p],
                fill=color,
                width=self.size
            )

            self.dot(
                draw,
                p,
                color
            )

            self.last = p

            self.render()

        elif t in ("line", "rectangle", "ellipse") and self.start:

            self.image = self.base.copy()

            draw = ImageDraw.Draw(self.image)

            x0, y0 = self.start
            x1, y1 = p

            fill = (
                self.color
                if self.fill_shapes.get()
                else None
            )

            if t == "line":

                draw.line(
                    [self.start, p],
                    fill=self.color,
                    width=self.size
                )

            else:

                box = [
                    min(x0, x1),
                    min(y0, y1),
                    max(x0, x1),
                    max(y0, y1)
                ]

                fn = (
                    draw.rectangle
                    if t == "rectangle"
                    else draw.ellipse
                )

                fn(
                    box,
                    outline=self.color,
                    fill=fill,
                    width=self.size
                )

            self.render()

    def on_release(self, event):

        self.last = None
        self.start = None

        if self.tool != "polygon":
            self.base = None

    def on_motion(self, event):

        p = self.to_img(event)

        self.update_status(p)

        if self.tool == "polygon" and self.poly:
            self.draw_polygon_preview(p)

    def update_status(self, p):

        self.status.set(
            f"x={p[0]}  y={p[1]}   |   "
            f"{self.image.width}x{self.image.height}"
            f"   |   zoom {int(self.zoom * 100)}%"
            f"   |   tool: {self.tool}"
        )

    # ======================================================
    # Polygon
    # ======================================================

    def draw_polygon_preview(self, cursor):

        self.image = self.base.copy()

        draw = ImageDraw.Draw(self.image)

        points = self.poly + [cursor]

        if len(points) > 1:

            draw.line(
                points,
                fill=self.color,
                width=self.size,
                joint="curve"
            )

        self.render()

    def finish_polygon(self):

        if self.tool != "polygon" or not self.poly:
            return

        if len(self.poly) < 3 or len(set(self.poly)) < 3:

            self.cancel_polygon()
            return

        self.image = self.base.copy()

        draw = ImageDraw.Draw(self.image)

        if self.fill_shapes.get():

            draw.polygon(
                self.poly,
                fill=self.color
            )

        draw.line(
            self.poly + [self.poly[0]],
            fill=self.color,
            width=self.size,
            joint="curve"
        )

        self.poly = []
        self.base = None

        self.render()

    def cancel_polygon(self, silent=False):

        if not self.poly:
            return

        self.image = self.base.copy()

        self.poly = []
        self.base = None

        if self.undo_stack:
            self.undo_stack.pop()

        self.render()

    # ======================================================
    # Zoom
    # ======================================================

    def set_zoom(self, value):

        self.zoom = max(
            0.1,
            min(8.0, value)
        )

        self.render()

    def change_zoom(self, factor):

        self.set_zoom(
            self.zoom * factor
        )

    def on_ctrl_wheel(self, event):

        self.change_zoom(
            1.15 if event.delta > 0 else 1 / 1.15
        )

    def fit_zoom(self):

        self.root.update_idletasks()

        cw = self.canvas.winfo_width()
        ch = self.canvas.winfo_height()

        self.set_zoom(
            min(
                cw / self.image.width,
                ch / self.image.height
            )
        )

    # ======================================================
    # Files
    # ======================================================

    def confirm_discard(self):

        if not self.dirty:
            return True

        answer = messagebox.askyesnocancel(
            "Tiger Paint",
            "Save changes first?"
        )

        if answer is None:
            return False

        if answer:
            return self.save()

        return True

    def new_picture(self):

        if not self.confirm_discard():
            return

        self.image = Image.new(
            "RGB",
            (DEFAULT_W, DEFAULT_H),
            "white"
        )

        self.undo_stack.clear()
        self.redo_stack.clear()

        self.poly = []
        self.base = None

        self.path = None
        self.dirty = False

        self._update_title()
        self.render()

    def clear(self):

        self.push_undo()

        self.image = Image.new(
            "RGB",
            self.image.size,
            "white"
        )

        self.render()

    def open_file(self):

        if not self.confirm_discard():
            return

        filename = filedialog.askopenfilename(
            title="Open Picture",
            filetypes=OPEN_TYPES
        )

        if filename == "PyPaint Project":
            path = filedialog.askopenfilename(
                        filetypes=[("Python Paint Project", "*.ppp")]
                    )
            
            if not path:
                return

            try:
                with open(path, "rb") as file:
                    signature = file.read(4)

                    if signature != b"PPP1":
                        raise ValueError("Invalid PPP file!")

                    width, height = struct.unpack(">II", file.read(8))
                    png_data = file.read()

                loaded = Image.open(io.BytesIO(png_data)).convert("RGB")

                if loaded.size != (width, height):
                    raise ValueError("Image dimensions do not match!")

                self.image = loaded
                self.draw = ImageDraw.Draw(self.image)
                self.redraw_canvas()

            except Exception as error:
                messagebox.showerror("PPP Error", str(error))

        if not filename:
            return


        try:

            img = Image.open(filename)

            if img.mode in ("RGBA", "LA", "P"):

                img = img.convert("RGBA")

                bg = Image.new(
                    "RGBA",
                    img.size,
                    "white"
                )

                img = Image.alpha_composite(
                    bg,
                    img
                )

            self.image = img.convert("RGB")

        except Exception as err:

            messagebox.showerror(
                "Open Error",
                str(err)
            )

            return

        self.undo_stack.clear()
        self.redo_stack.clear()

        self.path = filename
        self.dirty = False

        self._update_title()
        self.render()

    def save(self):

        if not self.path:
            return self.save_as()

        return self._write(
            self.path
        )

    def save_as(self):

        filename = filedialog.asksaveasfilename(
            title="Save Picture",
            defaultextension=".png",
            filetypes=SAVE_TYPES
        )

        if not filename:
            return False

        return self._write(
            filename
        )

    def save_ppp(self):
        print("PPP SAVE: function called")

        path = filedialog.asksaveasfilename(
            defaultextension=".ppp",
            filetypes=[("Python Paint Project", "*.ppp")]
        )

        print("PPP SAVE: selected path =", repr(path))

        if not path:
            print("PPP SAVE: cancelled")
            return

        try:
            image_data = io.BytesIO()
            self.image.save(image_data, format="PNG")
            png_data = image_data.getvalue()

            with open(path, "wb") as file:
                file.write(b"PPP1")
                file.write(struct.pack(">II", *self.image.size))
                file.write(png_data)

            print("PPP SAVE: file written successfully")

            messagebox.showinfo("Saved", f"Saved to:\n{path}")

        except Exception as error:
            print("PPP SAVE ERROR:", repr(error))
            messagebox.showerror("PPP Error", str(error))

    def _write(self, filename):

        try:

            self.image.save(filename)

        except Exception as err:

            messagebox.showerror(
                "Save Error",
                str(err)
            )

            return False

        self.path = filename
        self.dirty = False

        self._update_title()

        self.status.set(
            f"Saved {filename}"
        )

        return True

    def on_close(self):

        if self.confirm_discard():
            self.root.destroy()


# ==========================================================
# Main
# ==========================================================

if __name__ == "__main__":

    root = tk.Tk()

    app = TigerPaint(root)

    root.mainloop()