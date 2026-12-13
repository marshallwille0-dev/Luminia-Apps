import tkinter as tk
from tkinter import ttk, filedialog, messagebox, colorchooser
from PIL import Image, ImageTk
import json
import os
import copy


APP_NAME = "Luminia Slides"
APP_VERSION = "2.0"

SLIDE_WIDTH = 1280
SLIDE_HEIGHT = 720

slides = []
current_slide = 0
selected_object = None
current_file = None

zoom = 0.65

undo_stack = []
redo_stack = []

editing_widget = None
editing_index = None


# ============================================================
# OBJECT CREATION
# ============================================================

def text_object(
    text="Text",
    x=100,
    y=100,
    width=600,
    height=100,
    size=40,
    color="#111111",
    bold=False,
    italic=False
):
    return {
        "type": "text",
        "text": text,
        "x": x,
        "y": y,
        "width": width,
        "height": height,
        "size": size,
        "color": color,
        "bold": bold,
        "italic": italic,
        "underline": False,
        "align": "left"
    }


def rect_object(
    x,
    y,
    width,
    height,
    fill="#dddddd"
):
    return {
        "type": "rect",
        "x": x,
        "y": y,
        "width": width,
        "height": height,
        "fill": fill
    }


def circle_object(
    x,
    y,
    width,
    height,
    fill="#dddddd"
):
    return {
        "type": "circle",
        "x": x,
        "y": y,
        "width": width,
        "height": height,
        "fill": fill
    }


def line_object(
    x,
    y,
    x2,
    y2,
    fill="#222222",
    width=4
):
    return {
        "type": "line",
        "x": x,
        "y": y,
        "x2": x2,
        "y2": y2,
        "fill": fill,
        "width": width
    }


def blank_slide(background="#ffffff"):
    return {
        "background": background,
        "objects": [],
        "notes": ""
    }


# ============================================================
# TEMPLATES
# ============================================================

def make_template(name):

    if name == "Blank":
        return [
            blank_slide()
        ]

    if name == "Modern":
        return [
            {
                "background": "#ffffff",
                "objects": [
                    rect_object(
                        0, 0, 1280, 140,
                        "#202020"
                    ),
                    text_object(
                        "Modern Presentation",
                        80, 230,
                        1050, 100,
                        58,
                        "#202020",
                        True
                    ),
                    text_object(
                        "Created with Luminia Slides",
                        82, 340,
                        1000, 60,
                        28,
                        "#666666"
                    )
                ],
                "notes": ""
            },
            {
                "background": "#ffffff",
                "objects": [
                    text_object(
                        "Introduction",
                        80, 70,
                        1100, 80,
                        48,
                        "#202020",
                        True
                    ),
                    text_object(
                        "Write your introduction here.",
                        100, 210,
                        1000, 200,
                        34
                    )
                ],
                "notes": ""
            },
            {
                "background": "#ffffff",
                "objects": [
                    text_object(
                        "Main Idea",
                        80, 70,
                        1100, 80,
                        48,
                        "#202020",
                        True
                    ),
                    text_object(
                        "Explain your main idea here.",
                        100, 210,
                        1000, 200,
                        34
                    )
                ],
                "notes": ""
            },
            {
                "background": "#202020",
                "objects": [
                    text_object(
                        "Thank You",
                        300, 280,
                        700, 100,
                        60,
                        "#ffffff",
                        True
                    )
                ],
                "notes": ""
            }
        ]

    if name == "Business":
        return [
            {
                "background": "#f5f5f5",
                "objects": [
                    text_object(
                        "BUSINESS PRESENTATION",
                        80, 190,
                        1100, 90,
                        48,
                        "#111111",
                        True
                    ),
                    text_object(
                        "Company / Project Name",
                        82, 310,
                        1000, 60,
                        30,
                        "#555555"
                    )
                ],
                "notes": ""
            },
            {
                "background": "#ffffff",
                "objects": [
                    text_object(
                        "Agenda",
                        80, 70,
                        1100, 80,
                        48,
                        "#111111",
                        True
                    ),
                    text_object(
                        "1. Introduction\n"
                        "2. Problem\n"
                        "3. Solution\n"
                        "4. Results\n"
                        "5. Next Steps",
                        100, 190,
                        1000, 400,
                        34
                    )
                ],
                "notes": ""
            },
            {
                "background": "#ffffff",
                "objects": [
                    text_object(
                        "The Problem",
                        80, 70,
                        1100, 80,
                        48,
                        "#111111",
                        True
                    ),
                    text_object(
                        "Describe the problem here.",
                        100, 210,
                        1000, 200,
                        34
                    )
                ],
                "notes": ""
            },
            {
                "background": "#ffffff",
                "objects": [
                    text_object(
                        "The Solution",
                        80, 70,
                        1100, 80,
                        48,
                        "#111111",
                        True
                    ),
                    text_object(
                        "Describe your solution here.",
                        100, 210,
                        1000, 200,
                        34
                    )
                ],
                "notes": ""
            },
            {
                "background": "#111111",
                "objects": [
                    text_object(
                        "Thank You",
                        350, 280,
                        600, 100,
                        60,
                        "#ffffff",
                        True
                    )
                ],
                "notes": ""
            }
        ]

    if name == "School":
        return [
            {
                "background": "#ffffff",
                "objects": [
                    text_object(
                        "School Presentation",
                        100, 200,
                        1080, 100,
                        58,
                        "#222222",
                        True
                    ),
                    text_object(
                        "Name: __________________",
                        105, 330,
                        800, 60,
                        28,
                        "#555555"
                    ),
                    text_object(
                        "Class: __________________",
                        105, 400,
                        800, 60,
                        28,
                        "#555555"
                    )
                ],
                "notes": ""
            },
            {
                "background": "#ffffff",
                "objects": [
                    text_object(
                        "Introduction",
                        90, 70,
                        1100, 80,
                        50,
                        "#222222",
                        True
                    ),
                    text_object(
                        "Introduce your topic here.",
                        110, 220,
                        1000, 200,
                        34
                    )
                ],
                "notes": ""
            },
            {
                "background": "#ffffff",
                "objects": [
                    text_object(
                        "Main Topic",
                        90, 70,
                        1100, 80,
                        50,
                        "#222222",
                        True
                    ),
                    text_object(
                        "Explain your topic here.",
                        110, 220,
                        1000, 200,
                        34
                    )
                ],
                "notes": ""
            },
            {
                "background": "#ffffff",
                "objects": [
                    text_object(
                        "Examples / Images",
                        90, 70,
                        1100, 80,
                        50,
                        "#222222",
                        True
                    )
                ],
                "notes": ""
            },
            {
                "background": "#ffffff",
                "objects": [
                    text_object(
                        "Conclusion",
                        90, 70,
                        1100, 80,
                        50,
                        "#222222",
                        True
                    ),
                    text_object(
                        "Summarize what you learned.",
                        110, 220,
                        1000, 200,
                        34
                    )
                ],
                "notes": ""
            },
            {
                "background": "#222222",
                "objects": [
                    text_object(
                        "Thank You!",
                        350, 270,
                        600, 100,
                        60,
                        "#ffffff",
                        True
                    )
                ],
                "notes": ""
            }
        ]

    if name == "Science":
        return [
            {
                "background": "#eef7ff",
                "objects": [
                    text_object(
                        "SCIENCE",
                        80, 170,
                        1100, 90,
                        64,
                        "#123456",
                        True
                    ),
                    text_object(
                        "Research Presentation",
                        82, 290,
                        1000, 70,
                        34,
                        "#345678"
                    )
                ],
                "notes": ""
            },
            {
                "background": "#ffffff",
                "objects": [
                    text_object(
                        "Research Question",
                        80, 70,
                        1100, 80,
                        48,
                        "#123456",
                        True
                    ),
                    text_object(
                        "What are you trying to discover?",
                        100, 210,
                        1050, 150,
                        34
                    )
                ],
                "notes": ""
            },
            {
                "background": "#ffffff",
                "objects": [
                    text_object(
                        "Method",
                        80, 70,
                        1100, 80,
                        48,
                        "#123456",
                        True
                    ),
                    text_object(
                        "Describe your experiment.",
                        100, 210,
                        1050, 180,
                        34
                    )
                ],
                "notes": ""
            },
            {
                "background": "#ffffff",
                "objects": [
                    text_object(
                        "Results",
                        80, 70,
                        1100, 80,
                        48,
                        "#123456",
                        True
                    )
                ],
                "notes": ""
            }
        ]

    if name == "Creative":
        return [
            {
                "background": "#fff4e6",
                "objects": [
                    circle_object(
                        900, 80,
                        220, 220,
                        "#ffcc80"
                    ),
                    text_object(
                        "CREATIVE",
                        90, 210,
                        1000, 100,
                        70,
                        "#7a3e00",
                        True
                    ),
                    text_object(
                        "Let your ideas speak.",
                        95, 330,
                        900, 70,
                        32,
                        "#9a5a22"
                    )
                ],
                "notes": ""
            },
            {
                "background": "#f4eaff",
                "objects": [
                    text_object(
                        "Big Idea",
                        90, 100,
                        1000, 100,
                        58,
                        "#552288",
                        True
                    ),
                    rect_object(
                        100, 250,
                        400, 250,
                        "#ddbbff"
                    ),
                    text_object(
                        "Add your idea here.",
                        150, 330,
                        300, 100,
                        30,
                        "#442266"
                    )
                ],
                "notes": ""
            }
        ]

    if name == "Nature":
        return [
            {
                "background": "#eff9ef",
                "objects": [
                    text_object(
                        "NATURE",
                        90, 180,
                        1100, 100,
                        64,
                        "#245c32",
                        True
                    ),
                    text_object(
                        "Our world",
                        95, 300,
                        900, 70,
                        34,
                        "#47734f"
                    )
                ],
                "notes": ""
            },
            {
                "background": "#ffffff",
                "objects": [
                    text_object(
                        "Topic",
                        90, 80,
                        1100, 80,
                        52,
                        "#245c32",
                        True
                    ),
                    circle_object(
                        850, 210,
                        250, 250,
                        "#a9d6b2"
                    )
                ],
                "notes": ""
            }
        ]

    if name == "Dark":
        return [
            {
                "background": "#151515",
                "objects": [
                    text_object(
                        "DARK PRESENTATION",
                        100, 220,
                        1080, 100,
                        58,
                        "#ffffff",
                        True
                    ),
                    text_object(
                        "Luminia Slides",
                        105, 340,
                        900, 60,
                        30,
                        "#cccccc"
                    )
                ],
                "notes": ""
            },
            {
                "background": "#151515",
                "objects": [
                    text_object(
                        "Section Title",
                        90, 80,
                        1100, 80,
                        52,
                        "#ffffff",
                        True
                    ),
                    text_object(
                        "Add your content here.",
                        110, 220,
                        1000, 200,
                        34,
                        "#dddddd"
                    )
                ],
                "notes": ""
            }
        ]

    if name == "Minimal":
        return [
            {
                "background": "#ffffff",
                "objects": [
                    text_object(
                        "Minimal",
                        100, 270,
                        1000, 100,
                        64,
                        "#222222",
                        True
                    )
                ],
                "notes": ""
            },
            {
                "background": "#ffffff",
                "objects": [
                    text_object(
                        "Title",
                        100, 100,
                        1000, 80,
                        48,
                        "#222222",
                        True
                    ),
                    line_object(
                        100, 190,
                        1100, 190,
                        "#222222",
                        3
                    ),
                    text_object(
                        "Content",
                        100, 240,
                        1000, 250,
                        32,
                        "#555555"
                    )
                ],
                "notes": ""
            }
        ]

    return [blank_slide()]


SLIDE_TEMPLATES = {
    "Blank": "Empty presentation.",
    "Modern": "Clean modern design.",
    "Business": "Professional presentation.",
    "School": "School project.",
    "Science": "Science and research.",
    "Creative": "Creative design.",
    "Nature": "Nature theme.",
    "Dark": "Dark presentation.",
    "Minimal": "Minimal design."
}


# ============================================================
# ROOT
# ============================================================

root = tk.Tk()
root.title(APP_NAME)
root.geometry("1400x850")
root.minsize(900, 600)


# ============================================================
# TOP TOOLBAR
# ============================================================

toolbar = tk.Frame(
    root,
    bg="#eeeeee"
)

toolbar.pack(
    side="top",
    fill="x"
)


def tool(text, command):
    return tk.Button(
        toolbar,
        text=text,
        command=command,
        relief="flat",
        bg="#eeeeee",
        padx=7,
        pady=5
    )


# ============================================================
# LEFT
# ============================================================

left = tk.Frame(
    root,
    width=220,
    bg="#dddddd"
)

left.pack(
    side="left",
    fill="y"
)

tk.Label(
    left,
    text="Slides",
    font=("Segoe UI", 14, "bold"),
    bg="#dddddd"
).pack(
    pady=10
)

thumb_canvas = tk.Canvas(
    left,
    bg="#cccccc",
    highlightthickness=0
)

thumb_scroll = ttk.Scrollbar(
    left,
    orient="vertical",
    command=thumb_canvas.yview
)

thumb_frame = tk.Frame(
    thumb_canvas,
    bg="#cccccc"
)

thumb_canvas.create_window(
    (0, 0),
    window=thumb_frame,
    anchor="nw"
)

thumb_canvas.configure(
    yscrollcommand=thumb_scroll.set
)

thumb_canvas.pack(
    side="left",
    fill="both",
    expand=True
)

thumb_scroll.pack(
    side="right",
    fill="y"
)


# ============================================================
# CENTER
# ============================================================

center = tk.Frame(
    root,
    bg="#777777"
)

center.pack(
    side="left",
    fill="both",
    expand=True
)

slide_area = tk.Frame(
    center,
    bg="#777777"
)

slide_area.pack(
    fill="both",
    expand=True,
    padx=20,
    pady=20
)

slide_canvas = tk.Canvas(
    slide_area,
    bg="white",
    highlightthickness=0
)

slide_canvas.pack(
    fill="both",
    expand=True
)


# ============================================================
# RIGHT
# ============================================================

right = tk.Frame(
    root,
    width=220,
    bg="#eeeeee"
)

right.pack(
    side="right",
    fill="y"
)

tk.Label(
    right,
    text="Properties",
    font=("Segoe UI", 14, "bold"),
    bg="#eeeeee"
).pack(
    pady=10
)


# ============================================================
# HISTORY
# ============================================================

def push_undo():
    undo_stack.append(
        copy.deepcopy(slides)
    )

    if len(undo_stack) > 50:
        undo_stack.pop(0)

    redo_stack.clear()


def undo():
    global slides
    global current_slide
    global selected_object

    if not undo_stack:
        return

    redo_stack.append(
        copy.deepcopy(slides)
    )

    slides = undo_stack.pop()

    current_slide = min(
        current_slide,
        len(slides) - 1
    )

    selected_object = None

    close_text_editor()

    refresh_thumbnails()
    draw_slide()


def redo():
    global slides

    if not redo_stack:
        return

    undo_stack.append(
        copy.deepcopy(slides)
    )

    slides = redo_stack.pop()

    close_text_editor()

    refresh_thumbnails()
    draw_slide()


# ============================================================
# DRAW
# ============================================================

def sx(value):
    return value * zoom


def sy(value):
    return value * zoom


def draw_slide():
    slide_canvas.delete("all")

    if not slides:
        return

    slide = slides[current_slide]

    slide_canvas.configure(
        bg=slide["background"]
    )

    slide_canvas.image_refs = []

    for index, obj in enumerate(
        slide["objects"]
    ):
        draw_object(
            obj,
            index
        )


def draw_object(obj, index):

    selected = (
        selected_object == index
    )

    outline = (
        "#2675e8"
        if selected
        else ""
    )

    if obj["type"] == "text":

        item = slide_canvas.create_text(
            sx(obj["x"]),
            sy(obj["y"]),
            text=obj["text"],
            fill=obj.get(
                "color",
                "#111111"
            ),
            font=(
                "Arial",
                max(
                    5,
                    int(
                        obj.get(
                            "size",
                            32
                        ) * zoom
                    )
                ),
                "bold"
                if obj.get(
                    "bold",
                    False
                )
                else "normal"
            ),
            anchor="nw",
            width=sx(
                obj.get(
                    "width",
                    500
                )
            )
        )

    elif obj["type"] == "rect":

        item = slide_canvas.create_rectangle(
            sx(obj["x"]),
            sy(obj["y"]),
            sx(
                obj["x"] +
                obj["width"]
            ),
            sy(
                obj["y"] +
                obj["height"]
            ),
            fill=obj.get(
                "fill",
                "#dddddd"
            ),
            outline=outline,
            width=3 if selected else 1
        )

    elif obj["type"] == "circle":

        item = slide_canvas.create_oval(
            sx(obj["x"]),
            sy(obj["y"]),
            sx(
                obj["x"] +
                obj["width"]
            ),
            sy(
                obj["y"] +
                obj["height"]
            ),
            fill=obj.get(
                "fill",
                "#dddddd"
            ),
            outline=outline,
            width=3 if selected else 1
        )

    elif obj["type"] == "line":

        item = slide_canvas.create_line(
            sx(obj["x"]),
            sy(obj["y"]),
            sx(obj["x2"]),
            sy(obj["y2"]),
            fill=obj.get(
                "fill",
                "#222222"
            ),
            width=max(
                1,
                obj.get(
                    "width",
                    4
                ) * zoom
            )
        )

    elif obj["type"] == "image":

        if not os.path.exists(
            obj["path"]
        ):
            return

        try:
            image = Image.open(
                obj["path"]
            )

            image.thumbnail(
                (
                    max(
                        1,
                        int(
                            obj["width"] *
                            zoom
                        )
                    ),
                    max(
                        1,
                        int(
                            obj["height"] *
                            zoom
                        )
                    )
                )
            )

            photo = ImageTk.PhotoImage(
                image
            )

            slide_canvas.image_refs.append(
                photo
            )

            item = slide_canvas.create_image(
                sx(obj["x"]),
                sy(obj["y"]),
                image=photo,
                anchor="nw"
            )

        except Exception:
            return

    else:
        return

    slide_canvas.tag_bind(
        item,
        "<Button-1>",
        lambda event, i=index:
        select_object(i)
    )

    slide_canvas.tag_bind(
        item,
        "<B1-Motion>",
        lambda event, i=index:
        drag_object(event, i)
    )

    slide_canvas.tag_bind(
        item,
        "<Double-Button-1>",
        lambda event, i=index:
        start_text_edit(i)
    )


# ============================================================
# SELECTION
# ============================================================

def select_object(index):
    global selected_object

    close_text_editor()

    selected_object = index

    draw_slide()


# ============================================================
# DRAGGING
# ============================================================

drag_state = None


def drag_object(event, index):
    global drag_state

    if editing_index is not None:
        return

    if drag_state is None:
        drag_state = {
            "x": event.x,
            "y": event.y,
            "index": index
        }

        return

    dx = (
        event.x -
        drag_state["x"]
    ) / zoom

    dy = (
        event.y -
        drag_state["y"]
    ) / zoom

    obj = slides[
        current_slide
    ]["objects"][index]

    obj["x"] += dx
    obj["y"] += dy

    drag_state["x"] = event.x
    drag_state["y"] = event.y

    draw_slide()


def end_drag(event=None):
    global drag_state

    if drag_state is not None:
        drag_state = None


slide_canvas.bind(
    "<ButtonRelease-1>",
    end_drag
)


# ============================================================
# INLINE TEXT EDITOR
# ============================================================

def start_text_edit(index):
    global editing_widget
    global editing_index
    global selected_object

    obj = slides[
        current_slide
    ]["objects"][index]

    if obj["type"] != "text":
        return

    close_text_editor()

    selected_object = index

    editing_index = index

    draw_slide()

    # Actual Tkinter Text widget.
    # This is what makes typing work.
    editing_widget = tk.Text(
        slide_area,
        wrap="word",
        undo=True,
        font=(
            "Arial",
            max(
                8,
                int(
                    obj.get(
                        "size",
                        32
                    ) * zoom
                )
            ),
            "bold"
            if obj.get(
                "bold",
                False
            )
            else "normal"
        ),
        bg="white",
        fg=obj.get(
            "color",
            "#111111"
        ),
        insertbackground="black",
        relief="solid",
        bd=2,
        padx=5,
        pady=5
    )

    editing_widget.insert(
        "1.0",
        obj["text"]
    )

    editing_widget.place(
        x=slide_canvas.winfo_x()
        + sx(obj["x"]),
        y=slide_canvas.winfo_y()
        + sy(obj["y"]),
        width=max(
            50,
            sx(obj["width"])
        ),
        height=max(
            40,
            sy(obj["height"])
        )
    )

    editing_widget.focus_set()

    editing_widget.bind(
        "<Control-Return>",
        lambda event: finish_text_edit()
    )

    editing_widget.bind(
        "<Escape>",
        lambda event: cancel_text_edit()
    )


def finish_text_edit():
    global editing_widget
    global editing_index

    if editing_widget is None:
        return

    obj = slides[
        current_slide
    ]["objects"][editing_index]

    push_undo()

    obj["text"] = editing_widget.get(
        "1.0",
        "end-1c"
    )

    editing_widget.destroy()

    editing_widget = None
    editing_index = None

    draw_slide()


def cancel_text_edit():
    global editing_widget
    global editing_index

    if editing_widget is not None:
        editing_widget.destroy()

    editing_widget = None
    editing_index = None

    draw_slide()


def close_text_editor():
    global editing_widget
    global editing_index

    if editing_widget is not None:
        try:
            obj = slides[
                current_slide
            ]["objects"][
                editing_index
            ]

            obj["text"] = editing_widget.get(
                "1.0",
                "end-1c"
            )

            editing_widget.destroy()

        except Exception:
            pass

    editing_widget = None
    editing_index = None


# ============================================================
# SLIDE OPERATIONS
# ============================================================

def add_slide():
    push_undo()

    slides.insert(
        current_slide + 1,
        blank_slide()
    )

    set_slide(
        current_slide + 1
    )


def duplicate_slide():
    push_undo()

    slides.insert(
        current_slide + 1,
        copy.deepcopy(
            slides[current_slide]
        )
    )

    set_slide(
        current_slide + 1
    )


def delete_slide():
    global current_slide

    if len(slides) <= 1:
        messagebox.showinfo(
            "Luminia Slides",
            "You need at least one slide."
        )
        return

    push_undo()

    close_text_editor()

    slides.pop(
        current_slide
    )

    current_slide = min(
        current_slide,
        len(slides) - 1
    )

    refresh_thumbnails()
    draw_slide()


def set_slide(index):
    global current_slide
    global selected_object

    close_text_editor()

    current_slide = max(
        0,
        min(
            index,
            len(slides) - 1
        )
    )

    selected_object = None

    refresh_thumbnails()
    draw_slide()


# ============================================================
# OBJECTS
# ============================================================

def add_text():
    push_undo()

    slides[
        current_slide
    ]["objects"].append(
        text_object(
            "Type here",
            100,
            100,
            600,
            120,
            40
        )
    )

    selected = len(
        slides[current_slide]["objects"]
    ) - 1

    refresh_thumbnails()
    draw_slide()

    start_text_edit(
        selected
    )


def add_rectangle():
    push_undo()

    color = colorchooser.askcolor(
        title="Rectangle Color"
    )[1]

    if not color:
        color = "#dddddd"

    slides[
        current_slide
    ]["objects"].append(
        rect_object(
            150,
            150,
            300,
            180,
            color
        )
    )

    draw_slide()


def add_circle():
    push_undo()

    color = colorchooser.askcolor(
        title="Circle Color"
    )[1]

    if not color:
        color = "#dddddd"

    slides[
        current_slide
    ]["objects"].append(
        circle_object(
            200,
            180,
            200,
            200,
            color
        )
    )

    draw_slide()


def add_line():
    push_undo()

    slides[
        current_slide
    ]["objects"].append(
        line_object(
            150,
            150,
            600,
            150
        )
    )

    draw_slide()


def add_image():
    path = filedialog.askopenfilename(
        filetypes=[
            (
                "Images",
                "*.png *.jpg *.jpeg *.gif *.bmp"
            ),
            (
                "All files",
                "*.*"
            )
        ]
    )

    if not path:
        return

    push_undo()

    slides[
        current_slide
    ]["objects"].append(
        {
            "type": "image",
            "path": path,
            "x": 200,
            "y": 150,
            "width": 500,
            "height": 300
        }
    )

    draw_slide()


def delete_object():
    global selected_object

    if selected_object is None:
        return

    close_text_editor()

    push_undo()

    slides[
        current_slide
    ]["objects"].pop(
        selected_object
    )

    selected_object = None

    draw_slide()


# ============================================================
# THUMBNAILS
# ============================================================

def refresh_thumbnails():

    for child in thumb_frame.winfo_children():
        child.destroy()

    for index, slide in enumerate(
        slides
    ):

        frame = tk.Frame(
            thumb_frame,
            bg=(
                "#ffffff"
                if index == current_slide
                else "#dddddd"
            ),
            bd=2,
            relief="solid"
        )

        frame.pack(
            padx=10,
            pady=8
        )

        thumb = tk.Canvas(
            frame,
            width=180,
            height=105,
            bg=slide["background"],
            highlightthickness=0
        )

        thumb.pack(
            padx=5,
            pady=5
        )

        scale = 0.14

        for obj in slide["objects"]:

            if obj["type"] == "text":

                thumb.create_text(
                    obj["x"] * scale,
                    obj["y"] * scale,
                    text=obj["text"][:25],
                    fill=obj.get(
                        "color",
                        "#111111"
                    ),
                    font=(
                        "Arial",
                        max(
                            5,
                            int(
                                obj.get(
                                    "size",
                                    30
                                ) * scale
                            )
                        ),
                        "bold"
                        if obj.get(
                            "bold",
                            False
                        )
                        else "normal"
                    ),
                    anchor="nw"
                )

            elif obj["type"] == "rect":

                thumb.create_rectangle(
                    obj["x"] * scale,
                    obj["y"] * scale,
                    (
                        obj["x"] +
                        obj["width"]
                    ) * scale,
                    (
                        obj["y"] +
                        obj["height"]
                    ) * scale,
                    fill=obj.get(
                        "fill",
                        "#dddddd"
                    ),
                    outline=""
                )

            elif obj["type"] == "circle":

                thumb.create_oval(
                    obj["x"] * scale,
                    obj["y"] * scale,
                    (
                        obj["x"] +
                        obj["width"]
                    ) * scale,
                    (
                        obj["y"] +
                        obj["height"]
                    ) * scale,
                    fill=obj.get(
                        "fill",
                        "#dddddd"
                    ),
                    outline=""
                )

        tk.Label(
            frame,
            text=f"Slide {index + 1}",
            bg=frame["bg"]
        ).pack(
            pady=(0, 5)
        )

        frame.bind(
            "<Button-1>",
            lambda event, i=index:
            set_slide(i)
        )

        thumb.bind(
            "<Button-1>",
            lambda event, i=index:
            set_slide(i)
        )

    thumb_frame.update_idletasks()

    thumb_canvas.configure(
        scrollregion=thumb_canvas.bbox(
            "all"
        )
    )


# ============================================================
# SAVE / OPEN
# ============================================================

def save_presentation():
    global current_file

    if current_file is None:
        save_as_presentation()
    else:
        save_ssp(
            current_file
        )


def save_as_presentation():
    global current_file

    path = filedialog.asksaveasfilename(
        defaultextension=".ssp",
        filetypes=[
            (
                "Luminia Slides",
                "*.ssp"
            ),
            (
                "JSON",
                "*.json"
            )
        ]
    )

    if not path:
        return

    current_file = path

    save_ssp(path)


def save_ssp(path):
    close_text_editor()

    try:
        with open(
            path,
            "w",
            encoding="utf-8"
        ) as file:

            json.dump(
                {
                    "version": APP_VERSION,
                    "slides": slides
                },
                file,
                indent=2,
                ensure_ascii=False
            )

        root.title(
            f"{APP_NAME} - "
            f"{os.path.basename(path)}"
        )

    except Exception as error:
        messagebox.showerror(
            "Save error",
            str(error)
        )


def open_presentation():
    global slides
    global current_slide
    global current_file
    global selected_object

    path = filedialog.askopenfilename(
        filetypes=[
            (
                "Luminia Slides",
                "*.ssp"
            ),
            (
                "JSON",
                "*.json"
            )
        ]
    )

    if not path:
        return

    try:
        with open(
            path,
            "r",
            encoding="utf-8"
        ) as file:

            data = json.load(file)

        slides = data.get(
            "slides",
            [blank_slide()]
        )

        if not slides:
            slides = [
                blank_slide()
            ]

        current_slide = 0
        selected_object = None
        current_file = path

        refresh_thumbnails()
        draw_slide()

        root.title(
            f"{APP_NAME} - "
            f"{os.path.basename(path)}"
        )

    except Exception as error:
        messagebox.showerror(
            "Open error",
            str(error)
        )


# ============================================================
# TEMPLATE CHOOSER
# ============================================================

def show_template_chooser():
    chooser = tk.Toplevel(root)

    chooser.title(
        "Luminia Slides - New Presentation"
    )

    chooser.geometry(
        "1000x700"
    )

    chooser.transient(root)
    chooser.grab_set()

    tk.Label(
        chooser,
        text="Choose a presentation template",
        font=("Segoe UI", 24, "bold")
    ).pack(
        pady=(20, 5)
    )

    tk.Label(
        chooser,
        text="Choose a starting design.",
        font=("Segoe UI", 11),
        fg="#666666"
    ).pack(
        pady=(0, 15)
    )

    area = tk.Frame(
        chooser
    )

    area.pack(
        fill="both",
        expand=True,
        padx=20
    )

    gallery = tk.Canvas(
        area,
        highlightthickness=0
    )

    scroll = ttk.Scrollbar(
        area,
        orient="vertical",
        command=gallery.yview
    )

    cards_frame = tk.Frame(
        gallery
    )

    gallery.create_window(
        (0, 0),
        window=cards_frame,
        anchor="nw"
    )

    gallery.configure(
        yscrollcommand=scroll.set
    )

    gallery.pack(
        side="left",
        fill="both",
        expand=True
    )

    scroll.pack(
        side="right",
        fill="y"
    )

    selected = {
        "name": "Blank"
    }

    cards = {}

    def select(name):

        selected["name"] = name

        for card in cards.values():
            card.configure(
                highlightthickness=1,
                highlightbackground="#aaaaaa"
            )

        cards[name].configure(
            highlightthickness=3,
            highlightbackground="#2675e8"
        )

    for index, name in enumerate(
        SLIDE_TEMPLATES
    ):

        row = index // 3
        column = index % 3

        card = tk.Frame(
            cards_frame,
            width=280,
            height=210,
            bg="white",
            highlightbackground="#aaaaaa",
            highlightthickness=1
        )

        card.grid(
            row=row,
            column=column,
            padx=15,
            pady=15
        )

        card.grid_propagate(False)

        preview = tk.Canvas(
            card,
            width=240,
            height=125,
            bg="white",
            highlightthickness=0
        )

        preview.pack(
            pady=10
        )

        sample = make_template(
            name
        )[0]

        preview.configure(
            bg=sample["background"]
        )

        scale = 0.18

        for obj in sample["objects"]:

            if obj["type"] == "rect":

                preview.create_rectangle(
                    obj["x"] * scale,
                    obj["y"] * scale,
                    (
                        obj["x"] +
                        obj["width"]
                    ) * scale,
                    (
                        obj["y"] +
                        obj["height"]
                    ) * scale,
                    fill=obj.get(
                        "fill",
                        "#dddddd"
                    ),
                    outline=""
                )

            elif obj["type"] == "circle":

                preview.create_oval(
                    obj["x"] * scale,
                    obj["y"] * scale,
                    (
                        obj["x"] +
                        obj["width"]
                    ) * scale,
                    (
                        obj["y"] +
                        obj["height"]
                    ) * scale,
                    fill=obj.get(
                        "fill",
                        "#dddddd"
                    ),
                    outline=""
                )

            elif obj["type"] == "text":

                preview.create_text(
                    obj["x"] * scale,
                    obj["y"] * scale,
                    text=obj["text"][:25],
                    fill=obj.get(
                        "color",
                        "#111111"
                    ),
                    font=(
                        "Arial",
                        max(
                            6,
                            int(
                                obj.get(
                                    "size",
                                    30
                                ) * scale
                            )
                        ),
                        "bold"
                        if obj.get(
                            "bold",
                            False
                        )
                        else "normal"
                    ),
                    anchor="nw"
                )

        tk.Label(
            card,
            text=name,
            font=("Segoe UI", 12, "bold"),
            bg="white"
        ).pack()

        tk.Label(
            card,
            text=SLIDE_TEMPLATES[name],
            font=("Segoe UI", 8),
            fg="#666666",
            bg="white"
        ).pack()

        cards[name] = card

        card.bind(
            "<Button-1>",
            lambda event, n=name:
            select(n)
        )

        preview.bind(
            "<Button-1>",
            lambda event, n=name:
            select(n)
        )

    select("Blank")

    cards_frame.update_idletasks()

    gallery.configure(
        scrollregion=gallery.bbox(
            "all"
        )
    )

    bottom = tk.Frame(
        chooser
    )

    bottom.pack(
        fill="x",
        pady=15,
        padx=20
    )

    def create():

        global slides
        global current_slide
        global current_file
        global selected_object

        close_text_editor()

        name = selected["name"]

        slides = copy.deepcopy(
            make_template(name)
        )

        if not slides:
            slides = [
                blank_slide()
            ]

        current_slide = 0
        current_file = None
        selected_object = None

        refresh_thumbnails()
        draw_slide()

        root.title(
            f"{APP_NAME} - {name}"
        )

        chooser.destroy()

    tk.Button(
        bottom,
        text="Cancel",
        width=12,
        command=chooser.destroy
    ).pack(
        side="right",
        padx=5
    )

    tk.Button(
        bottom,
        text="Create",
        width=14,
        bg="#2675e8",
        fg="white",
        command=create
    ).pack(
        side="right"
    )


# ============================================================
# TOOLBAR BUTTONS
# ============================================================

tool(
    "New",
    show_template_chooser
).pack(side="left")

tool(
    "Open",
    open_presentation
).pack(side="left")

tool(
    "Save",
    save_presentation
).pack(side="left")

tool(
    "Save As",
    save_as_presentation
).pack(side="left")

tool(
    "Undo",
    undo
).pack(side="left")

tool(
    "Redo",
    redo
).pack(side="left")

tool(
    "Add Slide",
    add_slide
).pack(side="left")

tool(
    "Duplicate",
    duplicate_slide
).pack(side="left")

tool(
    "Delete Slide",
    delete_slide
).pack(side="left")

tool(
    "Text",
    add_text
).pack(side="left")

tool(
    "Rectangle",
    add_rectangle
).pack(side="left")

tool(
    "Circle",
    add_circle
).pack(side="left")

tool(
    "Line",
    add_line
).pack(side="left")

tool(
    "Image",
    add_image
).pack(side="left")

tool(
    "Delete Object",
    delete_object
).pack(side="left")


# ============================================================
# KEYBOARD
# ============================================================

root.bind(
    "<Control-n>",
    lambda event:
    show_template_chooser()
)

root.bind(
    "<Control-o>",
    lambda event:
    open_presentation()
)

root.bind(
    "<Control-s>",
    lambda event:
    save_presentation()
)

root.bind(
    "<Control-z>",
    lambda event:
    undo()
)

root.bind(
    "<Control-y>",
    lambda event:
    redo()
)

root.bind(
    "<Delete>",
    lambda event:
    delete_object()
)


# ============================================================
# START
# ============================================================

slides = [
    blank_slide()
]

refresh_thumbnails()
draw_slide()

root.after(
    300,
    show_template_chooser
)

root.mainloop()