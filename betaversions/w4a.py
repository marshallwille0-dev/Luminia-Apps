import os
import html
from kivy.app import App
from kivy.metrics import dp
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.button import Button
from kivy.uix.spinner import Spinner
from kivy.uix.textinput import TextInput
from kivy.uix.label import Label
from kivy.uix.popup import Popup
from kivy.uix.scrollview import ScrollView
from kivy.core.window import Window


class WordpyApp(App):

    def build(self):
        self.title = "Wordpy Mobile"

        root = BoxLayout(
            orientation="vertical",
            spacing=dp(4),
            padding=dp(5)
        )

        # -------------------------
        # TOP BAR
        # -------------------------

        top = BoxLayout(
            size_hint_y=None,
            height=dp(55),
            spacing=dp(5)
        )

        title = Label(
            text="[b]Wordpy[/b]  Mobile",
            markup=True,
            font_size=dp(22)
        )

        top.add_widget(title)

        new_btn = Button(
            text="New",
            size_hint_x=None,
            width=dp(70)
        )
        new_btn.bind(on_press=self.new_document)
        top.add_widget(new_btn)

        save_btn = Button(
            text="Save",
            size_hint_x=None,
            width=dp(70)
        )
        save_btn.bind(on_press=self.save_document)
        top.add_widget(save_btn)

        root.add_widget(top)

        # -------------------------
        # TOOLBAR
        # -------------------------

        toolbar_scroll = ScrollView(
            size_hint_y=None,
            height=dp(52),
            do_scroll_y=False
        )

        toolbar = BoxLayout(
            orientation="horizontal",
            size_hint_x=None,
            width=dp(650),
            spacing=dp(4)
        )
    
        bold = Button(
        text="B",
        size_hint_x=None,
        width=dp(55)
        )
        toolbar.add_widget(bold)

        italic = Button(
            text="I",
            size_hint_x=None,
            width=dp(55)
        )
        toolbar.add_widget(italic)

        underline = Button(
            text="U",
            size_hint_x=None,
            width=dp(55)
        )
        toolbar.add_widget(underline)

        toolbar.add_widget(
            Label(
                text=" Size ",
                size_hint_x=None,
                width=dp(45)
            )
        )

        self.size_spinner = Spinner(
            text="16",
            values=(
                "10",
                "12",
                "14",
                "16",
                "18",
                "20",
                "24",
                "28",
                "32",
            ),
            size_hint_x=None,
            width=dp(75)
        )
        self.size_spinner.bind(
            text=self.change_size
        )

        toolbar.add_widget(
            self.size_spinner
        )

        left = Button(
            text="Left",
            size_hint_x=None,
            width=dp(65)
        )
        left.bind(
            on_press=lambda x:
            self.set_alignment("left")
        )
        toolbar.add_widget(left)

        center = Button(
            text="Center",
            size_hint_x=None,
            width=dp(80)
        )
        center.bind(
            on_press=lambda x:
            self.set_alignment("center")
        )
        toolbar.add_widget(center)

        right = Button(
            text="Right",
            size_hint_x=None,
            width=dp(70)
        )
        right.bind(
            on_press=lambda x:
            self.set_alignment("right")
        )
        toolbar.add_widget(right)

        copy = Button(
            text="Copy",
            size_hint_x=None,
            width=dp(65)
        )
        copy.bind(
            on_press=self.copy_text
        )
        toolbar.add_widget(copy)

        clear = Button(
            text="Clear",
            size_hint_x=None,
            width=dp(65)
        )
        clear.bind(
            on_press=self.clear_document
        )
        toolbar.add_widget(clear)

        toolbar_scroll.add_widget(toolbar)
        root.add_widget(toolbar_scroll)

        # -------------------------
        # DOCUMENT
        # -------------------------

        document_scroll = ScrollView(
            do_scroll_x=False,
            do_scroll_y=True
        )

        self.editor = TextInput(
            text="",
            hint_text="Start typing your document...",
            multiline=True,
            font_size=dp(16),
            background_color=(1, 1, 1, 1),
            foreground_color=(0, 0, 0, 1),
            padding=[
                dp(20),
                dp(20),
                dp(20),
                dp(20)
            ],
            cursor_color=(0, 0, 0, 1),
            size_hint_y=None
        )

        # Make the document tall like a page.
        self.editor.bind(
            minimum_height=self.editor.setter(
                "height"
            )
        )

        self.editor.height = dp(900)

        document_scroll.add_widget(
            self.editor
        )

        root.add_widget(
            document_scroll
        )

        # -------------------------
        # STATUS BAR
        # -------------------------

        self.status = Label(
            text="Words: 0 | Characters: 0",
            size_hint_y=None,
            height=dp(32),
            halign="left"
        )

        self.editor.bind(
            text=self.update_status
        )

        root.add_widget(
            self.status
        )

        self.update_status()

        return root

    # -------------------------
    # DOCUMENT FUNCTIONS
    # -------------------------

    def new_document(self, instance):
        self.editor.text = ""

    def save_document(self, instance):

        path = os.path.join(
            self.user_data_dir,
            "wordpy_document.txt"
        )

        try:
            with open(
                path,
                "w",
                encoding="utf-8"
            ) as file:
                file.write(
                    self.editor.text
                )

            self.message(
                "Saved",
                "Document saved successfully."
            )

        except Exception as error:
            self.message(
                "Save Error",
                str(error)
            )

    # -------------------------
    # FORMATTING
    # -------------------------

    def change_size(self, spinner, value):

        try:
            self.editor.font_size = dp(
                int(value)
            )
        except ValueError:
            pass

    def set_alignment(self, alignment):
        self.editor.halign = alignment

    # -------------------------
    # CLIPBOARD
    # -------------------------

    def copy_text(self, instance):

        text = self.editor.text

        if text:
            from kivy.core.clipboard import Clipboard

            Clipboard.copy(text)

            self.message(
                "Copied",
                "Document copied to clipboard."
            )

    # -------------------------
    # CLEAR
    # -------------------------

    def clear_document(self, instance):
        self.editor.text = ""

    # -------------------------
    # WORD COUNT
    # -------------------------

    def update_status(self, *args):

        text = self.editor.text

        words = (
            len(text.split())
            if text.strip()
            else 0
        )

        characters = len(text)

        self.status.text = (
            f"Words: {words} | "
            f"Characters: {characters}"
        )

    # -------------------------
    # MESSAGE
    # -------------------------

    def message(self, title, message):

        popup = Popup(
            title=title,
            content=Label(
                text=message
            ),
            size_hint=(0.8, 0.3)
        )

        popup.open()


if __name__ == "__main__":
    WordpyApp().run()