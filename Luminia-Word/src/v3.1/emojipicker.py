import tkinter as tk

root = tk.Tk()
text = tk.Text(root)
text.pack()

def open_picker(event=None):
    popup = tk.Toplevel(root)
    popup.title("Symbols")
    for i, symbol in enumerate("😀 ❤️ ⭐ ✓ ☀ ♫"):
        tk.Button(
            popup, text=symbol, font=("Segoe UI Emoji", 18),
            command=lambda s=symbol: (text.insert("insert", s), popup.destroy())
        ).grid(row=i // 3, column=i % 3, padx=4, pady=4)

root.bind("<Control-period>", open_picker)
root.mainloop()