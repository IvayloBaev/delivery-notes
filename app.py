"""
Delivery notes generator - the program window (Tkinter).

This is the entry point and the file the .exe is built from.
The actual work (reading, delivery notes, TOTAL) is in main.py - here are only the buttons:
  "Choose file"          -> choose_file   - picks the order table for the day
  "Make delivery notes"  -> make_receipts - calls main() and shows "Done" or the error
  "Open folder"          -> open_folder   - opens the delivery notes folder in Explorer

Button images, logo and icon are in data/.

Build the .exe (from the project folder):
  py -m PyInstaller --onefile --windowed --icon=data/app_icon.ico --name DeliveryNotes app.py
  -> the result is dist/DeliveryNotes.exe; copy it next to data/, settings.txt and last_number.txt
"""

from tkinter import messagebox, filedialog
import tkinter as tk
from pathlib import Path
import os
from main import main, SETTINGS_PATH
import sys

# Always work from the program folder (where data/, settings.txt etc. are),
# no matter how it was started: double click, shortcut or another folder.
# All paths in the program are relative ('data/template.xlsx'), so this matters.
# sys.frozen exists only in the PyInstaller .exe.
if getattr(sys, 'frozen', False):
    os.chdir(Path(sys.executable).parent)
else:
    os.chdir(Path(__file__).parent)

BG_COLOR = "#fbd9c5"

# Remember the state between button clicks (changed with `global` in the functions)
selected_file = ''          # full path to the chosen table ('' = not chosen yet)
folder = ''                 # folder of the last created delivery notes ('' = none yet)


def choose_file():
    """'Choose file': open a file dialog (.xlsx only) and show the chosen name."""
    global selected_file
    file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
    if not file_path:           # the user pressed Cancel
        return
    selected_file = file_path
    file_name = Path(selected_file).name
    file_label.config(text=f"File: {file_name}")


def make_receipts():
    """'Make delivery notes': run main() and show the result or the error.

    The .exe has no console, so every error is shown as a message box.
    """
    global folder
    if not selected_file:
        messagebox.showwarning(title="No file", message="Please choose a file first.")
        return
    try:
        count, folder = main(selected_file)
        messagebox.showinfo(title="Done",
                            message=f"The delivery notes are ready!\n\n"
                                    f"{count} delivery notes + TOTAL.xlsx\n"
                                    f"in folder {folder}")
    # Our own errors with a clear message (wrong date in the name, unknown product, invalid quantity...)
    except ValueError as error:
        messagebox.showerror(title="Error", message=str(error))
    # A file that is open in Excel cannot be overwritten
    except PermissionError as error:
        messagebox.showerror(title="Error",
                             message=f"The file {error.filename} is open. Close it and run again.")
    # Missing template.xlsx, mapping.xlsx, settings.txt, last_number.txt...
    except FileNotFoundError as error:
        messagebox.showerror(title="Error",
                             message=f"File not found: {error.filename} - check the name and the folder.")
    # Must be last: Exception catches everything, so the ones above would never be reached
    except Exception as error:
        messagebox.showerror(title="Error",
                             message=f"Unexpected error: {error}")


def open_folder():
    """'Open folder': open the folder of the last run, or the main delivery notes folder.

    os.startfile works on Windows only.
    """
    if folder:
        os.startfile(folder)
    else:
        receipts_root = Path(Path(SETTINGS_PATH).read_text(encoding="utf-8").strip())
        receipts_root.mkdir(parents=True, exist_ok=True)
        os.startfile(receipts_root)


# ── THE WINDOW ────────────────────────────────────────────────────────────────
# The order of .pack() calls = the order from top to bottom in the window.

window = tk.Tk()
window.geometry("1000x650")
window.title("Delivery Notes")
window.config(background=BG_COLOR)

# Window and taskbar icon (the .exe file icon comes from --icon=...ico in PyInstaller)
icon = tk.PhotoImage(file="data/icon.png")
window.iconphoto(True, icon)

logo = tk.PhotoImage(file="data/logo.png")
logo_label = tk.Label(window, image=logo, bg=BG_COLOR)
logo_label.pack(pady=20)

# Image buttons without border or grey background when clicked:
#   bd=0, relief="flat", highlightthickness=0 -> no border
#   activebackground=BG_COLOR                 -> background stays the same when clicked
#   command=choose_file (NO brackets)         -> called on click, not right away
choose_img = tk.PhotoImage(file="data/choose_file.png")
choose_button = tk.Button(window, image=choose_img, command=choose_file,
                          bg=BG_COLOR, activebackground=BG_COLOR,
                          bd=0, relief="flat", highlightthickness=0, cursor="hand2")
choose_button.pack(pady=5)

file_label = tk.Label(window, text="File: not chosen", bg=BG_COLOR, font=("Arial", 14))
file_label.pack(pady=5)

make_button_img = tk.PhotoImage(file="data/make_receipts.png")
make_button = tk.Button(window, image=make_button_img, command=make_receipts,
                        bg=BG_COLOR, activebackground=BG_COLOR,
                        bd=0, relief="flat", highlightthickness=0, cursor="hand2")
make_button.pack(pady=5)

open_folder_img = tk.PhotoImage(file="data/open_folder.png")
open_folder_button = tk.Button(window, image=open_folder_img, command=open_folder,
                               bg=BG_COLOR, activebackground=BG_COLOR,
                               bd=0, relief="flat", highlightthickness=0, cursor="hand2")
open_folder_button.pack(pady=5)

# Start the window and wait for clicks
window.mainloop()
