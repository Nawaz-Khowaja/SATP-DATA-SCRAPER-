from datetime import datetime
from pathlib import Path
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from satp_fetcher import download_and_export_workbook

# ==========================================
# SATP DOWNLOADER 2.0
# GUI, PREVIEW, LOGS, FOLDER, DARK MODE
# ==========================================

DATASETS = [
    "Fatalities",
    "Major Incidents",
    "Suicide Attacks",
    "Arms Recovery",
    "Explosions",
    "Arrests",
    "Surrenders",
    "Other Data",
    "Terrorism-related Incidents",
    "Official Data",
    "Archive Data",
]

# ==========================================
# PROJECT DIRECTORIES
# ==========================================

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
LOG_DIR = BASE_DIR / "logs"
LOG_FILE = LOG_DIR / "activity.log"

DATA_DIR.mkdir(exist_ok=True)
LOG_DIR.mkdir(exist_ok=True)

# ==========================================
# MAIN WINDOW
# ==========================================

root = tk.Tk()
root.title("SATP Pakistan Data Downloader 2.0")
root.geometry("850x850")
root.minsize(600, 600)

style = ttk.Style()
style.theme_use("clam")

dark_mode = tk.BooleanVar(value=False)
cancel_event = threading.Event()
download_thread: threading.Thread | None = None

# ==========================================
# COLOR THEMES
# ==========================================

THEMES = {
    "light": {
        "background": "#f2f4f7",
        "card": "#ffffff",
        "foreground": "#202938",
        "secondary": "#65758b",
        "accent": "#245a91",
        "border": "#cbd5e1",
        "text_bg": "#ffffff",
        "text_fg": "#202938",
        "button": "#e4eaf2",
    },
    "dark": {
        "background": "#18212f",
        "card": "#253247",
        "foreground": "#f1f5f9",
        "secondary": "#b0bfd1",
        "accent": "#60a5fa",
        "border": "#46566d",
        "text_bg": "#111827",
        "text_fg": "#f1f5f9",
        "button": "#35465e",
    },
}

current_theme = THEMES["light"]


def apply_theme():
    global current_theme

    mode = "dark" if dark_mode.get() else "light"
    current_theme = THEMES[mode]
    c = current_theme

    root.configure(bg=c["background"])

    style.configure("TFrame", background=c["background"])
    style.configure("Card.TFrame", background=c["card"])
    style.configure(
        "TLabel",
        background=c["background"],
        foreground=c["foreground"],
        font=("Arial", 10),
    )
    style.configure(
        "Title.TLabel",
        background=c["background"],
        foreground=c["accent"],
        font=("Arial", 20, "bold"),
    )
    style.configure(
        "Subtitle.TLabel",
        background=c["background"],
        foreground=c["secondary"],
        font=("Arial", 10),
    )
    style.configure(
        "TLabelframe",
        background=c["card"],
        foreground=c["foreground"],
        bordercolor=c["border"],
    )
    style.configure(
        "TLabelframe.Label",
        background=c["card"],
        foreground=c["foreground"],
        font=("Arial", 10, "bold"),
    )
    style.configure(
        "TCheckbutton",
        background=c["card"],
        foreground=c["foreground"],
        font=("Arial", 10),
    )
    style.map(
        "TCheckbutton",
        background=[("active", c["card"])],
        foreground=[("active", c["accent"])],
    )
    style.configure(
        "TButton",
        background=c["button"],
        foreground=c["foreground"],
        padding=7,
    )
    style.map(
        "TButton",
        background=[("active", c["accent"])],
        foreground=[("active", "#ffffff")],
    )
    style.configure(
        "TSpinbox",
        fieldbackground=c["text_bg"],
        foreground=c["text_fg"],
        arrowcolor=c["foreground"],
    )
    style.configure(
        "Horizontal.TProgressbar",
        background=c["accent"],
        troughcolor=c["button"],
    )

    if "canvas" in globals():
        canvas.configure(bg=c["background"])
    if "main_frame" in globals():
        main_frame.configure(style="TFrame")

    for widget_name in ("preview_box", "log_box"):
        widget = globals().get(widget_name)
        if widget is not None:
            widget.configure(
                bg=c["text_bg"],
                fg=c["text_fg"],
                insertbackground=c["text_fg"],
            )

    update_preview()


# ==========================================
# SCROLLABLE WINDOW
# ==========================================

container = ttk.Frame(root)
container.pack(fill="both", expand=True)

canvas = tk.Canvas(container, highlightthickness=0)
scrollbar = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)
canvas.configure(yscrollcommand=scrollbar.set)

scrollbar.pack(side="right", fill="y")
canvas.pack(side="left", fill="both", expand=True)

main_frame = ttk.Frame(canvas, padding=22)
window_id = canvas.create_window((0, 0), window=main_frame, anchor="nw")


def update_scroll_region(event=None):
    canvas.configure(scrollregion=canvas.bbox("all"))


def resize_content(event):
    canvas.itemconfigure(window_id, width=event.width)


main_frame.bind("<Configure>", update_scroll_region)
canvas.bind("<Configure>", resize_content)


def mousewheel_scroll(event):
    if getattr(event, "num", None) == 4:
        canvas.yview_scroll(-3, "units")
    elif getattr(event, "num", None) == 5:
        canvas.yview_scroll(3, "units")
    elif event.delta:
        canvas.yview_scroll(int(-event.delta / 120), "units")


def enable_mousewheel(event):
    canvas.bind_all("<MouseWheel>", mousewheel_scroll)
    canvas.bind_all("<Button-4>", mousewheel_scroll)
    canvas.bind_all("<Button-5>", mousewheel_scroll)


def disable_mousewheel(event):
    canvas.unbind_all("<MouseWheel>")
    canvas.unbind_all("<Button-4>")
    canvas.unbind_all("<Button-5>")


canvas.bind("<Enter>", enable_mousewheel)
canvas.bind("<Leave>", disable_mousewheel)


# ==========================================
# HEADER
# ==========================================

header_row = ttk.Frame(main_frame)
header_row.pack(fill="x", pady=(0, 5))

ttk.Label(
    header_row,
    text="SATP PAKISTAN DATA DOWNLOADER",
    style="Title.TLabel",
).pack(side="left")


def toggle_theme():
    dark_mode.set(not dark_mode.get())
    apply_theme()
    theme_button.configure(
        text="Switch to Light Mode" if dark_mode.get() else "Switch to Dark Mode"
    )


theme_button = ttk.Button(
    header_row,
    text="Switch to Dark Mode",
    command=toggle_theme,
)
theme_button.pack(side="right")

ttk.Label(
    main_frame,
    text="Version 2.0 | Historical Pakistan Data",
    style="Subtitle.TLabel",
).pack(anchor="w", pady=(0, 15))


# ==========================================
# DATASET SELECTION
# ==========================================

dataset_frame = ttk.LabelFrame(
    main_frame,
    text="1. Select datasets",
    padding=15,
)
dataset_frame.pack(fill="x", pady=8)

dataset_vars = {}
select_all_var = tk.BooleanVar(value=False)


def toggle_all():
    value = select_all_var.get()
    for variable in dataset_vars.values():
        variable.set(value)
    update_preview()


ttk.Checkbutton(
    dataset_frame,
    text="SELECT ALL DATASETS",
    variable=select_all_var,
    command=toggle_all,
).pack(anchor="w", pady=(0, 10))

for dataset in DATASETS:
    variable = tk.BooleanVar(value=False)
    dataset_vars[dataset] = variable
    ttk.Checkbutton(
        dataset_frame,
        text=dataset,
        variable=variable,
        command=lambda: update_preview(),
    ).pack(anchor="w", pady=3)


# ==========================================
# YEAR SELECTION
# ==========================================

year_frame = ttk.LabelFrame(
    main_frame,
    text="2. Select historical year range",
    padding=15,
)
year_frame.pack(fill="x", pady=8)

year_row = ttk.Frame(year_frame)
year_row.pack(fill="x")

ttk.Label(year_row, text="Starting year:").pack(side="left", padx=5)
start_year = tk.StringVar(value="2000")
ttk.Spinbox(
    year_row,
    from_=1900,
    to=2026,
    textvariable=start_year,
    width=10,
).pack(side="left", padx=10)

ttk.Label(year_row, text="Ending year:").pack(side="left", padx=5)
end_year = tk.StringVar(value="2026")
ttk.Spinbox(
    year_row,
    from_=1900,
    to=2026,
    textvariable=end_year,
    width=10,
).pack(side="left", padx=10)

start_year.trace_add("write", lambda *_: update_preview())
end_year.trace_add("write", lambda *_: update_preview())


# ==========================================
# DOWNLOAD FOLDER
# ==========================================

folder_frame = ttk.LabelFrame(
    main_frame,
    text="3. Download location",
    padding=15,
)
folder_frame.pack(fill="x", pady=8)

download_folder = tk.StringVar(value=str(DATA_DIR))

folder_row = ttk.Frame(folder_frame)
folder_row.pack(fill="x")

folder_entry = ttk.Entry(folder_row, textvariable=download_folder)
folder_entry.pack(side="left", fill="x", expand=True, padx=(0, 10))


def choose_folder():
    selected = filedialog.askdirectory(
        title="Choose SATP download folder",
        initialdir=download_folder.get(),
    )
    if selected:
        download_folder.set(selected)
        log_message("Download folder changed to: " + selected)
        update_preview()


ttk.Button(folder_row, text="Browse", command=choose_folder).pack(side="right")


# ==========================================
# OUTPUT SETTINGS
# ==========================================

output_frame = ttk.LabelFrame(
    main_frame,
    text="4. Output settings",
    padding=15,
)
output_frame.pack(fill="x", pady=8)

ttk.Label(output_frame, text="Country: Pakistan").pack(anchor="w", pady=3)
ttk.Label(output_frame, text="Format: Combined Excel workbook (.xlsx)").pack(anchor="w", pady=3)
ttk.Label(
    output_frame,
    text="Each selected dataset will have its own worksheet.",
).pack(anchor="w", pady=3)


# ==========================================
# LIVE SELECTION PREVIEW
# ==========================================

preview_frame = ttk.LabelFrame(
    main_frame,
    text="5. Live selection preview",
    padding=10,
)
preview_frame.pack(fill="x", pady=8)

preview_box = tk.Text(
    preview_frame,
    height=9,
    wrap="word",
    font=("Consolas", 9),
    relief="flat",
    padx=8,
    pady=8,
)
preview_box.pack(fill="x")


def get_selected():
    return [name for name, variable in dataset_vars.items() if variable.get()]


def validate_selection():
    selected = get_selected()
    if not selected:
        messagebox.showwarning("No Dataset Selected", "Please select at least one dataset.")
        return None

    try:
        start = int(start_year.get())
        end = int(end_year.get())
    except ValueError:
        messagebox.showerror("Invalid Year", "Enter valid numeric years.")
        return None

    if start < 1900 or end > 2026 or start > end:
        messagebox.showerror(
            "Invalid Year Range",
            "Please enter a valid year range between 1900 and 2026.",
        )
        return None

    return selected, start, end


def update_preview():
    if "preview_box" not in globals():
        return

    selected = get_selected()

    preview_box.configure(state="normal")
    preview_box.delete("1.0", "end")

    preview_box.insert(
        "end",
        "COUNTRY: Pakistan\n"
        f"STARTING YEAR: {start_year.get()}\n"
        f"ENDING YEAR: {end_year.get()}\n"
        f"FOLDER: {download_folder.get()}\n\n"
        f"SELECTED DATASETS: {len(selected)}\n",
    )

    if selected:
        for number, name in enumerate(selected, 1):
            preview_box.insert("end", f"{number}. {name}\n")
    else:
        preview_box.insert("end", "No datasets selected.\n")

    preview_box.insert("end", "\nOUTPUT: Combined Excel workbook")
    preview_box.configure(state="disabled")

    if "select_all_var" in globals():
        select_all_var.set(len(selected) == len(DATASETS))


# ==========================================
# ACTIVITY LOG
# ==========================================

log_frame = ttk.LabelFrame(
    main_frame,
    text="6. Activity log",
    padding=10,
)
log_frame.pack(fill="x", pady=8)

log_box = tk.Text(
    log_frame,
    height=8,
    wrap="word",
    font=("Consolas", 9),
    relief="flat",
    padx=8,
    pady=8,
    state="disabled",
)
log_box.pack(fill="x")


def log_message(message):
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{timestamp}] {message}\n"

    log_box.configure(state="normal")
    log_box.insert("end", line)
    log_box.see("end")
    log_box.configure(state="disabled")

    try:
        with open(LOG_FILE, "a", encoding="utf-8") as file:
            file.write(line)
    except OSError:
        pass


# ==========================================
# PROGRESS BAR & STATUS
# ==========================================

progress_frame = ttk.LabelFrame(
    main_frame,
    text="7. Download progress",
    padding=15,
)
progress_frame.pack(fill="x", pady=8)

status_var = tk.StringVar(value="Idle — ready to download.")
progress_var = tk.DoubleVar(value=0.0)

ttk.Label(progress_frame, textvariable=status_var).pack(anchor="w", pady=(0, 6))

progress_bar = ttk.Progressbar(
    progress_frame,
    orient="horizontal",
    mode="determinate",
    maximum=100,
    variable=progress_var,
)
progress_bar.pack(fill="x")


# ==========================================
# ACTIONS & BACKGROUND DOWNLOADER
# ==========================================

def _ui_log(message: str):
    root.after(0, lambda: log_message(message))


def _ui_progress(value: float, status: str):
    def _apply():
        progress_var.set(value)
        status_var.set(status)

    root.after(0, _apply)


def preview_selection():
    validated = validate_selection()
    if not validated:
        return

    selected, start, end = validated
    summary = (
        "SATP PAKISTAN DOWNLOAD SELECTION\n"
        "================================\n\n"
        f"Country: Pakistan\n"
        f"Starting year: {start}\n"
        f"Ending year: {end}\n"
        f"Folder: {download_folder.get()}\n\n"
        "Selected datasets:\n"
    )
    for number, name in enumerate(selected, 1):
        summary += f"{number}. {name}\n"

    summary += "\nOutput: Combined Excel workbook (.xlsx)\nYour selection is valid!"
    log_message(f"Previewed {len(selected)} dataset(s) for {start}-{end}.")
    messagebox.showinfo("Selection Preview", summary)


def clear_selection():
    for variable in dataset_vars.values():
        variable.set(False)
    select_all_var.set(False)
    start_year.set("2000")
    end_year.set("2026")
    progress_var.set(0.0)
    status_var.set("Idle — selection cleared.")
    log_message("Cleared dataset selection and reset years to 2000-2026.")
    update_preview()


def cancel_download():
    if download_thread and download_thread.is_alive():
        cancel_event.set()
        log_message("Cancellation requested...")


def start_download():
    global download_thread

    if download_thread and download_thread.is_alive():
        messagebox.showinfo("Download Running", "A download is already in progress.")
        return

    validated = validate_selection()
    if not validated:
        return

    selected, start, end = validated
    target_dir = Path(download_folder.get())
    cancel_event.clear()

    download_button.configure(state="disabled")
    cancel_button.configure(state="normal")
    progress_var.set(0.0)
    status_var.set("Starting download worker...")
    log_message(f"Started download for {len(selected)} dataset(s) ({start}-{end}).")

    def _worker():
        try:
            saved_path = download_and_export_workbook(
                selected_datasets=selected,
                start_year=start,
                end_year=end,
                output_folder=target_dir,
                on_progress=_ui_progress,
                on_log=_ui_log,
                cancel_event=cancel_event,
            )

            def _on_success():
                if not cancel_event.is_set():
                    messagebox.showinfo(
                        "Export Complete",
                        f"Saved Excel workbook to:\n{saved_path}",
                    )

            root.after(0, _on_success)
        except Exception as exc:
            _ui_log(f"Unexpected error: {exc}")
            root.after(
                0,
                lambda: messagebox.showerror("Download Error", str(exc)),
            )
        finally:
            def _reset_buttons():
                download_button.configure(state="normal")
                cancel_button.configure(state="disabled")

            root.after(0, _reset_buttons)

    download_thread = threading.Thread(target=_worker, daemon=True)
    download_thread.start()


button_frame = ttk.Frame(main_frame)
button_frame.pack(pady=20)

ttk.Button(
    button_frame,
    text="PREVIEW SELECTION",
    command=preview_selection,
).pack(side="left", padx=6)

download_button = ttk.Button(
    button_frame,
    text="DOWNLOAD DATA",
    command=start_download,
)
download_button.pack(side="left", padx=6)

cancel_button = ttk.Button(
    button_frame,
    text="CANCEL",
    command=cancel_download,
    state="disabled",
)
cancel_button.pack(side="left", padx=6)

ttk.Button(
    button_frame,
    text="CLEAR / RESET",
    command=clear_selection,
).pack(side="left", padx=6)

# ==========================================
# FOOTER
# ==========================================

ttk.Label(
    main_frame,
    text="SATP Research Data Downloader | Python",
    foreground="gray",
    font=("Arial", 9),
).pack(pady=15)

# ==========================================
# INITIALIZE & START
# ==========================================

apply_theme()
log_message("SATP Pakistan Data Downloader 2.0 initialized.")
root.mainloop()