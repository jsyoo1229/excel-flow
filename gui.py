import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pathlib import Path

from main import clean_csv_files


KOREAN = {
    "Korean orders": "주문서 통합",
    "Cleaning...": "정리 중…",
    "Clean CSV Files": "CSV 정리하기",
    "Excel Flow": "Excel Flow",
    "Combine, clean, and export your CSV files to Excel.": "여러 CSV 파일을 합치고 정리해 엑셀로 저장합니다.",
    "CSV folder": "CSV 폴더",
    "Select the folder containing the CSV files you want to combine.": "합칠 CSV 파일이 있는 폴더를 선택하세요.",
    "Browse": "찾아보기",
    "Output file": "저장할 파일",
    "Choose where the cleaned Excel file should be saved.": "정리한 엑셀 파일의 저장 위치를 선택하세요.",
    "Save As": "다른 이름으로 저장",
    "Missing values": "빈칸 처리",
    "Choose how rows containing missing data should be handled.": "값이 비어 있는 행을 어떻게 처리할까요?",
    "Remove rows with missing values": "빈칸이 있는 행 삭제",
    "Keep rows with missing values": "빈칸이 있는 행 유지",
    "Select CSV Folder": "CSV 폴더 선택",
    "Save Cleaned Excel File": "엑셀 파일 저장",
    "Excel files": "엑셀 파일",
    "No folder selected": "폴더 선택 필요",
    "Please select a folder containing CSV files.": "CSV 파일이 있는 폴더를 선택하세요.",
    "No output file selected": "저장 위치 선택 필요",
    "Please select where the cleaned Excel file should be saved.": "엑셀을 저장할 위치를 선택하세요.",
    "Cleaning failed": "정리 실패",
    "Cleaning complete": "정리 완료",
}


def tr(text):
    return KOREAN.get(text, text) if language.get() == "한국어" else text


def select_folder():
    folder = filedialog.askdirectory(
        title=tr("Select CSV Folder")
    )

    if folder:
        folder_path.set(folder)

        if not output_path.get():
            output_path.set(
                str(Path(folder) / "cleaned_data.xlsx")
            )


def select_output_file():
    file = filedialog.asksaveasfilename(
        title=tr("Save Cleaned Excel File"),
        defaultextension=".xlsx",
        filetypes=[
            (tr("Excel files"), "*.xlsx")
        ]
    )

    if file:
        output_path.set(file)


def clean_files():
    folder = folder_path.get()
    output = output_path.get()

    if not folder:
        messagebox.showwarning(
            tr("No folder selected"),
            tr("Please select a folder containing CSV files.")
        )
        return

    if not output:
        messagebox.showwarning(
            tr("No output file selected"),
            tr("Please select where the cleaned Excel file should be saved.")
        )
        return

    data_folder = Path(folder)
    output_file = Path(output)

    remove_missing = (
        missing_option.get() == "remove"
    )

    clean_button.config(
        text=tr("Cleaning..."),
        state="disabled"
    )
    root.update_idletasks()

    try:
        summary = clean_csv_files(
            data_folder,
            output_file,
            remove_missing,
            orders=orders.get(),
            lang="ko" if language.get() == "한국어" else "en",
        )

    except Exception as error:
        messagebox.showerror(
            tr("Cleaning failed"),
            str(error)
        )

    else:
        result_text = (
            f"Files processed: {summary['files_processed']}\n"
            f"Files skipped: {summary['files_skipped']}\n"
            f"Files failed: {summary['files_failed']}\n\n"
            f"Duplicates removed: "
            f"{summary['duplicate_rows_removed']}\n"
            f"Missing rows removed: "
            f"{summary['missing_rows_removed']}\n"
            f"Rows after cleaning: "
            f"{summary['rows_after_cleaning']}\n\n"
            f"Saved to:\n{output_file}"
        )

        if language.get() == "한국어":
            result_text = (
                f"처리한 파일 {summary['files_processed']}개 · 건너뜀 {summary['files_skipped']}개 · 실패 {summary['files_failed']}개\n"
                f"중복 제거 {summary['duplicate_rows_removed']}행 · 빈칸 포함 행 제거 {summary['missing_rows_removed']}행\n"
                f"총 {summary['rows_after_cleaning']}행 저장 완료\n{output_file}"
            )
        messagebox.showinfo(
            tr("Cleaning complete"),
            result_text
        )

    finally:
        clean_button.config(
            text=tr("Clean CSV Files"),
            state="normal"
        )


# --------------------------------------------------
# Main window
# --------------------------------------------------

root = tk.Tk()

if getattr(sys, "frozen", False):
    base_path = Path(sys._MEIPASS)
else:
    base_path = Path(__file__).parent

language = tk.StringVar(value="English")
icon = base_path / "assets" / "excel-flow.ico"
if sys.platform == "win32" and icon.exists():
    root.iconbitmap(icon)

root.title("Excel Flow")

root.configure(bg="#f5f7fa")


# --------------------------------------------------
# Variables
# --------------------------------------------------

folder_path = tk.StringVar()
output_path = tk.StringVar()

missing_option = tk.StringVar(
    value="remove"
)


# --------------------------------------------------
# Styles
# --------------------------------------------------

style = ttk.Style()

style.configure(
    "TEntry",
    padding=7
)

style.configure(
    "Secondary.TButton",
    font=("Segoe UI", 10),
    padding=(12, 7)
)

style.configure(
    "Primary.TButton",
    font=("Segoe UI", 11, "bold"),
    padding=(18, 11)
)

style.configure(
    "TRadiobutton",
    background="#ffffff",
    font=("Segoe UI", 10)
)


# --------------------------------------------------
# Header
# --------------------------------------------------

header = tk.Frame(
    root,
    bg="#f5f7fa"
)

header.pack(
    fill="x",
    padx=55,
    pady=(35, 22)
)


title_label = tk.Label(
    header,
    text="Excel Flow",
    font=("Segoe UI", 25, "bold"),
    bg="#f5f7fa",
    fg="#1f2937"
)

title_label.pack()


subtitle_label = tk.Label(
    header,
    text=tr("Combine, clean, and export your CSV files to Excel."),
    font=("Segoe UI", 10),
    bg="#f5f7fa",
    fg="#6b7280"
)

subtitle_label.pack(
    pady=(7, 0)
)


# --------------------------------------------------
# Main card
# --------------------------------------------------

card = tk.Frame(
    root,
    bg="#ffffff",
    highlightbackground="#dfe3e8",
    highlightthickness=1
)

card.pack(
    fill="both",
    expand=True,
    padx=55,
    pady=(0, 40)
)


content = tk.Frame(
    card,
    bg="#ffffff"
)

content.pack(
    fill="both",
    expand=True,
    padx=32,
    pady=27
)


# --------------------------------------------------
# Input folder
# --------------------------------------------------

input_label = tk.Label(
    content,
    text=tr("CSV folder"),
    font=("Segoe UI", 10, "bold"),
    bg="#ffffff",
    fg="#374151"
)

input_label.pack(
    anchor="w"
)


input_help = tk.Label(
    content,
    text=tr("Select the folder containing the CSV files you want to combine."),
    font=("Segoe UI", 9),
    bg="#ffffff",
    fg="#6b7280"
)

input_help.pack(
    anchor="w",
    pady=(2, 7)
)


input_frame = tk.Frame(
    content,
    bg="#ffffff"
)

input_frame.pack(
    fill="x",
    pady=(0, 19)
)


folder_entry = ttk.Entry(
    input_frame,
    textvariable=folder_path
)

folder_entry.pack(
    side="left",
    fill="x",
    expand=True,
    padx=(0, 10)
)


browse_button = ttk.Button(
    input_frame,
    text=tr("Browse"),
    style="Secondary.TButton",
    command=select_folder
)

browse_button.pack(
    side="right"
)


# --------------------------------------------------
# Output file
# --------------------------------------------------

output_label = tk.Label(
    content,
    text=tr("Output file"),
    font=("Segoe UI", 10, "bold"),
    bg="#ffffff",
    fg="#374151"
)

output_label.pack(
    anchor="w"
)


output_help = tk.Label(
    content,
    text=tr("Choose where the cleaned Excel file should be saved."),
    font=("Segoe UI", 9),
    bg="#ffffff",
    fg="#6b7280"
)

output_help.pack(
    anchor="w",
    pady=(2, 7)
)


output_frame = tk.Frame(
    content,
    bg="#ffffff"
)

output_frame.pack(
    fill="x",
    pady=(0, 19)
)


output_entry = ttk.Entry(
    output_frame,
    textvariable=output_path
)

output_entry.pack(
    side="left",
    fill="x",
    expand=True,
    padx=(0, 10)
)


output_button = ttk.Button(
    output_frame,
    text=tr("Save As"),
    style="Secondary.TButton",
    command=select_output_file
)

output_button.pack(
    side="right"
)


# --------------------------------------------------
# Missing values
# --------------------------------------------------

missing_label = tk.Label(
    content,
    text=tr("Missing values"),
    font=("Segoe UI", 10, "bold"),
    bg="#ffffff",
    fg="#374151"
)

missing_label.pack(
    anchor="w"
)


missing_help = tk.Label(
    content,
    text=tr("Choose how rows containing missing data should be handled."),
    font=("Segoe UI", 9),
    bg="#ffffff",
    fg="#6b7280"
)

missing_help.pack(
    anchor="w",
    pady=(2, 7)
)


remove_radio = ttk.Radiobutton(
    content,
    text=tr("Remove rows with missing values"),
    variable=missing_option,
    value="remove"
)

remove_radio.pack(
    anchor="w",
    pady=(0, 4)
)


keep_radio = ttk.Radiobutton(
    content,
    text=tr("Keep rows with missing values"),
    variable=missing_option,
    value="keep"
)

keep_radio.pack(
    anchor="w"
)


# --------------------------------------------------
# Clean button
# --------------------------------------------------

clean_button = ttk.Button(
    content,
    text=tr("Clean CSV Files"),
    style="Primary.TButton",
    command=clean_files
)

clean_button.pack(
    fill="x",
    pady=(25, 0)
)


# --------------------------------------------------
# Start GUI
# --------------------------------------------------

def translated_widgets(parent):
    for widget in parent.winfo_children():
        if "text" in widget.keys() and widget.cget("text") in KOREAN:
            yield widget, widget.cget("text")
        yield from translated_widgets(widget)


def change_language(event):
    for widget, original in labels:
        widget.configure(text=tr(original))


orders = tk.BooleanVar(value=False)
order_toggle = ttk.Checkbutton(root, text=tr("Korean orders"), variable=orders)
order_toggle.place(relx=1, x=-32, y=68, anchor="ne")
labels = list(translated_widgets(root))
selector = ttk.Combobox(root, textvariable=language, values=["English", "한국어"],
                        state="readonly", width=10)
selector.place(relx=1, x=-32, y=36, anchor="ne")
selector.bind("<<ComboboxSelected>>", change_language)
root.update_idletasks()
width = max(720, root.winfo_reqwidth())
height = max(650, root.winfo_reqheight())
left = max(0, (root.winfo_screenwidth() - width) // 2)
top = max(0, (root.winfo_screenheight() - height - 60) // 2)
root.geometry(f"{width}x{height}+{left}+{top}")
root.mainloop()
