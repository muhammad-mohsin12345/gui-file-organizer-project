"""
File Organizer - GUI Version
------------------------------
Tkinter based graphical interface for organizing files
into category folders and generating an Excel report.
"""

import os
import shutil
import threading
from datetime import datetime
from tkinter import Tk, Label, Button, filedialog, Text, END, messagebox, Scrollbar
from tkinter import ttk

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill


# ------------------------------------------------------------------
# File categories (same logic as before)
# ------------------------------------------------------------------
FILE_CATEGORIES = {
    "Images": [".jpg", ".jpeg", ".png", ".gif", ".bmp", ".svg"],
    "Documents": [".pdf", ".docx", ".doc", ".txt", ".rtf"],
    "Spreadsheets": [".xlsx", ".xls", ".csv"],
    "Presentations": [".pptx", ".ppt"],
    "Audio": [".mp3", ".wav", ".m4a"],
    "Video": [".mp4", ".mov", ".avi", ".mkv"],
    "Archives": [".zip", ".rar", ".7z", ".tar", ".gz"],
    "Code": [".py", ".js", ".html", ".css", ".java", ".cpp"],
}


def get_category(extension):
    extension = extension.lower()
    for category, extensions in FILE_CATEGORIES.items():
        if extension in extensions:
            return category
    return "Others"


def organize_files(source_folder, log_callback):
    """Organizes files and reports progress via log_callback(message)."""
    report_data = []

    if not os.path.isdir(source_folder):
        log_callback(f"❌ Error: '{source_folder}' folder maujood nahi hai.")
        return report_data

    for filename in os.listdir(source_folder):
        file_path = os.path.join(source_folder, filename)

        if os.path.isfile(file_path):
            name, extension = os.path.splitext(filename)
            category = get_category(extension)

            category_folder = os.path.join(source_folder, category)
            os.makedirs(category_folder, exist_ok=True)

            size_kb = round(os.path.getsize(file_path) / 1024, 2)
            new_path = os.path.join(category_folder, filename)

            shutil.move(file_path, new_path)

            report_data.append({
                "Original Name": filename,
                "Category": category,
                "New Location": category_folder,
                "Size (KB)": size_kb,
                "Moved At": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            })

            log_callback(f"✅ Moved: {filename} → {category}/")

    return report_data


def create_excel_report(report_data, output_path):
    if not report_data:
        return None

    wb = Workbook()
    ws = wb.active
    ws.title = "File Organization Report"

    headers = ["Original Name", "Category", "New Location", "Size (KB)", "Moved At"]
    ws.append(headers)

    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font

    for row in report_data:
        ws.append([
            row["Original Name"], row["Category"], row["New Location"],
            row["Size (KB)"], row["Moved At"],
        ])

    column_widths = [30, 15, 40, 12, 20]
    for i, width in enumerate(column_widths, start=1):
        ws.column_dimensions[chr(64 + i)].width = width

    wb.save(output_path)
    return output_path


# ------------------------------------------------------------------
# GUI Application
# ------------------------------------------------------------------
class FileOrganizerGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("File Organizer + Excel Report Generator")
        self.root.geometry("650x500")
        self.root.resizable(False, False)

        self.selected_folder = ""

        # Title
        Label(root, text="📁 File Organizer", font=("Segoe UI", 18, "bold")).pack(pady=15)

        # Folder selection row
        Label(root, text="Koi folder select karein:", font=("Segoe UI", 10)).pack()

        self.path_label = Label(root, text="Koi folder select nahi hui", fg="gray", wraplength=550)
        self.path_label.pack(pady=5)

        Button(root, text="📂 Browse Folder", command=self.browse_folder,
               font=("Segoe UI", 10), bg="#4472C4", fg="white", padx=10, pady=5).pack(pady=5)

        # Organize button
        self.organize_btn = Button(root, text="🚀 Organize Files", command=self.start_organizing,
                                    font=("Segoe UI", 11, "bold"), bg="#2E7D32", fg="white",
                                    padx=15, pady=8, state="disabled")
        self.organize_btn.pack(pady=10)

        # Progress bar
        self.progress = ttk.Progressbar(root, mode="indeterminate", length=550)
        self.progress.pack(pady=5)

        # Log box
        Label(root, text="Log:", font=("Segoe UI", 10)).pack(anchor="w", padx=50)
        log_frame = Text(root, height=12, width=75, font=("Consolas", 9))
        log_frame.pack(padx=50, pady=5)
        self.log_box = log_frame

    def browse_folder(self):
        folder = filedialog.askdirectory(title="Organize karne ke liye folder chunein")
        if folder:
            self.selected_folder = folder
            self.path_label.config(text=folder, fg="black")
            self.organize_btn.config(state="normal")

    def log(self, message):
        self.log_box.insert(END, message + "\n")
        self.log_box.see(END)
        self.root.update_idletasks()

    def start_organizing(self):
        # Run in a separate thread so GUI doesn't freeze
        self.organize_btn.config(state="disabled")
        self.progress.start(10)
        self.log_box.delete(1.0, END)
        thread = threading.Thread(target=self.run_organizing)
        thread.start()

    def run_organizing(self):
        report_data = organize_files(self.selected_folder, self.log)

        if report_data:
            report_path = os.path.join(self.selected_folder, "organization_report.xlsx")
            create_excel_report(report_data, report_path)
            self.log(f"\n📊 Excel report ban gayi: {report_path}")
            self.log(f"✅ Total {len(report_data)} files organize ki gayi!")
            messagebox.showinfo("Success", f"{len(report_data)} files organize ho gayi!\nReport: {report_path}")
        else:
            self.log("ℹ️  Koi file organize nahi hui.")
            messagebox.showinfo("Info", "Is folder mein organize karne ke liye koi loose file nahi mili.")

        self.progress.stop()
        self.organize_btn.config(state="normal")


if __name__ == "__main__":
    root = Tk()
    app = FileOrganizerGUI(root)
    root.mainloop()