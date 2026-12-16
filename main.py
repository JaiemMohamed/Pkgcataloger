from pathlib import Path
import re
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font
import sys

def resource_path(relative_name: str) -> str:
    base_dir = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return str(base_dir / relative_name)


def is_update_or_dlc(filename: str) -> bool:
    pattern = (
        r"(?:^|[\s._\-\[\(])"
        r"(?:update|patch|dlc|add-?on|hotfix|expansion|fix)"
        r"(?:$|[\s._\-\]\)\d])"
    )
    return re.search(pattern, filename, flags=re.IGNORECASE) is not None


def clean_game_name(raw_name: str) -> str:
    name = raw_name
    name = re.sub(r"\[[^\]]*\]|\([^)]*\)", " ", name)
    name = re.split(
        r"[\s._-]+(?:CUSA\d+|NP[A-Z]{2}\d+|v\d+(?:[\s._]\d+)*|version\s*\d+|eur|usa|japan|jpn|pal|repak|repack|proper|fix)(?![A-Za-z0-9])",
        name,
        maxsplit=1,
        flags=re.IGNORECASE,
    )[0]
    name = re.sub(r"[._]+", " ", name)
    name = re.sub(r"^\s*[-–—]+\s*", "", name)
    name = re.sub(r"\s*[-–—]\s*(?:Game|[A-Za-z0-9]+)$", "", name, flags=re.IGNORECASE)
    name = re.sub(r"\s*[-–—]+\s*", " ", name)
    name = re.sub(r"\s+", " ", name).strip(" -–—._")

    return name or raw_name


def format_drive_label(drive_input: str) -> str:
    cleaned = drive_input.strip()
    if cleaned.lower().startswith("drive"):
        cleaned = cleaned[5:].strip()
    return f"Drive {cleaned}"


def find_pkg_files(root_folder: str) -> list[str]:
    base_path = Path(root_folder)
    unique_names: dict[str, str] = {}

    for item in base_path.rglob("*"):
        if not (item.is_file() and item.suffix.lower() == ".pkg"):
            continue
        if is_update_or_dlc(item.stem):
            continue

        cleaned = clean_game_name(item.stem)
        key = cleaned.lower()
        if key not in unique_names:
            unique_names[key] = cleaned

    return sorted(unique_names.values(), key=lambda name: name.lower())


def export_to_excel(new_games: list[str], output_path: Path, drive_label: str) -> None:
    entries: dict[str, dict[str, str]] = {}

    if output_path.exists():
        wb = openpyxl.load_workbook(output_path)
        ws = wb["PKG Games"] if "PKG Games" in wb.sheetnames else wb.active
        for row_idx in range(2, ws.max_row + 1):
            game_val = ws.cell(row=row_idx, column=1).value
            drive_val = ws.cell(row=row_idx, column=2).value
            if game_val:
                game_str = str(game_val).strip()
                drive_str = str(drive_val).strip() if drive_val else ""
                key = game_str.lower()
                if key not in entries:
                    entries[key] = {"name": game_str, "drive": drive_str}
    else:
        wb = Workbook()
        ws = wb.active

    for game in new_games:
        key = game.lower()
        entries[key] = {"name": game, "drive": drive_label}

    sorted_items = sorted(entries.values(), key=lambda item: item["name"].lower())

    ws.title = "PKG Games"
    clear_until = max(ws.max_row, len(sorted_items) + 3)
    for row_idx in range(2, clear_until + 1):
        ws.cell(row=row_idx, column=1, value=None)
        ws.cell(row=row_idx, column=2, value=None)

    header_font = Font(name="Calibri", size=14, bold=True)
    name_font = Font(name="Calibri", size=14)
    drive_font = Font(name="Calibri", size=14, bold=True)

    ws["A1"] = "Game Name"
    ws["A1"].font = header_font

    ws["B1"] = "Drive"
    ws["B1"].font = header_font

    for row_index, item in enumerate(sorted_items, start=2):
        name_cell = ws.cell(row=row_index, column=1, value=item["name"])
        name_cell.font = name_font

        drive_cell = ws.cell(row=row_index, column=2, value=item["drive"])
        drive_cell.font = drive_font

    longest_a = max((len(item["name"]) for item in sorted_items), default=len("Game Name"))
    longest_a = max(longest_a, len("Game Name"))

    longest_b = max((len(item["drive"]) for item in sorted_items), default=len("Drive"))
    longest_b = max(longest_b, len("Drive"))

    ws.column_dimensions["A"].width = longest_a + 6
    ws.column_dimensions["B"].width = longest_b + 5

    wb.save(output_path)


def run_scan(status_label: tk.Label) -> None:
    selected_dir = filedialog.askdirectory(title="Select Drive or Folder")

    if not selected_dir:
        status_label.config(text="Selection cancelled.")
        return

    drive_input = simpledialog.askstring(
        "Drive Number",
        "Enter the drive number (e.g., 1, 2):",
        parent=status_label.winfo_toplevel(),
    )

    if drive_input is None or not drive_input.strip():
        status_label.config(text="Cancelled (no drive number entered).")
        return

    drive_label = format_drive_label(drive_input)

    status_label.config(text=f"Scanning {selected_dir} ({drive_label})...")
    status_label.update_idletasks()

    try:
        pkg_names = find_pkg_files(selected_dir)

        app_dir = Path.cwd()
        excel_file = app_dir / "pkg_games_list.xlsx"
        export_to_excel(pkg_names, excel_file, drive_label)

        status_label.config(text=f"Done! {drive_label}: {len(pkg_names)} game(s) added/updated.")
        messagebox.showinfo(
            "Export Complete",
            f"Updated {drive_label} ({len(pkg_names)} games).\nSaved to:\n{excel_file}",
        )
    except Exception as exc:
        status_label.config(text="Error occurred while scanning.")
        messagebox.showerror("Error", f"Something went wrong:\n{exc}")


if __name__ == "__main__":
    root = tk.Tk()
    icon_file = Path(resource_path("icon.ico"))
    if icon_file.exists():
        try:
            root.iconbitmap(str(icon_file))
        except tk.TclError:
            pass

    root.title("PKG Drive Cataloger")
    root.geometry("420x180")
    root.resizable(False, False)

    title_label = tk.Label(
        root,
        text="Scan a Drive for .PKG Files -> Excel",
        font=("Segoe UI", 12, "bold"),
    )
    title_label.pack(pady=(20, 8))

    select_button = tk.Button(
        root,
        text="Choose Drive / Folder & Export",
        font=("Segoe UI", 10),
        padx=14,
        pady=6,
        command=lambda: run_scan(status_label),
    )
    select_button.pack(pady=6)

    status_label = tk.Label(
        root,
        text="Ready. Choose a drive to begin.",
        font=("Segoe UI", 9),
        fg="gray",
    )
    status_label.pack(pady=(10, 0))

    root.mainloop()