# programma: open orders V9.0

from __future__ import annotations

import os
import queue
import re
import subprocess
import sys
import threading
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_CEILING
from pathlib import Path
from tkinter import Label, StringVar, Tk, filedialog, messagebox, ttk
from typing import Callable

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError as exc:
    raise SystemExit(
        "Deze tool heeft openpyxl nodig. Installeer dit met: python -m pip install openpyxl"
    ) from exc


APP_TITLE = "Open Orders"
OUTPUT_FOLDER = "Data"
OUTPUT_SUFFIX = "_open_orders"
MASTERDATA_FOLDER = "Masterdata"
ARTICLES_MASTERDATA_FILE = "artikelen segway.xlsx"

SOURCE_SHEET_NAME = "Orderline Details"
ALL_SHEET_TITLE = "Alles"
SHIPMENT_ID_COLUMN_NAME = "Shipment Id"
ORDER_NUMBER_COLUMN_NAME = "Order Number"
LOAD_COLUMN_NAME = "Load"
ITEM_COLUMN_NAME = "Item"
APPOINTMENT_DATE_COLUMN_NAME = "Appointment Date"
CARRIER_COLUMN_NAME = "Carrier"
PLANNED_SHIP_DATE_COLUMN_NAME = "Planned Ship Date"
PALLETS_COLUMN_NAME = "Estimated Pallets"
UNITS_ORDERED_COLUMN_NAME = "Units Ordered"
REFERENCE_COLUMN_CANDIDATES = ("Reference Number", "Reference", "Reference No", "Ref", "Order Number")
STATUS_REQUIRED_VALUE = "Ready"
OUTPUT_HIDDEN_COLUMNS = ("A", "B", "E", "K")  # Shipment Id + Order Number + Item + Load
OUTPUT_HEADER_RENAMES = {
    "Estimated Pallets": "# pallets",
    "Hal voorkeur": "Hal",
    "Planned Ship Date": "Appointment Date",
}
OUTPUT_COMPACT_COLUMN_WIDTHS = {
    "# colli": 8,
    "# pallets": 8,
    "Hal": 7,
    "Load": 12,
}
MASTERDATA_KEY_COLUMN_NAME = "Item"
MASTERDATA_EXTRA_COLUMN_NAMES = ("Omschrijving", "Hal voorkeur")
WEEKDAYS_NL = {
    0: "maandag",
    1: "dinsdag",
    2: "woensdag",
    3: "donderdag",
    4: "vrijdag",
    5: "zaterdag",
    6: "zondag",
}


def app_folder() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def open_output(path: Path) -> None:
    if os.name == "nt":
        os.startfile(str(path))
    elif sys.platform == "darwin":
        subprocess.run(["open", str(path)], check=False)
    else:
        subprocess.run(["xdg-open", str(path)], check=False)


def normalize_item(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip().upper()


def round_pallets_up(value: object) -> object:
    if value in (None, ""):
        return value

    normalized_value = str(value).strip().replace(",", ".")
    try:
        decimal_value = Decimal(normalized_value)
    except InvalidOperation:
        return value

    return int(decimal_value.to_integral_value(rounding=ROUND_CEILING))


def fallback_load_value(load_value: object, reference_value: object) -> object:
    if str(load_value or "").strip():
        return load_value
    return reference_value


def masterdata_path() -> Path:
    executable_folder = app_folder()
    if getattr(sys, "frozen", False):
        bundled_path = (
            Path(getattr(sys, "_MEIPASS", executable_folder))
            / MASTERDATA_FOLDER
            / ARTICLES_MASTERDATA_FILE
        )
        if bundled_path.exists():
            return bundled_path

    for folder in (executable_folder, executable_folder.parent):
        candidate = folder / MASTERDATA_FOLDER / ARTICLES_MASTERDATA_FILE
        if candidate.exists():
            return candidate
    return executable_folder / MASTERDATA_FOLDER / ARTICLES_MASTERDATA_FILE


def find_source_files(folder: Path) -> list[Path]:
    return sorted(
        path
        for path in folder.glob("*.xlsx")
        if not path.name.startswith("~$")
        and OUTPUT_SUFFIX.lower() not in path.stem.lower()
        and path.name.lower() != ARTICLES_MASTERDATA_FILE.lower()
    )


def cell_value(row: tuple[object, ...], one_based_column: int) -> object:
    index = one_based_column - 1
    if index >= len(row):
        return None
    return row[index]


def normalized_header(value: object) -> str:
    return "" if value is None else str(value).strip().casefold()


def find_required_column(header: tuple[object, ...], column_name: str) -> int:
    normalized_column_name = column_name.casefold()
    for index, value in enumerate(header, start=1):
        if normalized_header(value) == normalized_column_name:
            return index
    raise ValueError(f"Verplichte kolom niet gevonden: {column_name}")


def find_optional_column(header: tuple[object, ...], column_names: tuple[str, ...]) -> int | None:
    normalized_column_names = {column_name.casefold() for column_name in column_names}
    for index, value in enumerate(header, start=1):
        if normalized_header(value) in normalized_column_names:
            return index
    return None


def load_article_masterdata(path: Path) -> tuple[dict[str, tuple[object, object]], tuple[object, object]]:
    if not path.exists():
        raise FileNotFoundError(f"Masterdata bestand niet gevonden: {path}")

    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    header = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
    try:
        key_column = find_required_column(header, MASTERDATA_KEY_COLUMN_NAME)
        extra_columns = tuple(
            find_required_column(header, column_name)
            for column_name in MASTERDATA_EXTRA_COLUMN_NAMES
        )
    except ValueError:
        wb.close()
        raise
    master_headers = (
        cell_value(header, extra_columns[0]),
        cell_value(header, extra_columns[1]),
    )
    article_masterdata: dict[str, tuple[object, object]] = {}

    for row in ws.iter_rows(min_row=2, values_only=True):
        item = normalize_item(cell_value(row, key_column))
        if item and item not in article_masterdata:
            article_masterdata[item] = (
                cell_value(row, extra_columns[0]),
                cell_value(row, extra_columns[1]),
            )

    wb.close()
    return article_masterdata, master_headers


def default_output_path(source_path: Path) -> Path:
    timestamp = datetime.now().strftime("%Y-%m-%d %H.%M")
    output_folder = source_path.parent / OUTPUT_FOLDER
    return output_folder / f"open orders {timestamp}.xlsx"


DATETIME_FORMATS = (
    "%Y-%m-%d %H:%M:%S",
    "%Y-%m-%d %H:%M",
    "%Y-%m-%d",
    "%d-%m-%Y %H:%M:%S",
    "%d-%m-%Y %H:%M",
    "%d-%m-%Y",
    "%d/%m/%Y %H:%M:%S",
    "%d/%m/%Y %H:%M",
    "%d/%m/%Y",
)


def parse_datetime(value: object) -> datetime | None:
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime.combine(value, datetime.min.time())
    if value is None:
        return None

    text = str(value).strip()
    if not text:
        return None

    for fmt in DATETIME_FORMATS:
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            pass
    return None


def appointment_date(value: object) -> date | None:
    parsed = parse_datetime(value)
    return parsed.date() if parsed is not None else None


def appointment_sort_key(row: list[object]) -> tuple[int, datetime]:
    parsed = parse_datetime(row[3])
    if parsed is not None:
        return (0, parsed)
    return (1, datetime.max)


def safe_sheet_title(sheet_date: date | None, fallback_number: int) -> str:
    if sheet_date is None:
        title = "Geen datum"
    else:
        title = f"{WEEKDAYS_NL[sheet_date.weekday()]} {sheet_date:%d-%m}"

    title = re.sub(r"[\[\]\*:/\\?]", "-", title).strip() or f"Blad {fallback_number}"
    return title[:31]


def unique_sheet_title(wb: Workbook, base_title: str) -> str:
    title = base_title[:31]
    counter = 2
    while title in wb.sheetnames:
        suffix = f" {counter}"
        title = f"{base_title[:31 - len(suffix)]}{suffix}"
        counter += 1
    return title


def output_headers(
    source_header: tuple[object, ...],
    master_header: tuple[object, object],
    source_column_numbers: tuple[int, ...],
    pallets_column: int,
    units_ordered_column: int,
    load_column: int,
) -> list[object]:
    headers = [cell_value(source_header, column) for column in source_column_numbers]
    carrier_column = find_required_column(source_header, CARRIER_COLUMN_NAME)
    headers.insert(5, cell_value(source_header, carrier_column))
    headers.extend((
        master_header[0],
        "# colli",
        cell_value(source_header, pallets_column),
        master_header[1],
    ))
    headers.append(cell_value(source_header, load_column))
    fallback_headers = [
        header if header not in (None, "") else fallback
        for header, fallback in zip(
            headers,
            (
                "Kolom B",
                "Kolom A",
                "Kolom C",
                "Appointment Date",
                "Carrier",
                "Kolom Y",
                "Masterdata C",
                cell_value(source_header, units_ordered_column) or "# colli",
                "Estimated Pallets",
                "Masterdata F",
                "Load",
            ),
        )
    ]
    return [OUTPUT_HEADER_RENAMES.get(header, header) for header in fallback_headers]


def apply_table_style(ws) -> None:
    if ws.max_row < 1 or ws.max_column < 1:
        return

    thin = Side(style="thin", color="808080")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="D9EAF7")
    header_font = Font(bold=True)
    grouped_load_fill = PatternFill("solid", fgColor="B8B8B8")
    load_group_fills: dict[object, PatternFill | None] = {}
    next_load_group_is_gray = False
    load_col_idx = None
    appointment_date_col_idx = None

    for col_idx in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col_idx).value
        if header == "Load":
            load_col_idx = col_idx
        if header == "Appointment Date":
            appointment_date_col_idx = col_idx

    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        row_fill = None
        if row[0].row > 1 and load_col_idx is not None:
            load_value = ws.cell(row=row[0].row, column=load_col_idx).value
            if load_value not in load_group_fills:
                load_group_fills[load_value] = grouped_load_fill if next_load_group_is_gray else None
                next_load_group_is_gray = not next_load_group_is_gray
            row_fill = load_group_fills[load_value]

        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if cell.row == 1:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif row_fill is not None:
                cell.fill = row_fill

    ws.auto_filter.ref = ws.dimensions
    if appointment_date_col_idx is not None and ws.max_row > 1:
        appointment_date_letter = get_column_letter(appointment_date_col_idx)
        ws.auto_filter.add_sort_condition(
            f"{appointment_date_letter}2:{appointment_date_letter}{ws.max_row}"
        )
        for row_idx in range(2, ws.max_row + 1):
            cell = ws.cell(row=row_idx, column=appointment_date_col_idx)
            if isinstance(cell.value, (date, datetime)):
                cell.number_format = "dd-mm-yyyy hh:mm"
    ws.freeze_panes = "A2"
    ws.page_setup.orientation = "portrait"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = 0.5
    ws.page_margins.right = 0.5
    ws.page_margins.top = 0.25
    ws.page_margins.bottom = 0.25

    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        values = [ws.cell(row=row_idx, column=col_idx).value for row_idx in range(1, ws.max_row + 1)]
        max_len = max((len(str(value)) for value in values if value is not None), default=10)
        ws.column_dimensions[letter].width = min(max(max_len + 2, 12), 40)

    if ws.title != "Overzicht":
        for column_letter in OUTPUT_HIDDEN_COLUMNS:
            ws.column_dimensions[column_letter].hidden = True
        ws.print_area = f"C1:{get_column_letter(ws.max_column - 1)}{ws.max_row}"

    for col_idx in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col_idx).value
        compact_width = OUTPUT_COMPACT_COLUMN_WIDTHS.get(header)
        if compact_width is not None:
            ws.column_dimensions[get_column_letter(col_idx)].width = compact_width


def write_overview_sheet(wb: Workbook, visible_count: int, hidden_count: int) -> None:
    ws = wb.active
    ws.title = "Overzicht"
    ws.append(["Status", "Aantal data-tabbladen"])
    ws.append(["Zichtbaar (inclusief Alles)", visible_count])
    ws.append(["Verborgen verleden", hidden_count])
    ws.append([])
    ws.append([
        "Let op",
        "Alles telt mee als zichtbaar tabblad. Alle datumtabbladen liggen in het verleden en zijn verborgen.",
    ])
    apply_table_style(ws)


def write_output_sheet(wb: Workbook, title: str, headers: list[object], rows: list[list[object]]):
    ws = wb.create_sheet(title)
    ws.append(headers)

    for output_row in sorted(rows, key=appointment_sort_key):
        ws.append(output_row)

    apply_table_style(ws)
    return ws


def convert_workbook(
    source_path: Path,
    output_path: Path,
    progress_callback: Callable[[int, int], None] | None = None,
) -> tuple[int, int, int, int]:
    output_path.parent.mkdir(parents=True, exist_ok=True)

    article_masterdata, master_headers = load_article_masterdata(masterdata_path())
    source_wb = load_workbook(source_path, read_only=True, data_only=True)
    if SOURCE_SHEET_NAME not in source_wb.sheetnames:
        source_wb.close()
        raise ValueError(f'Tabblad "{SOURCE_SHEET_NAME}" niet gevonden in het gekozen bestand.')
    source_ws = source_wb[SOURCE_SHEET_NAME]

    rows = source_ws.iter_rows(values_only=True)
    try:
        source_header = next(rows)
    except StopIteration as exc:
        source_wb.close()
        raise ValueError("Het gekozen bestand bevat geen data.") from exc

    try:
        status_column = find_required_column(source_header, "status")
        shipment_id_column = find_required_column(source_header, SHIPMENT_ID_COLUMN_NAME)
        order_number_column = find_required_column(source_header, ORDER_NUMBER_COLUMN_NAME)
        load_column = find_required_column(source_header, LOAD_COLUMN_NAME)
        item_column = find_required_column(source_header, ITEM_COLUMN_NAME)
        carrier_column = find_required_column(source_header, CARRIER_COLUMN_NAME)
        planned_ship_column = find_required_column(source_header, PLANNED_SHIP_DATE_COLUMN_NAME)
        pallets_column = find_required_column(source_header, PALLETS_COLUMN_NAME)
        units_ordered_column = find_required_column(source_header, UNITS_ORDERED_COLUMN_NAME)
    except ValueError:
        source_wb.close()
        raise
    reference_column = find_optional_column(source_header, REFERENCE_COLUMN_CANDIDATES)

    source_column_numbers = (
        shipment_id_column,
        order_number_column,
        load_column,
        planned_ship_column,
        item_column,
    )
    headers = output_headers(
        source_header,
        master_headers,
        source_column_numbers,
        pallets_column,
        units_ordered_column,
        load_column,
    )
    output_wb = Workbook()
    overview_ws = output_wb.active
    overview_ws.title = "Overzicht"

    total_rows = 0
    matched_rows = 0
    all_rows: list[list[object]] = []
    grouped_rows: dict[date | None, list[list[object]]] = defaultdict(list)
    total_source_rows = max(source_ws.max_row - 1, 1)

    for processed_rows, source_row in enumerate(rows, start=1):
        if not all(value is None for value in source_row) and (
            str(cell_value(source_row, status_column) or "").strip().casefold()
            == STATUS_REQUIRED_VALUE.casefold()
        ):
            item_value = cell_value(source_row, item_column)
            item = normalize_item(item_value)
            if item and item in article_masterdata:
                master_values = article_masterdata[item]
                matched_rows += 1
            else:
                # Geen masterdata gevonden: Hal blijft leeg, Omschrijving toont de originele itemtekst.
                master_values = (item_value, None)

            load_value = cell_value(source_row, load_column)
            reference_value = cell_value(source_row, reference_column) if reference_column is not None else None
            display_load_value = fallback_load_value(load_value, reference_value)
            source_values = [cell_value(source_row, column) for column in source_column_numbers]
            source_values[2] = display_load_value
            source_values.insert(5, cell_value(source_row, carrier_column))
            appointment_value = source_values[3]

            output_row = (
                source_values
                + [
                    master_values[0],
                    cell_value(source_row, units_ordered_column),
                    round_pallets_up(cell_value(source_row, pallets_column)),
                    master_values[1],
                    display_load_value,
                ]
            )
            grouped_rows[appointment_date(appointment_value)].append(output_row)
            all_rows.append(output_row)
            total_rows += 1

        if progress_callback and (processed_rows % 25 == 0 or processed_rows == total_source_rows):
            progress_callback(processed_rows, total_source_rows)

    source_wb.close()

    if total_rows == 0:
        raise ValueError("Er zijn geen gevulde regels gevonden om te verwerken.")

    today = date.today()
    visible_count = 1
    hidden_count = 0
    sorted_days = sorted(grouped_rows.keys(), key=lambda item: (item is None, item or date.max))

    write_output_sheet(output_wb, ALL_SHEET_TITLE, headers, all_rows)

    for index, day in enumerate(sorted_days, start=1):
        title = unique_sheet_title(output_wb, safe_sheet_title(day, index))
        ws = write_output_sheet(output_wb, title, headers, grouped_rows[day])

        if day is not None and day < today:
            ws.sheet_state = "hidden"
            hidden_count += 1
        else:
            visible_count += 1

    if visible_count > 1:
        output_wb.remove(overview_ws)
    else:
        write_overview_sheet(output_wb, visible_count, hidden_count)

    output_wb.save(output_path)
    if progress_callback:
        progress_callback(total_source_rows, total_source_rows)
    return total_rows, matched_rows, visible_count, hidden_count


class OpenOrdersApp:
    def __init__(self, root: Tk) -> None:
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("620x280")
        self.root.resizable(False, False)

        self.folder = app_folder()
        self.selected_file: Path | None = None

        self.file_text = StringVar(value="Nog geen bestand gekozen")
        self.status_text = StringVar(value="Kies een Excelbestand om te starten.")
        self.output_text = StringVar(value="")
        self.progress_queue: queue.Queue[tuple[str, object]] = queue.Queue()

        self._build_ui()
        self._auto_select_file()

    def _build_ui(self) -> None:
        frame = ttk.Frame(self.root, padding=18)
        frame.pack(fill="both", expand=True)

        title = ttk.Label(frame, text=APP_TITLE, font=("Segoe UI", 16, "bold"))
        title.pack(anchor="w")

        subtitle = ttk.Label(
            frame,
            text="Maakt een nieuw Excelbestand met de gewenste orderkolommen en artikeldata.",
        )
        subtitle.pack(anchor="w", pady=(2, 16))

        file_row = ttk.Frame(frame)
        file_row.pack(fill="x")

        self.choose_button = ttk.Button(file_row, text="Bestand kiezen", command=self.choose_file)
        self.choose_button.pack(side="left")
        self.file_label = Label(file_row, textvariable=self.file_text, fg="#666666")
        self.file_label.pack(side="left", padx=12)

        button_row = ttk.Frame(frame)
        button_row.pack(fill="x", pady=(22, 8))

        self.process_button = ttk.Button(
            button_row,
            text="Maak open orders bestand",
            command=self.process_file,
            state="disabled",
        )
        self.process_button.pack(side="left")

        self.progress_bar = ttk.Progressbar(frame, mode="determinate", maximum=100)
        self.progress_bar.pack(fill="x", pady=(8, 0))

        self.status_label = ttk.Label(frame, textvariable=self.status_text)
        self.status_label.pack(anchor="w", pady=(16, 4))

        output_label = ttk.Label(frame, textvariable=self.output_text)
        output_label.pack(anchor="w")

    def _auto_select_file(self) -> None:
        files = find_source_files(self.folder)
        if len(files) == 1:
            self.set_selected_file(files[0])
        elif len(files) > 1:
            self.status_text.set("Meerdere Excelbestanden gevonden. Kies het juiste bestand.")

    def set_selected_file(self, path: Path) -> None:
        self.selected_file = path
        self.file_text.set(f"OK {path.name}")
        self.file_label.configure(fg="#16803C")
        self.status_text.set("Bestand is ingelezen en klaar om te verwerken.")
        self.output_text.set("")
        self.progress_bar.configure(value=0)
        self.process_button.configure(state="normal")

    def choose_file(self) -> None:
        filename = filedialog.askopenfilename(
            title="Kies Open Orders Excelbestand",
            initialdir=self.folder,
            filetypes=(("Excel bestanden", "*.xlsx"), ("Alle bestanden", "*.*")),
        )
        if filename:
            self.set_selected_file(Path(filename))

    def process_file(self) -> None:
        if self.selected_file is None:
            messagebox.showwarning(APP_TITLE, "Kies eerst een Excelbestand.")
            return

        source_path = self.selected_file
        output_path = default_output_path(source_path)
        self.process_button.configure(state="disabled")
        self.choose_button.configure(state="disabled")
        self.progress_bar.configure(value=0)
        self.status_text.set("Verwerken gestart...")
        threading.Thread(
            target=self._convert_in_background,
            args=(source_path, output_path),
            daemon=True,
        ).start()
        self.root.after(100, self._check_progress_queue)

    def _convert_in_background(self, source_path: Path, output_path: Path) -> None:
        try:
            result = convert_workbook(
                source_path,
                output_path,
                progress_callback=lambda completed, total: self.progress_queue.put(
                    ("progress", (completed, total))
                ),
            )
        except Exception as exc:
            self.progress_queue.put(("error", str(exc)))
            return
        self.progress_queue.put(("done", (result, output_path)))

    def _check_progress_queue(self) -> None:
        try:
            while True:
                event, payload = self.progress_queue.get_nowait()
                if event == "progress":
                    completed, total = payload
                    percentage = min(95, int(completed / total * 95)) if total else 95
                    self.progress_bar.configure(value=percentage)
                    self.status_text.set(f"Verwerken: {completed} van {total} regels...")
                elif event == "error":
                    self.choose_button.configure(state="normal")
                    self.process_button.configure(state="normal")
                    messagebox.showerror(APP_TITLE, payload)
                    self.status_text.set("Verwerken is mislukt.")
                    return
                elif event == "done":
                    result, output_path = payload
                    total_rows, matched_rows, visible_count, hidden_count = result
                    self.progress_bar.configure(value=100)
                    self.choose_button.configure(state="normal")
                    self.process_button.configure(state="normal")
                    self.status_text.set(
                        f"Klaar: {total_rows} regels, {visible_count} zichtbaar, {hidden_count} verborgen."
                    )
                    self.output_text.set(f"Output: {output_path.name}")
                    try:
                        open_output(output_path)
                    except (OSError, subprocess.SubprocessError) as exc:
                        messagebox.showwarning(
                            APP_TITLE,
                            f"Het bestand is gemaakt, maar kon niet automatisch worden geopend:\n{exc}",
                        )
                    return
        except queue.Empty:
            pass

        self.root.after(100, self._check_progress_queue)


def run_cli(source: str, output: str | None = None) -> None:
    source_path = Path(source).resolve()
    output_path = Path(output).resolve() if output else default_output_path(source_path)
    total_rows, matched_rows, visible_count, hidden_count = convert_workbook(source_path, output_path)
    print(
        f"Klaar: {total_rows} regels verwerkt, {matched_rows} artikelen gevonden in masterdata, "
        f"{visible_count} zichtbare tabbladen, {hidden_count} verborgen tabbladen."
    )
    print(f"Output: {output_path}")


def main() -> None:
    if len(sys.argv) > 1:
        run_cli(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)
        return

    root = Tk()
    OpenOrdersApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
