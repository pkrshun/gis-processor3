from pathlib import Path
import re
from tkinter import Tk, filedialog, messagebox, StringVar
from tkinter import ttk
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

OUTPUT_HEADERS = [
    "Дата жалобы", "Номер Обращения", "Номер рапорта", "Уровень 1",
    "Уровень 2", "Уровень 3", "Уровень 4", "Уровень 5", "Сводная",
    "Краткое описание", "Дата и время инцидента", "Номер маршрута",
    "Филиал", "площадка", "табельный номер", "ФИО ВОДИТЕЛЯ",
    "тип транспорта", "гаражный номер", "Канал", "QR-код",
    "Автор обращения", "Обоснованность", "Примечания",
    "Инвентарный номер ОП", "Объект", "Округ", "Уникальность"
]

# Source column -> output column (1-based), according to revised ТЗ.
# I «Маршрут» is deleted; J «Маршрут ТС» -> L «Номер маршрута».
SOURCE_TO_OUTPUT = {
    2: 1, 3: 2, 4: 3, 5: 5, 6: 6, 7: 10, 8: 11,
    10: 12, 11: 13, 12: 14, 13: 15, 14: 17, 15: 18, 18: 19
}

BRANCHES = {
    "филиал южный": "ФЮ",
    "филиал южный (электр.)": "ФЮ",
    "филиал южный (авт.)": "ФЮ",
    "филиал северо-восточный": "ФСВ",
    "филиал северо-восточный (электр.)": "ФСВ",
    "филиал северо-восточный (авт.)": "ФСВ",
    "филиал северо-западный": "ФСЗ",
    "филиал северо-западный (электр.)": "ФСЗ",
    "филиал северо-западный (авт.)": "ФСЗ",
}

SITE_EXCEPTIONS = {
    "домод-ская(16ап)": "Домодедовская",
    "домод-ская (16ап)": "Домодедовская",
    "в.лихоборы (7ап_э)": "Верхние Лихоборы",
    "в.лихоборы(7ап_э)": "Верхние Лихоборы",
}

EXPECTED_HEADERS = {
    "дата и время", "номер обращения", "номер рапорта",
    "категория обращения", "предмет обращения", "краткое описание",
    "дата и время инцидента", "маршрут", "маршрут тс", "филиал",
    "площадка", "табельный номер водителя", "тип транспортного средства",
    "гаражный номер тс", "канал",
}

def normalize(value):
    return re.sub(r"\s+", " ", str(value or "").strip().lower()).replace("ё", "е")

def find_header_row(ws):
    best_row, best_score = None, 0
    for row_idx in range(1, min(ws.max_row, 20) + 1):
        headers = {normalize(ws.cell(row_idx, col).value) for col in range(1, 21)}
        score = len(headers & EXPECTED_HEADERS)
        if score > best_score:
            best_row, best_score = row_idx, score
    if best_row is None or best_score < 5:
        raise ValueError("Не удалось определить строку заголовков исходного файла.")
    return best_row

def transform_site(value):
    raw = str(value).strip()
    if not raw:
        return None
    key = normalize(raw)
    if key in SITE_EXCEPTIONS:
        return SITE_EXCEPTIONS[key]
    # Remove the parenthetical suffix even if there is no space before '('.
    without_parentheses = re.sub(r"\s*\([^)]*\)", "", raw).strip()
    return without_parentheses.split()[0] if without_parentheses else None

def transform_value(value, source_col):
    if value is None or value == "":
        return None
    if source_col == 11:
        return BRANCHES.get(normalize(value), value)
    if source_col == 12:
        return transform_site(value)
    return value

def unique_output_path(source_path):
    candidate = source_path.parent / "ГИС обработан.xlsx"
    index = 2
    while candidate.exists():
        candidate = source_path.parent / f"ГИС обработан ({index}).xlsx"
        index += 1
    return candidate

def format_output(ws):
    header_fill = PatternFill("solid", fgColor="F8DCE8")
    alternate_fill = PatternFill("solid", fgColor="FFF8FB")
    thin_pink = Side(style="thin", color="EBD4DF")
    widths = [
        19, 19, 17, 13, 22, 22, 13, 13, 16, 42, 21, 18, 13, 22,
        18, 25, 20, 17, 15, 16, 22, 18, 32, 22, 22, 16, 17
    ]
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:AA{max(ws.max_row, 1)}"
    ws.sheet_view.showGridLines = False
    ws.row_dimensions[1].height = 36
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = Font(name="Segoe UI", size=10, bold=True, color="653B50")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=Side(style="medium", color="D99BB8"))
    for row in ws.iter_rows(min_row=2):
        ws.row_dimensions[row[0].row].height = 30
        for cell in row:
            cell.font = Font(name="Segoe UI", size=10, color="333333")
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_pink)
            if cell.row % 2 == 0:
                cell.fill = alternate_fill

def process_workbook(source_path):
    source_path = Path(source_path)
    if source_path.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ValueError("Поддерживаются исходные файлы Excel .xlsx и .xlsm.")
    workbook_in = load_workbook(source_path, data_only=False)
    worksheet_in = workbook_in[workbook_in.sheetnames[0]]
    header_row = find_header_row(worksheet_in)

    workbook_out = Workbook()
    worksheet_out = workbook_out.active
    worksheet_out.title = "Реестр"
    worksheet_out.append(OUTPUT_HEADERS)

    processed_rows = 0
    for row_idx in range(header_row + 1, worksheet_in.max_row + 1):
        if not any(worksheet_in.cell(row_idx, col).value not in (None, "")
                   for col in range(1, 21)):
            continue
        output_values = [None] * 27
        number_formats = {}
        for source_col, output_col in SOURCE_TO_OUTPUT.items():
            source_cell = worksheet_in.cell(row_idx, source_col)
            value = transform_value(source_cell.value, source_col)
            output_values[output_col - 1] = value
            if value is not None:
                number_formats[output_col] = source_cell.number_format
        worksheet_out.append(output_values)
        for output_col, number_format in number_formats.items():
            worksheet_out.cell(worksheet_out.max_row, output_col).number_format = number_format
        processed_rows += 1

    format_output(worksheet_out)
    destination = unique_output_path(source_path)
    workbook_out.save(destination)
    workbook_in.close()
    return destination, processed_rows

class GisApp:
    BG = "#FFF7FA"
    TEXT = "#5B3D4B"
    MUTED = "#947887"

    def __init__(self, root):
        self.root = root
        self.root.title("Обработка ГИС")
        self.root.geometry("720x430")
        self.root.minsize(650, 400)
        self.root.configure(bg=self.BG)
        self.selected_file = None
        self.file_var = StringVar(value="Файл не выбран")
        self.status_var = StringVar(value="Выберите исходный файл «Реестр ГИС»")

        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TFrame", background=self.BG)
        style.configure("TLabel", background=self.BG, foreground=self.TEXT,
                        font=("Segoe UI", 10))
        style.configure("TButton", background="#F5D6E4", foreground=self.TEXT,
                        font=("Segoe UI", 10, "bold"), padding=(14, 9), borderwidth=0)
        style.map("TButton",
                  background=[("active", "#EFC3D6"), ("pressed", "#E6B1C9")],
                  foreground=[("disabled", "#B9A5AE")])

        outer = ttk.Frame(root, padding=28)
        outer.pack(fill="both", expand=True)

        # Original pink visual style retained; second bow added after the title.
        ttk.Label(outer, text="🎀  Обработка ГИС  🎀",
                  font=("Segoe UI", 22, "bold")).pack(anchor="center", pady=(8, 5))
        ttk.Label(outer,
                  text="Преобразование реестра в готовый файл «ГИС обработан»",
                  foreground=self.MUTED).pack(anchor="center", pady=(0, 28))

        panel = ttk.Frame(outer, padding=22)
        panel.pack(fill="x", padx=12)
        ttk.Label(panel, text="ИСХОДНЫЙ ФАЙЛ",
                  foreground=self.MUTED, font=("Segoe UI", 9, "bold")).pack(anchor="w")

        file_line = ttk.Frame(panel)
        file_line.pack(fill="x", pady=(9, 15))
        ttk.Label(file_line, textvariable=self.file_var, wraplength=400).pack(
            side="left", fill="x", expand=True, padx=(0, 10))
        ttk.Button(file_line, text="Выбрать файл", command=self.choose_file).pack(side="right")
        ttk.Button(panel, text="Обработать", command=self.process).pack(fill="x", ipady=7)

        ttk.Label(outer, textvariable=self.status_var,
                  foreground=self.MUTED, wraplength=600).pack(anchor="center", pady=(22, 8))
        ttk.Label(outer, text="Результат сохранится рядом с исходным файлом.",
                  foreground=self.MUTED).pack(anchor="center")

    def choose_file(self):
        path = filedialog.askopenfilename(
            title="Выберите исходный файл «Реестр ГИС»",
            filetypes=[("Файлы Excel", "*.xlsx *.xlsm"), ("Все файлы", "*.*")]
        )
        if path:
            self.selected_file = Path(path)
            self.file_var.set(self.selected_file.name)
            self.status_var.set("Файл выбран. Нажмите «Обработать».")

    def process(self):
        if not self.selected_file:
            messagebox.showwarning("Файл не выбран", "Сначала выберите исходный файл.")
            return
        try:
            output_path, rows = process_workbook(self.selected_file)
            self.status_var.set(f"Готово. Обработано строк: {rows}")
            messagebox.showinfo("Обработка завершена",
                                f"Файл успешно создан:\n{output_path}\n\nОбработано строк: {rows}")
        except Exception as exc:
            self.status_var.set("Не удалось обработать файл.")
            messagebox.showerror("Ошибка обработки", str(exc))

def main():
    root = Tk()
    GisApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()
