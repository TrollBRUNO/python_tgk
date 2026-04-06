"""
Создаёт красиво оформленный Excel из results.csv
Запуск: python make_excel.py
Зависимость: pip install openpyxl
"""

import csv
import openpyxl
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter

INPUT_CSV  = "results.csv"
OUTPUT_XLS = "results_formatted.xlsx"

# ── Цвета ────────────────────────────────────────────────────────────
C_TITLE_BG      = "1F3864"   # заголовок — тёмно-синий
C_TITLE_FG      = "FFFFFF"
C_GROUP_BORN    = "1F5C8B"   # шапка группы «врождённая» — синий
C_GROUP_ACQ     = "7B3F00"   # шапка группы «приобретённая» — коричневый
C_SUBHDR        = "2E4057"   # подзаголовки
C_SUBHDR_FG     = "FFFFFF"
C_ROW_BORN      = "D6E4F0"   # строки врождённых — голубой
C_ROW_ACQ       = "FDEBD0"   # строки приобретённых — персиковый
C_INDEX_NEG     = "D5F5E3"   # индекс < 0 (принятие) — зелёный
C_INDEX_POS     = "FADBD8"   # индекс > 0 (преодоление) — красный
C_BORDER        = "AAAAAA"

# ── Группировка столбцов (col_index — 1-based в финальной таблице) ──
# Финальные столбцы: Имя(1) Тип(2) Постов(3) Индекс(4) | 5–6 | 7–8 | 9–10 | 11–13 | 14–15
GROUPS = [
    ("1. Доля слов «преодоления»",  5,  6),
    ("2. Прошлое «Я»",              7,  8),
    ("3. Тип закрепа / жанр",       9, 10),
    ("4. Тон (Sentiment)",         11, 13),
    ("5. Самопрезентация",         14, 15),
]

SUBHEADERS = [
    "Имя", "Тип", "Постов", "Индекс",
    "Борьба / победа", "Бытовые глаголы",
    "Сравнение с прошлым", "Нейтральное прошлое",
    "Нарратив травмы", "Навигация / юмор",
    "Драма", "Триумф", "Стабильный тон",
    "Новая идентичность", "Без героизма",
]


def make_fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)


def make_border(color=C_BORDER):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)


def make_font(bold=False, color="000000", size=10):
    return Font(bold=bold, color=color, name="Calibri", size=size)


def set_cell(ws, row, col, value, fill=None, font=None, align=None, border=None):
    cell = ws.cell(row=row, column=col, value=value)
    if fill:   cell.fill   = fill
    if font:   cell.font   = font
    if align:  cell.alignment = align
    if border: cell.border = border
    return cell


def build_excel(rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Анализ"

    total_cols = len(SUBHEADERS)
    wrap_align  = Alignment(wrap_text=True, vertical="top", horizontal="left")
    center_top  = Alignment(horizontal="center", vertical="center", wrap_text=True)
    center_mid  = Alignment(horizontal="center", vertical="center")

    thin_border = make_border()
    thick_side  = Side(style="medium", color="555555")

    # ── Строка 1: Заголовок проекта ───────────────────────────────────
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    set_cell(ws, 1, 1,
             "Семиотический анализ Telegram-каналов блогеров с инвалидностью",
             fill=make_fill(C_TITLE_BG),
             font=Font(bold=True, color=C_TITLE_FG, size=13, name="Calibri"),
             align=center_top,
             border=thin_border)
    ws.row_dimensions[1].height = 28

    # ── Строка 2: два блока — врождённая vs приобретённая ────────────
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=2)
    set_cell(ws, 2, 1,
             "▼ ПРИНЯТИЕ  — врождённая инвалидность",
             fill=make_fill(C_GROUP_BORN),
             font=Font(bold=True, color="FFFFFF", size=10, name="Calibri"),
             align=center_mid, border=thin_border)
    ws.merge_cells(start_row=2, start_column=3, end_row=2, end_column=total_cols)
    set_cell(ws, 2, 3,
             "▲ ПРЕОДОЛЕНИЕ  — приобретённая инвалидность",
             fill=make_fill(C_GROUP_ACQ),
             font=Font(bold=True, color="FFFFFF", size=10, name="Calibri"),
             align=center_mid, border=thin_border)
    ws.row_dimensions[2].height = 20

    # ── Строка 3: Группы показателей ─────────────────────────────────
    # Первые 4 столбца — метаданные (без группировки)
    for col in range(1, 5):
        set_cell(ws, 3, col, "",
                 fill=make_fill(C_SUBHDR), border=thin_border)
    for label, c_start, c_end in GROUPS:
        ws.merge_cells(start_row=3, start_column=c_start, end_row=3, end_column=c_end)
        set_cell(ws, 3, c_start, label,
                 fill=make_fill(C_SUBHDR),
                 font=Font(bold=True, color=C_SUBHDR_FG, size=9, name="Calibri"),
                 align=center_top, border=thin_border)
    ws.row_dimensions[3].height = 22

    # ── Строка 4: Подзаголовки столбцов ─────────────────────────────
    for col, label in enumerate(SUBHEADERS, start=1):
        set_cell(ws, 4, col, label,
                 fill=make_fill("2E4057"),
                 font=Font(bold=True, color="FFFFFF", size=9, name="Calibri"),
                 align=center_top, border=thin_border)
    ws.row_dimensions[4].height = 32

    # ── Строки данных ─────────────────────────────────────────────────
    for i, row in enumerate(rows):
        r = 5 + i
        ch_type = row[1]
        row_color = C_ROW_BORN if ch_type == "врождённая" else C_ROW_ACQ
        row_fill  = make_fill(row_color)

        for col, val in enumerate(row, start=1):
            # Индекс — цвет по знаку
            if col == 4:
                try:
                    score = float(val)
                    idx_fill = make_fill(C_INDEX_NEG if score < 0 else C_INDEX_POS)
                    label = f"{score:+.3f}  {'▼ принятие' if score < 0 else '▲ преодол.'}"
                except ValueError:
                    idx_fill = row_fill
                    label = val
                cell = set_cell(ws, r, col, label,
                                fill=idx_fill,
                                font=Font(bold=True, size=9, name="Calibri"),
                                align=center_mid, border=thin_border)
            else:
                cell = set_cell(ws, r, col, val,
                                fill=row_fill,
                                font=Font(size=9, name="Calibri"),
                                align=wrap_align if col > 4 else center_mid,
                                border=thin_border)

        # Высота строки — чуть больше для текстовых столбцов
        ws.row_dimensions[r].height = 56

    # ── Разделительная граница между группами людей ──────────────────
    # Найти где заканчиваются врождённые
    last_born_row = None
    for i, row in enumerate(rows):
        if row[1] == "врождённая":
            last_born_row = 5 + i
    if last_born_row:
        for col in range(1, total_cols + 1):
            cell = ws.cell(row=last_born_row, column=col)
            old = cell.border
            cell.border = Border(
                left=old.left, right=old.right, top=old.top,
                bottom=Side(style="medium", color="1F5C8B")
            )

    # ── Ширина столбцов ───────────────────────────────────────────────
    col_widths = {
        1: 22,   # Имя
        2: 14,   # Тип
        3: 9,    # Постов
        4: 17,   # Индекс
        5: 40,   # Борьба
        6: 40,   # Бытовые
        7: 36,   # Сравнение с прошлым
        8: 28,   # Нейтральное прошлое
        9: 38,   # Нарратив травмы
        10: 38,  # Навигация/юмор
        11: 34,  # Драма
        12: 34,  # Триумф
        13: 34,  # Стабильный
        14: 36,  # Новая идентичность
        15: 36,  # Без героизма
    }
    for col, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col)].width = width

    # ── Зафиксировать строки/столбцы ─────────────────────────────────
    ws.freeze_panes = "B5"

    # ── Лист «Итог по гипотезам» ──────────────────────────────────────
    ws2 = wb.create_sheet("Итог по гипотезам")
    born_rows     = [r for r in rows if r[1] == "врождённая"]
    acquired_rows = [r for r in rows if r[1] == "приобретённая"]

    def avg_score(group):
        scores = []
        for r in group:
            try:
                scores.append(float(r[3]))
            except ValueError:
                pass
        return sum(scores) / len(scores) if scores else 0.0

    avg_b = avg_score(born_rows)
    avg_a = avg_score(acquired_rows)

    summary_data = [
        ("Группа", "Кол-во каналов", "Средний индекс", "Вердикт"),
        ("Врождённая инвалидность",    len(born_rows),     f"{avg_b:+.3f}",
         "▼ ПРИНЯТИЕ ✅" if avg_b < 0 else "▲ ПРЕОДОЛЕНИЕ ❌"),
        ("Приобретённая инвалидность", len(acquired_rows), f"{avg_a:+.3f}",
         "▲ ПРЕОДОЛЕНИЕ ✅" if avg_a > 0 else "▼ ПРИНЯТИЕ ❌"),
    ]
    h1_ok = avg_b < 0
    h2_ok = avg_a > 0

    hypothesis_data = [
        ("",),
        ("ГИПОТЕЗЫ",),
        ("Гипотеза 1", "Врождённая → имплицитная стратегия (принятие, нормализация)",
         "✅ ПОДТВЕРЖДЕНА" if h1_ok else "❌ НЕ ПОДТВЕРЖДЕНА",
         f"avg индекс = {avg_b:+.3f}  {'(< 0 = принятие)' if h1_ok else '(≥ 0 — ожидался < 0)'}"),
        ("Гипотеза 2", "Приобретённая → эксплицитная стратегия (преодоление, нарратив)",
         "✅ ПОДТВЕРЖДЕНА" if h2_ok else "❌ НЕ ПОДТВЕРЖДЕНА",
         f"avg индекс = {avg_a:+.3f}  {'(> 0 = преодоление)' if h2_ok else '(≤ 0 — ожидался > 0)'}"),
    ]

    ws2.column_dimensions["A"].width = 28
    ws2.column_dimensions["B"].width = 55
    ws2.column_dimensions["C"].width = 24
    ws2.column_dimensions["D"].width = 36

    r2 = 1
    for row_data in summary_data + hypothesis_data:
        for c, val in enumerate(row_data, start=1):
            is_header = r2 == 1 or (len(row_data) == 1 and val)
            fill = make_fill(C_TITLE_BG) if is_header else None
            font_kw = dict(bold=is_header, color="FFFFFF" if is_header else "000000",
                           size=10, name="Calibri")
            cell = ws2.cell(row=r2, column=c, value=val)
            if fill:
                cell.fill = fill
            cell.font = Font(**font_kw)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = thin_border
            # Раскраска вердикта
            if c == 3 and "✅" in str(val):
                cell.fill = make_fill("C8F7C5")
            elif c == 3 and "❌" in str(val):
                cell.fill = make_fill("FADBD8")
        ws2.row_dimensions[r2].height = 20
        r2 += 1

    wb.save(OUTPUT_XLS)
    print(f"OK  Сохранено: {OUTPUT_XLS}")


def main():
    rows = []
    with open(INPUT_CSV, newline="", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        next(reader)  # пропустить заголовок CSV
        for row in reader:
            rows.append(row)

    if not rows:
        print("results.csv пуст или не найден.")
        return

    build_excel(rows)


if __name__ == "__main__":
    main()
