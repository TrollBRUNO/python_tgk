"""
Создаёт красиво оформленный Excel из results_model.csv
Запуск: python make_excel_model.py
Зависимость: pip install openpyxl
"""

import csv
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

INPUT_CSV  = "results_model.csv"
OUTPUT_XLS = "results_model_formatted.xlsx"

# ── Цвета ────────────────────────────────────────────────────────────
C_TITLE_BG   = "1F3864"   # заголовок — тёмно-синий
C_TITLE_FG   = "FFFFFF"
C_GROUP_BORN = "1F5C8B"   # шапка группы «врождённая» — синий
C_GROUP_ACQ  = "7B3F00"   # шапка группы «приобретённая» — коричневый
C_SUBHDR     = "2E4057"   # подзаголовки колонок
C_SUBHDR_FG  = "FFFFFF"
C_ROW_BORN   = "D6E4F0"   # строки врождённых — голубой
C_ROW_ACQ    = "FDEBD0"   # строки приобретённых — персиковый
C_MED_HDR    = "922B21"   # заголовок группы «медицинская» — тёмно-красный
C_SOC_HDR    = "1E8449"   # заголовок группы «социальная» — тёмно-зелёный
C_IDX_MED    = "FADBD8"   # индекс медицинской модели — розовый
C_IDX_SOC    = "D5F5E3"   # индекс социальной модели — зелёный
C_BORDER     = "AAAAAA"

# ── Столбцы CSV (0-based):
# 0=Имя, 1=Тип, 2=Постов, 3=Индекс,
# 4=Мед(всего), 5=Топ мед. слов,
# 6=Соц(всего), 7=Топ соц. слов,
# 8=Вердикт

# ── Группировка столбцов (1-based в финальной таблице) ───────────────
# Имя(1) Тип(2) Постов(3) Индекс(4) | Мед(5–6) | Соц(7–8) | Вердикт(9)
GROUPS = [
    ("Медицинская модель",  5, 6, C_MED_HDR),
    ("Социальная модель",   7, 8, C_SOC_HDR),
]

SUBHEADERS = [
    "Имя", "Тип", "Постов", "Индекс",
    "Мед. (всего)", "Топ мед. слов",
    "Соц. (всего)", "Топ соц. слов",
    "Вердикт",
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
    wrap_align = Alignment(wrap_text=True, vertical="top", horizontal="left")
    center_top = Alignment(horizontal="center", vertical="center", wrap_text=True)
    center_mid = Alignment(horizontal="center", vertical="center")

    thin_border = make_border()

    # ── Строка 1: Заголовок проекта ───────────────────────────────────
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    set_cell(ws, 1, 1,
             "Анализ Telegram-каналов: медицинская vs социальная модель инвалидности",
             fill=make_fill(C_TITLE_BG),
             font=Font(bold=True, color=C_TITLE_FG, size=13, name="Calibri"),
             align=center_top,
             border=thin_border)
    ws.row_dimensions[1].height = 28

    # ── Строка 2: два блока — врождённая vs приобретённая ────────────
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=2)
    set_cell(ws, 2, 1,
             "▼ врождённая инвалидность",
             fill=make_fill(C_GROUP_BORN),
             font=Font(bold=True, color="FFFFFF", size=10, name="Calibri"),
             align=center_mid, border=thin_border)
    ws.merge_cells(start_row=2, start_column=3, end_row=2, end_column=total_cols)
    set_cell(ws, 2, 3,
             "▲ приобретённая инвалидность",
             fill=make_fill(C_GROUP_ACQ),
             font=Font(bold=True, color="FFFFFF", size=10, name="Calibri"),
             align=center_mid, border=thin_border)
    ws.row_dimensions[2].height = 20

    # ── Строка 3: Группы показателей ─────────────────────────────────
    for col in range(1, 5):
        set_cell(ws, 3, col, "",
                 fill=make_fill(C_SUBHDR), border=thin_border)
    for label, c_start, c_end, color in GROUPS:
        ws.merge_cells(start_row=3, start_column=c_start, end_row=3, end_column=c_end)
        set_cell(ws, 3, c_start, label,
                 fill=make_fill(color),
                 font=Font(bold=True, color="FFFFFF", size=9, name="Calibri"),
                 align=center_top, border=thin_border)
    # Вердикт — последний столбец без группы
    set_cell(ws, 3, total_cols, "",
             fill=make_fill(C_SUBHDR), border=thin_border)
    ws.row_dimensions[3].height = 22

    # ── Строка 4: Подзаголовки столбцов ─────────────────────────────
    for col, label in enumerate(SUBHEADERS, start=1):
        set_cell(ws, 4, col, label,
                 fill=make_fill(C_SUBHDR),
                 font=Font(bold=True, color=C_SUBHDR_FG, size=9, name="Calibri"),
                 align=center_top, border=thin_border)
    ws.row_dimensions[4].height = 32

    # ── Строки данных ─────────────────────────────────────────────────
    for i, row in enumerate(rows):
        r = 5 + i
        ch_type   = row[1]
        row_color = C_ROW_BORN if ch_type == "врождённая" else C_ROW_ACQ
        row_fill  = make_fill(row_color)

        for col, val in enumerate(row, start=1):
            # Столбец 4 — Индекс: цвет по знаку/вердикту
            if col == 4:
                verdict = row[8] if len(row) > 8 else ""
                if verdict == "социальная":
                    idx_fill = make_fill(C_IDX_SOC)
                    label_v  = f"{val}  ▲ соц."
                elif verdict == "медицинская":
                    idx_fill = make_fill(C_IDX_MED)
                    label_v  = f"{val}  ▼ мед."
                else:
                    idx_fill = row_fill
                    label_v  = val
                set_cell(ws, r, col, label_v,
                         fill=idx_fill,
                         font=Font(bold=True, size=9, name="Calibri"),
                         align=center_mid, border=thin_border)
            # Столбец 9 — Вердикт: цвет по значению
            elif col == 9:
                if val == "социальная":
                    v_fill = make_fill(C_IDX_SOC)
                elif val == "медицинская":
                    v_fill = make_fill(C_IDX_MED)
                else:
                    v_fill = row_fill
                set_cell(ws, r, col, val,
                         fill=v_fill,
                         font=Font(bold=True, size=9, name="Calibri"),
                         align=center_mid, border=thin_border)
            # Числовые столбцы 5 и 7 — цвет по модели
            elif col == 5:
                set_cell(ws, r, col, val,
                         fill=make_fill("FADBD8"),
                         font=Font(size=9, name="Calibri"),
                         align=center_mid, border=thin_border)
            elif col == 7:
                set_cell(ws, r, col, val,
                         fill=make_fill("D5F5E3"),
                         font=Font(size=9, name="Calibri"),
                         align=center_mid, border=thin_border)
            else:
                set_cell(ws, r, col, val,
                         fill=row_fill,
                         font=Font(size=9, name="Calibri"),
                         align=wrap_align if col in (6, 8) else center_mid,
                         border=thin_border)

        ws.row_dimensions[r].height = 56

    # ── Разделительная граница между группами ────────────────────────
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
        4: 20,   # Индекс
        5: 14,   # Мед. всего
        6: 50,   # Топ мед. слов
        7: 14,   # Соц. всего
        8: 50,   # Топ соц. слов
        9: 16,   # Вердикт
    }
    for col, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col)].width = width

    ws.freeze_panes = "B5"

    # ── Лист «Итог по группам» ────────────────────────────────────────
    ws2 = wb.create_sheet("Итог по группам")

    born_rows     = [r for r in rows if r[1] == "врождённая"]
    acquired_rows = [r for r in rows if r[1] == "приобретённая"]

    def avg_score(group):
        scores = []
        for r in group:
            try:
                scores.append(float(r[3]))
            except (ValueError, IndexError):
                pass
        return sum(scores) / len(scores) if scores else 0.0

    def sum_col(group, col_idx):
        total = 0
        for r in group:
            try:
                total += int(r[col_idx])
            except (ValueError, IndexError):
                pass
        return total

    avg_b = avg_score(born_rows)
    avg_a = avg_score(acquired_rows)

    med_b = sum_col(born_rows, 4)
    soc_b = sum_col(born_rows, 6)
    med_a = sum_col(acquired_rows, 4)
    soc_a = sum_col(acquired_rows, 6)

    ws2.column_dimensions["A"].width = 30
    ws2.column_dimensions["B"].width = 22
    ws2.column_dimensions["C"].width = 22
    ws2.column_dimensions["D"].width = 22
    ws2.column_dimensions["E"].width = 22

    header_font  = Font(bold=True, color="FFFFFF", size=10, name="Calibri")
    normal_font  = Font(size=10, name="Calibri")
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align   = Alignment(horizontal="left",   vertical="center", wrap_text=True)

    def ws2_cell(row, col, val, fill=None, font=None, align=None):
        c = ws2.cell(row=row, column=col, value=val)
        if fill:  c.fill      = fill
        if font:  c.font      = font
        if align: c.alignment = align
        c.border = thin_border
        return c

    # Строка заголовков
    for col, label in enumerate(
        ["Группа", "Каналов", "Средний индекс", "Мед. слов (сумма)", "Соц. слов (сумма)"],
        start=1
    ):
        ws2_cell(1, col, label,
                 fill=make_fill(C_TITLE_BG),
                 font=header_font, align=center_align)
    ws2.row_dimensions[1].height = 22

    # Данные по группам
    group_data = [
        ("Врождённая инвалидность",    len(born_rows),     avg_b, med_b, soc_b),
        ("Приобретённая инвалидность",  len(acquired_rows), avg_a, med_a, soc_a),
    ]
    for i, (grp, cnt, avg, med, soc) in enumerate(group_data, start=2):
        if avg > 0:
            idx_fill   = make_fill(C_IDX_SOC)
            idx_label  = f"{avg:+.3f}  ▲ соц."
        else:
            idx_fill   = make_fill(C_IDX_MED)
            idx_label  = f"{avg:+.3f}  ▼ мед."

        ws2_cell(i, 1, grp,  font=normal_font, align=left_align)
        ws2_cell(i, 2, cnt,  font=normal_font, align=center_align)
        ws2_cell(i, 3, idx_label, fill=idx_fill,
                 font=Font(bold=True, size=10, name="Calibri"), align=center_align)
        ws2_cell(i, 4, med,  fill=make_fill("FADBD8"),
                 font=normal_font, align=center_align)
        ws2_cell(i, 5, soc,  fill=make_fill("D5F5E3"),
                 font=normal_font, align=center_align)
        ws2.row_dimensions[i].height = 20

    # Итоговая строка
    ws2_cell(4, 1, "ВСЕГО / СРЕДНЕЕ",
             fill=make_fill(C_SUBHDR),
             font=header_font, align=left_align)
    ws2_cell(4, 2, len(rows),
             fill=make_fill(C_SUBHDR), font=header_font, align=center_align)
    avg_all = avg_score(rows)
    ws2_cell(4, 3, f"{avg_all:+.3f}",
             fill=make_fill(C_SUBHDR), font=header_font, align=center_align)
    ws2_cell(4, 4, med_b + med_a,
             fill=make_fill(C_SUBHDR), font=header_font, align=center_align)
    ws2_cell(4, 5, soc_b + soc_a,
             fill=make_fill(C_SUBHDR), font=header_font, align=center_align)
    ws2.row_dimensions[4].height = 20

    wb.save(OUTPUT_XLS)
    print(f"OK  Сохранено: {OUTPUT_XLS}")


def main():
    rows = []
    with open(INPUT_CSV, newline="", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        next(reader)  # пропустить заголовок
        for row in reader:
            rows.append(row)

    if not rows:
        print("results_model.csv пуст или не найден.")
        return

    build_excel(rows)


if __name__ == "__main__":
    main()
