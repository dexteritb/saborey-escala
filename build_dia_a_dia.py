import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import datetime
import sys
sys.path.insert(0, "/home/claude/escala")
from build_geral import role_for, ALL_NAMES, start_monday, dias_pt, effective_weekday, EFFECTIVE_WD

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Escala Dia a Dia"

FONT = "Arial"
title_font = Font(name=FONT, bold=True, size=14)
note_font = Font(name=FONT, italic=True, size=9, color="555555")
day_font = Font(name=FONT, bold=True, size=12, color="FFFFFF")
sub_font = Font(name=FONT, bold=True, size=10, color="555555")
normal_font = Font(name=FONT, size=10)
folga_font = Font(name=FONT, size=10, italic=True, color="7F0000")

day_fill_normal = PatternFill("solid", fgColor="2F5B7C")
day_fill_closed = PatternFill("solid", fgColor="808080")
day_fill_sunday = PatternFill("solid", fgColor="C00000")
work_fill = PatternFill("solid", fgColor="E2EFDA")
folga_row_fill = PatternFill("solid", fgColor="FBE5D6")
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

ws["A1"] = "Escala Saborey, dia a dia — 14/12/2026 a 31/01/2027"
ws["A1"].font = title_font
ws.merge_cells("A1:D1")
ws["A2"] = "Opção 2: segunda fechada, quinta delivery-only. Lista de quem trabalha (e em qual função) e quem folga, por dia."
ws["A2"].font = note_font
ws.merge_cells("A2:D2")

row = 4
days = [start_monday + datetime.timedelta(days=i) for i in range(49)]

ORDER_HINT = {"Garçonete": 0, "Caixa": 1, "Suco": 2, "Suco (apoio)": 2, "Pizza": 3, "Pizza (apoio)": 3,
              "Chapa": 4, "Pratos": 5, "Caldo": 6, "Caldo (apoio)": 6, "Delivery": 7, "Delivery (apoio)": 7}

for d in days:
    wd = d.weekday()
    wd_eff = effective_weekday(d)
    header_fill = day_fill_normal
    if wd_eff == 3:
        header_fill = day_fill_closed
    elif wd_eff == 6:
        header_fill = day_fill_sunday

    label = f"{d.strftime('%d/%m/%Y')} — {dias_pt[wd]}"
    if d in EFFECTIVE_WD:
        label += " (ajuste Natal/Ano Novo: dia reforçado — todo mundo trabalhando)"
    ws.cell(row=row, column=1, value=label)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    c = ws.cell(row=row, column=1)
    c.font = day_font
    c.fill = header_fill
    c.alignment = Alignment(horizontal="left", vertical="center")
    for col in range(1, 5):
        ws.cell(row=row, column=col).fill = header_fill
        ws.cell(row=row, column=col).border = border
    row += 1

    if wd_eff == 3:
        ws.cell(row=row, column=1, value="FECHADO — ninguém trabalha, ninguém escalado").font = Font(
            name=FONT, italic=True, size=10, color="808080")
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
        row += 2
        continue

    working = []
    off = []
    for name in ALL_NAMES:
        func = role_for(name, d)
        if func == "Folga":
            off.append(name)
        else:
            working.append((name, func))
    working.sort(key=lambda x: ORDER_HINT.get(x[1], 99))

    ws.cell(row=row, column=1, value="Trabalhando").font = sub_font
    ws.cell(row=row, column=2, value="Função").font = sub_font
    row += 1
    for name, func in working:
        ws.cell(row=row, column=1, value=name).font = normal_font
        ws.cell(row=row, column=2, value=func).font = normal_font
        ws.cell(row=row, column=1).fill = work_fill
        ws.cell(row=row, column=2).fill = work_fill
        for col in (1, 2):
            ws.cell(row=row, column=col).border = border
        row += 1

    ws.cell(row=row, column=1, value="Folga").font = sub_font
    ws.cell(row=row, column=1).fill = folga_row_fill
    ws.cell(row=row, column=2, value=", ".join(off)).font = folga_font
    ws.cell(row=row, column=2).fill = folga_row_fill
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=4)
    ws.cell(row=row, column=1).border = border
    row += 2  # blank separator line

ws.column_dimensions["A"].width = 14
ws.column_dimensions["B"].width = 20
ws.column_dimensions["C"].width = 20
ws.column_dimensions["D"].width = 20
ws.freeze_panes = None

wb.save("/home/claude/escala/escala_dia_a_dia_dez_jan.xlsx")
print("saved, total rows:", row)
