import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import datetime
import sys
sys.path.insert(0, "/home/claude/escala")
from build_opcao1 import role_for_opcao1, ALL_NAMES, start_monday, dias_pt

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Opção 1 - Dia a Dia"

FONT = "Arial"
title_font = Font(name=FONT, bold=True, size=14)
note_font = Font(name=FONT, italic=True, size=9, color="555555")
day_font = Font(name=FONT, bold=True, size=12, color="FFFFFF")
sub_font = Font(name=FONT, bold=True, size=10, color="555555")
normal_font = Font(name=FONT, size=10)
folga_font = Font(name=FONT, size=10, italic=True, color="7F0000")

day_fill_normal = PatternFill("solid", fgColor="2F5B7C")
day_fill_delivery = PatternFill("solid", fgColor="BF8F00")
day_fill_sunday = PatternFill("solid", fgColor="C00000")
work_fill = PatternFill("solid", fgColor="E2EFDA")
folga_row_fill = PatternFill("solid", fgColor="FBE5D6")
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

ws["A1"] = "Escala Saborey, dia a dia — Opção 1 (aberto todo dia) — 14/12/2026 a 31/01/2027"
ws["A1"].font = title_font
ws.merge_cells("A1:D1")
ws["A2"] = "Seg/Ter só delivery. Qua-Sáb completo. Domingo reforçado (todo mundo). Todo mundo em 5x2 real."
ws["A2"].font = note_font
ws.merge_cells("A2:D2")

row = 4
days = [start_monday + datetime.timedelta(days=i) for i in range(49)]
ORDER_HINT = {"Garçonete": 0, "Caixa": 1, "Suco": 2, "Pizza": 3, "Chapa": 4, "Pratos": 5,
              "Caldo": 6, "Delivery": 7, "Suco (apoio)": 2.5, "Delivery (apoio)": 7.5,
              "Pizza (apoio)": 3.5, "Caldo (apoio)": 6.5}

for d in days:
    wd = d.weekday()
    header_fill = day_fill_normal
    if wd in (0, 1):
        header_fill = day_fill_delivery
    elif wd == 6:
        header_fill = day_fill_sunday

    ws.cell(row=row, column=1, value=f"{d.strftime('%d/%m/%Y')} — {dias_pt[wd]}")
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    c = ws.cell(row=row, column=1)
    c.font = day_font
    c.fill = header_fill
    c.alignment = Alignment(horizontal="left", vertical="center")
    for col in range(1, 5):
        ws.cell(row=row, column=col).fill = header_fill
        ws.cell(row=row, column=col).border = border
    row += 1

    working, off = [], []
    for name in ALL_NAMES:
        func = role_for_opcao1(name, d)
        (off if func == "Folga" else working).append((name, func))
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
    ws.cell(row=row, column=2, value=", ".join(n for n, _ in off)).font = folga_font
    ws.cell(row=row, column=2).fill = folga_row_fill
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=4)
    ws.cell(row=row, column=1).border = border
    row += 2

ws.column_dimensions["A"].width = 14
ws.column_dimensions["B"].width = 20
ws.column_dimensions["C"].width = 20
ws.column_dimensions["D"].width = 20

wb.save("/home/claude/escala/escala_opcao1_dia_a_dia.xlsx")
print("saved")
