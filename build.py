import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import datetime

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Escala Jan-2027"

FONT = "Arial"
names = ["Anne", "Nayane", "Edineia", "Vitória", "Eduarda"]
dias_pt = ["Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado", "Domingo"]

# Pattern B rotation order for the 4 full weeks in January
pattern_b_order = ["Anne", "Nayane", "Edineia", "Vitória"]  # Garçonete 5 takes over in Feb

# Build day list for January 2027
start = datetime.date(2027, 1, 1)
days = [start + datetime.timedelta(days=i) for i in range(31)]

def week_index(d):
    # Full weeks: Jan4-10=0, Jan11-17=1, Jan18-24=2, Jan25-31=3; Jan1-3 => None (lead-in, everyone works)
    if d < datetime.date(2027, 1, 4):
        return None
    return (d - datetime.date(2027, 1, 4)).days // 7

def schedule_for_day(d):
    """Return dict name -> 'Trabalha'/'Folga'"""
    wd = d.weekday()  # 0=Mon
    wi = week_index(d)
    result = {}
    if wi is None or wi > 3:
        for n in names:
            result[n] = "Trabalha"
        return result
    pb_person = pattern_b_order[wi]
    for n in names:
        if n == pb_person:
            # Pattern B: folga Wed(2)/Thu(3), trabalha resto
            result[n] = "Folga" if wd in (2, 3) else "Trabalha"
        else:
            # Pattern A: folga Mon(0)/Tue(1), trabalha resto
            result[n] = "Folga" if wd in (0, 1) else "Trabalha"
    return result

# Styles
header_font = Font(name=FONT, bold=True, color="FFFFFF", size=11)
header_fill = PatternFill("solid", fgColor="2F5B7C")
title_font = Font(name=FONT, bold=True, size=14)
note_font = Font(name=FONT, italic=True, size=9, color="555555")
normal_font = Font(name=FONT, size=10)
bold_font = Font(name=FONT, bold=True, size=10)
folga_fill = PatternFill("solid", fgColor="F2DCDB")
trabalha_fill = PatternFill("solid", fgColor="DCE6F1")
weekend_fill = PatternFill("solid", fgColor="FFF2CC")
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal="center", vertical="center")

ws["A1"] = "Escala Garçonetes — Janeiro/2027 (modelo 5x2, abertura delivery seg/ter)"
ws["A1"].font = title_font
ws.merge_cells("A1:H1")

ws["A2"] = ("Seg e Ter: delivery-only, só 1 garçonete de apoio. Qua-Dom: salão completo. "
            "Cada garçonete revezando folga Seg+Ter (padrão) ou, numa semana no mês, Qua+Qui (cobertura seg/ter).")
ws["A2"].font = note_font
ws.merge_cells("A2:H2")

headers = ["Data", "Dia"] + names + ["Nº trabalhando"]
header_row = 4
for col, h in enumerate(headers, start=1):
    c = ws.cell(row=header_row, column=col, value=h)
    c.font = header_font
    c.fill = header_fill
    c.alignment = center
    c.border = border

row = header_row + 1
first_data_row = row
for d in days:
    sched = schedule_for_day(d)
    ws.cell(row=row, column=1, value=d.strftime("%d/%m/%Y")).font = normal_font
    dia_nome = dias_pt[d.weekday()]
    dia_cell = ws.cell(row=row, column=2, value=dia_nome)
    dia_cell.font = normal_font
    if d.weekday() >= 4:  # Fri, Sat, Sun
        dia_cell.fill = weekend_fill
        ws.cell(row=row, column=1).fill = weekend_fill
    for i, n in enumerate(names):
        col = 3 + i
        val = sched[n]
        cell = ws.cell(row=row, column=col, value=val)
        cell.font = normal_font
        cell.alignment = center
        cell.fill = folga_fill if val == "Folga" else trabalha_fill
        cell.border = border
    # Nº trabalhando formula
    first_col_letter = get_column_letter(3)
    last_col_letter = get_column_letter(3 + len(names) - 1)
    ws.cell(row=row, column=3 + len(names),
            value=f'=COUNTIF({first_col_letter}{row}:{last_col_letter}{row},"Trabalha")').font = normal_font
    ws.cell(row=row, column=3 + len(names)).alignment = center
    ws.cell(row=row, column=3 + len(names)).border = border
    ws.cell(row=row, column=1).border = border
    ws.cell(row=row, column=2).border = border
    row += 1
last_data_row = row - 1

# Totals row
tot_row = row + 1
ws.cell(row=tot_row, column=2, value="Total dias trabalhados (mês):").font = bold_font
for i, n in enumerate(names):
    col = 3 + i
    col_letter = get_column_letter(col)
    c = ws.cell(row=tot_row, column=col,
                value=f'=COUNTIF({col_letter}{first_data_row}:{col_letter}{last_data_row},"Trabalha")')
    c.font = bold_font
    c.alignment = center

tot_row2 = tot_row + 1
ws.cell(row=tot_row2, column=2, value="Total folgas (mês):").font = bold_font
for i, n in enumerate(names):
    col = 3 + i
    col_letter = get_column_letter(col)
    c = ws.cell(row=tot_row2, column=col,
                value=f'=COUNTIF({col_letter}{first_data_row}:{col_letter}{last_data_row},"Folga")')
    c.font = bold_font
    c.alignment = center

note_row = tot_row2 + 2
ws.cell(row=note_row, column=1,
        value=("Obs: Garçonete 5 fica com folga fixa Seg+Ter em janeiro (só 4 semanas cheias no mês p/ 5 pessoas "
               "no rodízio). Em fevereiro ela entra no rodízio de cobertura (folga Qua+Qui), mantendo ninguém com folga fixa no longo prazo.")).font = note_font
ws.merge_cells(f"A{note_row}:H{note_row}")

# Column widths
widths = [12, 10, 12, 12, 12, 12, 14, 15]
for i, w in enumerate(widths, start=1):
    ws.column_dimensions[get_column_letter(i)].width = w

ws.freeze_panes = "A5"

wb.save("/home/claude/escala/escala_garconetes_janeiro2027.xlsx")
print("saved")
