import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import datetime

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Escala Cozinha Jan-2027"

FONT = "Arial"
names = ["Rosely", "Juliana", "Diuly", "Andréia", "Mickaele", "Vânia", "Janiele", "Maria"]
roles_order = ["A", "B", "C1", "C2", "C3", "C4", "D1", "D2"]
dias_pt = ["Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado", "Domingo"]

# role -> which weekday indices (0=Mon) it rests on
role_rest_days = {
    "A": [0],        # Monday only
    "B": [1],        # Tuesday only
    "C1": [2],       # Wednesday only
    "C2": [3],       # Thursday only
    "C3": [4],       # Friday only
    "C4": [5],       # Saturday only
    "D1": [2, 4],    # Wed + Fri
    "D2": [3, 5],    # Thu + Sat
    # Sunday (6): nobody rests, by design
}

NO_TUESDAY_REST = {"Diuly", "Maria"}  # must always work Tuesday

def week_assignment(w):
    """w = week number (0,1,2,...). Returns dict role -> person name."""
    assign = {roles_order[i]: names[(w + i) % 8] for i in range(8)}
    # fix H2 conflict
    if assign["B"] in NO_TUESDAY_REST:
        assign["A"], assign["B"] = assign["B"], assign["A"]
    return assign

def week_index(d):
    # Monday-start weeks; week0 = Dec28,2026-Jan3,2027
    ref_monday = datetime.date(2026, 12, 28)
    return (d - ref_monday).days // 7

def schedule_for_day(d):
    wd = d.weekday()
    wi = week_index(d)
    assign = week_assignment(wi)
    person_role = {v: k for k, v in assign.items()}
    result = {}
    for n in names:
        role = person_role[n]
        result[n] = "Folga" if wd in role_rest_days[role] else "Trabalha"
    return result

start = datetime.date(2027, 1, 1)
days = [start + datetime.timedelta(days=i) for i in range(31)]

header_font = Font(name=FONT, bold=True, color="FFFFFF", size=11)
header_fill = PatternFill("solid", fgColor="4F6228")
title_font = Font(name=FONT, bold=True, size=14)
note_font = Font(name=FONT, italic=True, size=9, color="555555")
normal_font = Font(name=FONT, size=10)
bold_font = Font(name=FONT, bold=True, size=10)
folga_fill = PatternFill("solid", fgColor="F2DCDB")
trabalha_fill = PatternFill("solid", fgColor="E2EFDA")
weekend_fill = PatternFill("solid", fgColor="FFF2CC")
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal="center", vertical="center")

ws["A1"] = "Escala Cozinha — Janeiro/2027 (Seg/Ter = 7 pessoas; Qua-Sáb = 6; Domingo = 8, ninguém folga)"
ws["A1"].font = title_font
ws.merge_cells("A1:J1")

ws["A2"] = ("Domingo sempre com as 8 pessoas (nenhuma folga). Diuly e Maria sempre trabalham terça. "
            "Demanda semanal (46 pessoas-dia) fica bem acima da capacidade de um 5x2 puro (40): "
            "6 pessoas por semana fazem 6 dias (1 folga) e só 2 fazem 5 dias (2 folgas), revezando quem pega a semana mais leve.")
ws["A2"].font = note_font
ws.merge_cells("A2:J2")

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
    if d.weekday() >= 4:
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
        value=("Obs: Rosane fica fora da escala (conforme combinado). Com domingo sempre cheio, a média cai pra "
               "~5,75 dias trabalhados/semana por pessoa (bem longe de um 5x2 folgado) — rotação muda toda semana "
               "pra ninguém ficar preso ao mesmo ritmo. Se a intenção é um 5x2 de verdade, vale pensar em reforço "
               "de equipe ou abrir mão de folga zero no domingo.")).font = note_font
ws.merge_cells(f"A{note_row}:J{note_row}")

widths = [12, 10, 10, 10, 10, 10, 10, 10, 10, 15]
for i, w in enumerate(widths, start=1):
    ws.column_dimensions[get_column_letter(i)].width = w

ws.freeze_panes = "A5"
wb.save("/home/claude/escala/escala_cozinha_janeiro2027.xlsx")
print("saved")
