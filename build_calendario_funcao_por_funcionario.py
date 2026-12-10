import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import calendar
import datetime
import sys
sys.path.insert(0, "/home/claude/escala")
from build_geral import role_for, ALL_NAMES, start_monday, effective_weekday, EFFECTIVE_WD

FONT = "Arial"
end_date = datetime.date(2027, 1, 31)

MESES_PT = ["", "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho",
            "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]
DIAS_SEMANA = ["Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado", "Domingo"]

title_font = Font(name=FONT, bold=True, size=14)
note_font = Font(name=FONT, italic=True, size=9, color="555555")
weekday_header_font = Font(name=FONT, bold=True, size=10, color="FFFFFF")
weekday_header_fill = PatternFill("solid", fgColor="2F5B7C")

day_num_font_normal = Font(name=FONT, bold=True, size=11, color="2F5B7C")
day_num_font_work = Font(name=FONT, bold=True, size=11, color="1E5631")
day_num_font_folga = Font(name=FONT, bold=True, size=11, color="FFFFFF")
day_num_font_outrange = Font(name=FONT, bold=True, size=10, color="BFBFBF")

funcao_font = Font(name=FONT, bold=True, size=10, color="1E5631")
folga_label_font = Font(name=FONT, bold=True, size=11, color="FFFFFF")

out_of_range_fill = PatternFill("solid", fgColor="F2F2F2")
work_fill = PatternFill("solid", fgColor="E2EFDA")
folga_fill = PatternFill("solid", fgColor="C00000")

thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
top_left = Alignment(horizontal="left", vertical="top", wrap_text=True)
center = Alignment(horizontal="center", vertical="center")

DAYNUM_ROWS = 1
INFO_ROWS = 2
BLOCK_ROWS = DAYNUM_ROWS + INFO_ROWS


def build_month_block(ws, start_row, year, month, name):
    ws.cell(row=start_row, column=1, value=f"{MESES_PT[month]} {year}").font = title_font
    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=7)

    header_row = start_row + 2
    for col, label in enumerate(DIAS_SEMANA, start=1):
        c = ws.cell(row=header_row, column=col, value=label)
        c.font = weekday_header_font
        c.fill = weekday_header_fill
        c.alignment = center
        c.border = border

    cal = calendar.Calendar(firstweekday=0)
    month_days = list(cal.itermonthdates(year, month))
    weeks = [month_days[i:i + 7] for i in range(0, len(month_days), 7)]

    row = header_row + 1
    for week in weeks:
        top_row = row
        for col, day_date in enumerate(week, start=1):
            in_month = day_date.month == month
            in_range = start_monday <= day_date <= end_date

            num_cell = ws.cell(row=top_row, column=col)
            ws.merge_cells(start_row=top_row + DAYNUM_ROWS, start_column=col,
                            end_row=top_row + BLOCK_ROWS - 1, end_column=col)
            info_cell = ws.cell(row=top_row + DAYNUM_ROWS, column=col)

            if not in_month:
                num_cell.fill = out_of_range_fill
                info_cell.fill = out_of_range_fill
            elif not in_range:
                num_cell.value = day_date.day
                num_cell.font = day_num_font_outrange
                num_cell.fill = out_of_range_fill
                num_cell.alignment = Alignment(horizontal="left", vertical="center")
                info_cell.fill = out_of_range_fill
            else:
                func = role_for(name, day_date)
                is_folga = (func == "Folga")
                fill = folga_fill if is_folga else work_fill

                num_cell.value = day_date.day
                num_cell.font = day_num_font_folga if is_folga else day_num_font_work
                num_cell.fill = fill
                num_cell.alignment = Alignment(horizontal="left", vertical="center")

                if is_folga:
                    info_cell.value = "FOLGA"
                    info_cell.font = folga_label_font
                    info_cell.alignment = center
                else:
                    info_cell.value = func
                    info_cell.font = funcao_font
                    info_cell.alignment = center
                info_cell.fill = fill

            for r in range(top_row, top_row + BLOCK_ROWS):
                ws.cell(row=r, column=col).border = border

        row += BLOCK_ROWS

    return row + 1


def build_calendar_for(wb, name):
    ws = wb.create_sheet(name[:31])
    ws["A1"] = f"Escala — {name}"
    ws["A1"].font = title_font
    ws.merge_cells("A1:G1")
    ws["A2"] = ("Verde = dia de trabalho, com a função daquele dia. Vermelho = folga. "
                "Opção 2 (segunda fechada, quinta delivery-only, com ajustes de Natal/Ano Novo).")
    ws["A2"].font = note_font
    ws.merge_cells("A2:G2")

    next_row = build_month_block(ws, 4, 2026, 12, name)
    build_month_block(ws, next_row, 2027, 1, name)

    for col in range(1, 8):
        ws.column_dimensions[get_column_letter(col)].width = 15
    ws.freeze_panes = None


wb = openpyxl.Workbook()
wb.remove(wb.active)

for name in ALL_NAMES:
    build_calendar_for(wb, name)

wb.save("/home/claude/escala/escala_por_funcionario_com_funcao.xlsx")
print("saved, sheets:", wb.sheetnames)
