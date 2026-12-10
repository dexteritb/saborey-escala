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

wb = openpyxl.Workbook()
wb.remove(wb.active)

title_font = Font(name=FONT, bold=True, size=14)
note_font = Font(name=FONT, italic=True, size=9, color="555555")
weekday_header_font = Font(name=FONT, bold=True, size=10, color="FFFFFF")
weekday_header_fill = PatternFill("solid", fgColor="2F5B7C")

day_num_font_normal = Font(name=FONT, bold=True, size=11, color="2F5B7C")
day_num_font_closed = Font(name=FONT, bold=True, size=11, color="808080")
day_num_font_special = Font(name=FONT, bold=True, size=11, color="C00000")
day_num_font_outrange = Font(name=FONT, bold=True, size=10, color="BFBFBF")

folga_font = Font(name=FONT, size=9, color="7F0000")
nobody_font = Font(name=FONT, size=9, italic=True, color="595959")
closed_label_font = Font(name=FONT, size=9, italic=True, color="808080")

out_of_range_fill = PatternFill("solid", fgColor="F2F2F2")
normal_fill = PatternFill("solid", fgColor="FFFFFF")
closed_fill = PatternFill("solid", fgColor="E7E6E6")
special_fill = PatternFill("solid", fgColor="FCE4D6")

thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
top_left = Alignment(horizontal="left", vertical="top", wrap_text=True)
center = Alignment(horizontal="center", vertical="center")

DAYNUM_ROWS = 1
FOLGA_ROWS = 5
BLOCK_ROWS = DAYNUM_ROWS + FOLGA_ROWS


def build_month_sheet(wb, year, month):
    sheet_name = f"{MESES_PT[month]} {year}"
    ws = wb.create_sheet(sheet_name)

    ws["A1"] = f"Calendário de Folgas — {MESES_PT[month]} {year}"
    ws["A1"].font = title_font
    ws.merge_cells("A1:G1")
    ws["A2"] = ("Mostra só quem está de folga em cada dia (Opção 2: segunda fechada, quinta delivery-only, "
                "com os ajustes de Natal/Ano Novo). Cinza = fechado. Laranja = dia reforçado de feriado.")
    ws["A2"].font = note_font
    ws.merge_cells("A2:G2")

    header_row = 4
    for col, label in enumerate(DIAS_SEMANA, start=1):
        c = ws.cell(row=header_row, column=col, value=label)
        c.font = weekday_header_font
        c.fill = weekday_header_fill
        c.alignment = center
        c.border = border

    cal = calendar.Calendar(firstweekday=0)  # semana começa na segunda
    month_days = list(cal.itermonthdates(year, month))
    weeks = [month_days[i:i + 7] for i in range(0, len(month_days), 7)]

    row = header_row + 1
    for week in weeks:
        top_row = row
        for col, day_date in enumerate(week, start=1):
            in_month = day_date.month == month
            in_range = start_monday <= day_date <= end_date

            # linha do número do dia
            num_cell = ws.cell(row=top_row, column=col)
            # bloco de folgas (linhas abaixo, mescladas)
            ws.merge_cells(start_row=top_row + DAYNUM_ROWS, start_column=col,
                            end_row=top_row + BLOCK_ROWS - 1, end_column=col)
            folga_cell = ws.cell(row=top_row + DAYNUM_ROWS, column=col)

            if not in_month:
                num_cell.fill = out_of_range_fill
                folga_cell.fill = out_of_range_fill
            elif not in_range:
                num_cell.value = day_date.day
                num_cell.font = day_num_font_outrange
                num_cell.fill = out_of_range_fill
                num_cell.alignment = Alignment(horizontal="left", vertical="center")
                folga_cell.fill = out_of_range_fill
            else:
                eff_wd = effective_weekday(day_date)
                is_special = day_date in EFFECTIVE_WD
                if eff_wd == 0:
                    fill, num_font = closed_fill, day_num_font_closed
                elif is_special:
                    fill, num_font = special_fill, day_num_font_special
                else:
                    fill, num_font = normal_fill, day_num_font_normal

                num_cell.value = day_date.day
                num_cell.font = num_font
                num_cell.fill = fill
                num_cell.alignment = Alignment(horizontal="left", vertical="center")

                if eff_wd == 0:
                    folga_cell.value = "FECHADO\n(todos de folga)"
                    folga_cell.font = closed_label_font
                else:
                    folga_names = [n for n in ALL_NAMES if role_for(n, day_date) == "Folga"]
                    if folga_names:
                        folga_cell.value = "Folga:\n" + "\n".join(folga_names)
                        folga_cell.font = folga_font
                    else:
                        folga_cell.value = "(ninguém de folga)"
                        folga_cell.font = nobody_font
                folga_cell.fill = fill

            folga_cell.alignment = top_left

            for r in range(top_row, top_row + BLOCK_ROWS):
                ws.cell(row=r, column=col).border = border

        row += BLOCK_ROWS

    for col in range(1, 8):
        ws.column_dimensions[get_column_letter(col)].width = 17
    for week_idx in range(len(weeks)):
        r0 = header_row + 1 + week_idx * BLOCK_ROWS
        ws.row_dimensions[r0].height = 16
        for r in range(r0 + DAYNUM_ROWS, r0 + BLOCK_ROWS):
            ws.row_dimensions[r].height = 14
    ws.freeze_panes = None
    return ws


build_month_sheet(wb, 2026, 12)
build_month_sheet(wb, 2027, 1)

wb.save("/home/claude/escala/calendario_folgas.xlsx")
print("saved")
