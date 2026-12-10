import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import datetime
import sys
sys.path.insert(0, "/home/claude/escala")
from build_opcao1 import role_for_opcao1 as _op1, ALL_NAMES, start_monday, dias_pt

def role_for_opcao3(name, d):
    wd = d.weekday()
    idx = (d - start_monday).days

    # Chapa: Janiele works on even idx, Vânia on odd idx; both work Sunday.
    if name == "Janiele":
        if wd == 6:
            return "Chapa"
        on = (idx % 2 == 0)
        if not on:
            return "Caldo (apoio)" if wd in (2, 3, 4, 5) else "Folga"  # covers Maria on her off-chapa day
        return "Chapa"
    if name == "Vânia":
        if wd == 6:
            return "Chapa"
        on = (idx % 2 == 1)
        return "Chapa" if on else "Folga"

    # Pratos teams: Team A (Rosane, Noelene) on even idx; Team B (Andréia, Juliana) on odd idx; both work Sunday.
    if name in ("Rosane", "Noelene"):
        if wd == 6:
            return "Pratos"
        return "Pratos" if idx % 2 == 0 else "Folga"
    if name == "Andréia":
        if wd == 6:
            return "Pratos"
        return "Pratos" if idx % 2 == 1 else "Folga"
    if name == "Juliana":
        if wd == 6:
            return "Pratos"
        on = (idx % 2 == 1)
        if on:
            return "Pratos"
        # team B "off" day: covers pizza backup for Diuly on Wed-Sat, otherwise rests
        return "Pizza (apoio)" if wd in (2, 3, 4, 5) else "Folga"

    # Maria rests on Wed-Sat exactly when Janiele is free (her off-chapa day); works otherwise.
    if name == "Maria":
        if wd in (0, 1, 6):
            return "Caldo"
        janiele_free = (idx % 2 == 1)
        return "Folga" if janiele_free else "Caldo"

    # Diuly rests on Wed-Sat exactly when Juliana is free (her off-pratos day, idx even); works otherwise.
    if name == "Diuly":
        if wd in (0, 1, 6):
            return "Pizza"
        juliana_free = (idx % 2 == 0)
        return "Folga" if juliana_free else "Pizza"

    # Everyone else (garçonetes, Eduarda, Roseli, Mickaele): same as Opção 1.
    return _op1(name, d)

if __name__ == "__main__":
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Opção 3 - Dia a Dia"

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
    plantao_fill = PatternFill("solid", fgColor="DDEBF7")
    folga_row_fill = PatternFill("solid", fgColor="FBE5D6")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws["A1"] = "Escala Saborey, dia a dia — Opção 3 (12x36 em chapa e pratos) — 14/12/2026 a 31/01/2027"
    ws["A1"].font = title_font
    ws.merge_cells("A1:D1")
    ws["A2"] = ("Chapa (Janiele/Vânia) e pratos (Rosane+Noelene vs Andréia+Juliana) alternam dia sim, dia não (12x36). "
                "Demais cargos seguem igual à Opção 1 (5x2). Domingo: todo mundo trabalha, mesmo fora do dia 'certo' "
                "do rodízio — ajustar a virada seguinte pra manter as 36h de descanso.")
    ws["A2"].font = note_font
    ws.merge_cells("A2:D2")

    row = 4
    days = [start_monday + datetime.timedelta(days=i) for i in range(49)]
    ORDER_HINT = {"Garçonete": 0, "Caixa": 1, "Suco": 2, "Pizza": 3, "Chapa": 4, "Pratos": 5,
                  "Caldo": 6, "Delivery": 7, "Suco (apoio)": 2.5, "Delivery (apoio)": 7.5,
                  "Pizza (apoio)": 3.5, "Caldo (apoio)": 6.5}
    PLANTAO_NAMES = {"Janiele", "Vânia", "Rosane", "Noelene", "Andréia", "Juliana"}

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
            func = role_for_opcao3(name, d)
            (off if func == "Folga" else working).append((name, func))
        working.sort(key=lambda x: ORDER_HINT.get(x[1], 99))

        ws.cell(row=row, column=1, value="Trabalhando").font = sub_font
        ws.cell(row=row, column=2, value="Função").font = sub_font
        row += 1
        for name, func in working:
            fill = plantao_fill if name in PLANTAO_NAMES else work_fill
            tag = " (12x36)" if name in PLANTAO_NAMES else ""
            ws.cell(row=row, column=1, value=name).font = normal_font
            ws.cell(row=row, column=2, value=func + tag).font = normal_font
            ws.cell(row=row, column=1).fill = fill
            ws.cell(row=row, column=2).fill = fill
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
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 20

    wb.save("/home/claude/escala/escala_opcao3_dia_a_dia.xlsx")
    print("saved")

    NEEDS = {0: 7, 1: 7, 2: 10, 3: 10, 4: 10, 5: 10, 6: 14}
    problems = []
    work_count = {n: 0 for n in ALL_NAMES}
    rest_count = {n: 0 for n in ALL_NAMES}
    for d in days:
        wd = d.weekday()
        working_count = 0
        for n in ALL_NAMES:
            r = role_for_opcao3(n, d)
            if r == "Folga":
                rest_count[n] += 1
            else:
                work_count[n] += 1
                working_count += 1
        if working_count < NEEDS[wd]:
            problems.append((d, wd, working_count, NEEDS[wd]))
    print("Problemas (understaffing):", problems)
    for n in ALL_NAMES:
        print(f"  {n}: trabalhou {work_count[n]}, folgou {rest_count[n]} (em 49)")
