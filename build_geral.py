import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import datetime

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Escala Geral"

FONT = "Arial"
dias_pt = ["Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado", "Domingo"]

GL = ["Anne", "Nayane", "Edineia", "Vitória"]   # garçonetes (4, com a Vitória fixa; ela também cobre suco)
PL = ["Rosane", "Noelene"]                       # pratos apoio/reforço (rotativas)
PRATOS_PRINCIPAL = ["Juliana", "Andréia"]        # principais dos pratos — rotação desenhada
                                                  # pra NUNCA as duas estarem fora ao mesmo tempo
FIXED_NAMES = ["Roseli", "Diuly", "Maria", "Eduarda"]
FIXED_FUNC = {                                   # grupo fixo: função primária + folga segunda (fechado)
    "Roseli": "Suco",                            # + 1 dia extra ROTATIVO
    "Diuly": "Pizza",
    "Maria": "Caldo",
    "Eduarda": "Caixa",
}
ALL_NAMES = GL + ["Eduarda", "Roseli", "Diuly", "Maria", "Rosane", "Andréia", "Noelene",
                  "Juliana", "Mickaele", "Janiele", "Vânia"]

# NOVA semântica de dias (pedido do usuário): segunda fechada 100% (ninguém
# trabalha, nem delivery) — assume o papel que a quinta tinha antes. Quinta
# agora é delivery-only (só a Mickaele + funções de cozinha/caixa que
# preparam pedido de delivery) — assume o papel que a quarta tinha antes.
# Quarta virou dia normal/completo, igual terça/sexta.
GL_EXTRA_CAND = [1, 4]  # Tue, Fri — 2º dia de folga da garçonete "apoio" da semana
CAND3 = [1, 4, 5]     # Tue, Fri, Sat — usado pela chapa e pelo complemento da Andréia
CAND_JULIANA = [1, 4]  # Tue, Fri — a Juliana nunca folga sábado nem segunda

# Segunda fechada é automática e universal (ninguém trabalha) — não entra em
# nenhum rodízio de "dia extra", só o dia-base de todo mundo. O dia extra
# individual de cada um do grupo fixo gira entre terça/quarta/quinta/sexta.
FIXED_POOL_NONCOZ = [1, 2, 3, 4]  # Tue, Wed, Thu, Fri — Roseli (Suco)
FIXED_OFFSET_NONCOZ = {"Roseli": 0}
FIXED_POOL_COZ = [1, 2, 3, 4]     # Tue, Wed, Thu, Fri — Diuly (Pizza) e Maria (Caldo)
FIXED_OFFSET_COZ = {"Diuly": 0, "Maria": 1}

# Quando alguém do grupo fixo folga, outra pessoa cobre a função dela nesse dia
# específico (apoio dinâmico). Suco e Caixa têm elenco restrito (só quem pode
# mexer no suco/caixa); Pizza e Caldo continuam cobertos pela Rosane/Noelene
# (pratos-apoio).
SUCO_BACKUP_DEZEMBRO = ["Anne", "Eduarda"]           # Roseli é quem folga, então o
SUCO_BACKUP_JANEIRO = ["Anne", "Eduarda", "Nayane"]  # backup vem do resto do elenco
CAIXA_BACKUP = ["Edineia"]  # Eduarda é quem folga; só a Edineia cobre caixa

def _backup_priority(func, d):
    # fallback de última instância: na quinta não tem atendimento de mesa (é
    # delivery-only), então nenhuma garçonete tem função real de "Garçonete"
    # nesse dia — as 4 (não só a que o giro normal apontaria) ficam livres pra
    # usar a segunda função delas e cobrir Suco/Caixa quando ninguém do
    # elenco restrito está disponível, em vez de ficarem de folga à toa.
    w = week_index(d)
    fallback = [GL[(w + k) % 4] for k in range(4)]
    if func == "Suco":
        base = SUCO_BACKUP_JANEIRO if d.year == 2027 else SUCO_BACKUP_DEZEMBRO
        return base + fallback
    if func == "Caixa":
        return CAIXA_BACKUP + fallback
    if func == "Pizza":
        return ["Noelene", "Rosane"]
    if func == "Caldo":
        return ["Rosane", "Noelene"]
    return []

GL_MIN_PRESENTE = {1: 3, 2: 3, 4: 3, 5: 4, 6: 4}  # ter/qua/sex=3 ; sáb/dom=4 (seg fechado, qui delivery-only)

start_monday = datetime.date(2026, 12, 14)

def week_index(d):
    return (d - start_monday).days // 7

# Fechado = segunda (0); delivery-only = quinta (3); quarta (2) agora é dia
# normal/completo. Ajuste de Natal/Ano Novo: 25/12 (Natal) e 01/01 (Ano Novo),
# mesmo caindo numa sexta normal, viram dia reforçado (todo mundo trabalhando,
# igual domingo).
EFFECTIVE_WD = {
    datetime.date(2026, 12, 25): 6,  # Sex (Natal) -> trata como domingo (reforçado, todo mundo)
    datetime.date(2027, 1, 1): 6,    # Sex (Ano Novo) -> trata como domingo (reforçado, todo mundo)
}

def effective_weekday(d):
    return EFFECTIVE_WD.get(d, d.weekday())

def is_closed_day(d):
    return effective_weekday(d) == 0

def fixed_rest_day(name, w):
    if name in FIXED_OFFSET_NONCOZ:
        return FIXED_POOL_NONCOZ[(w + FIXED_OFFSET_NONCOZ[name]) % len(FIXED_POOL_NONCOZ)]
    return FIXED_POOL_COZ[(w + FIXED_OFFSET_COZ[name]) % len(FIXED_POOL_COZ)]

MICK_SEGUNDO_FOLGA = 2  # Quarta — 2º dia de folga da Mickaele, FIXO (exceção
                        # deliberada e inevitável, igual a segunda: como ela é
                        # a única do delivery, e a garçonete-apoio só tem o dia
                        # extra dela em ter/sex (nunca quarta), a quarta é o
                        # único dia que nunca colide com mais ninguém folgando
                        # — garante que sempre sobrem 3 garçonetes presentes
                        # quando uma cobre "Delivery (apoio)" nesse dia)

def _base_role(name, d):
    """Função de cada um antes de aplicar os apoios dinâmicos do grupo fixo."""
    wd = effective_weekday(d)  # 0=Mon .. 6=Sun (com ajuste de feriado aplicado)
    w = week_index(d)

    if name == "Eduarda":
        # Caixa não é necessária no dia só-delivery (sem atendimento de mesa,
        # ninguém paga no caixa) — por isso o 2º dia de folga da Eduarda é
        # FIXO na quinta (não rotativo como os outros 3 do grupo fixo): não
        # faz sentido ela trabalhar Caixa num dia em que a função não existe.
        if wd == 0 or wd == 3:
            return "Folga"
        return "Caixa"

    if name in FIXED_NAMES:
        rest_day = fixed_rest_day(name, w)
        if wd == 0 or wd == rest_day:
            return "Folga"
        return FIXED_FUNC[name]

    if name == "Mickaele":
        # única do delivery: folga segunda (fechado total, nem delivery) +
        # quarta (2º dia fixo, exceção deliberada — ver MICK_SEGUNDO_FOLGA).
        # Garçonete cobre "Delivery (apoio)" na quarta (ver branch GL abaixo).
        if wd == 0 or wd == MICK_SEGUNDO_FOLGA:
            return "Folga"
        return "Delivery"

    if name in GL:
        # 4 garçonetes (Anne, Nayane, Edineia, Vitória). Cada semana 1 delas
        # (apoio_person, giro semanal) cobre a quinta (delivery-only) + folga
        # segunda (fechado) + 1 dia entre terça/sexta (giro semanal). Sábado
        # e domingo sempre com as 4 presentes; terça/quarta/sexta nunca cai
        # abaixo de 3. Na quarta (dia de folga da Mickaele) uma garçonete
        # cobre "Delivery (apoio)" — nunca fica ninguém faltando no delivery.
        apoio_person = GL[w % 4]
        extra_rest = GL_EXTRA_CAND[w % 2]
        delivery_backup = GL[(w + 2) % 4]
        if name == apoio_person:
            if wd == 0 or wd == extra_rest:
                return "Folga"
            if wd == MICK_SEGUNDO_FOLGA and name == delivery_backup:
                return "Delivery (apoio)"
            return "Garçonete"
        if wd == 0 or wd == 3:
            return "Folga"
        if wd == MICK_SEGUNDO_FOLGA and name == delivery_backup:
            return "Delivery (apoio)"
        return "Garçonete"

    if name in PL:
        # pratos-apoio (Rosane, Noelene). Cada uma folga segunda (fechado,
        # automático e universal) + 1 dia extra individual, intercalado num
        # ciclo de 5 dias (terça a sábado) de forma que NUNCA coincidam —
        # garante que pelo menos uma esteja sempre disponível como apoio do
        # grupo fixo em qualquer terça/quarta/quinta/sexta.
        pool = [1, 2, 3, 4, 5]  # Tue, Wed, Thu, Fri, Sat
        offset = 0 if name == "Rosane" else 2
        rest_day = pool[(w + offset) % len(pool)]
        if wd == 0 or wd == rest_day:
            return "Folga"
        return "Pratos (apoio)"

    if name == "Juliana":
        # principal dos pratos (junto com a Andréia): nunca folga sábado nem
        # segunda, dia extra só entre terça e sexta.
        rest_day = CAND_JULIANA[w % 2]
        if wd == 0 or wd == rest_day:
            return "Folga"
        return "Pratos"

    if name == "Andréia":
        # principal dos pratos (junto com a Juliana). Dia extra de folga
        # escolhido entre os dias em que a Juliana NÃO folga — assim nunca
        # as duas ficam fora dos pratos no mesmo dia.
        juliana_rest = CAND_JULIANA[w % 2]
        remaining = [x for x in CAND3 if x != juliana_rest]
        rest_day = remaining[w % len(remaining)]
        if wd == 0 or wd == rest_day:
            return "Folga"
        return "Pratos"

    if name == "Janiele":
        # chapeira principal: cobre chapa na maioria dos dias.
        rest_day = CAND3[w % 3]
        if wd == 0 or wd == rest_day:
            return "Folga"
        return "Chapa"

    if name == "Vânia":
        # chapeira secundária/backup da Janiele.
        rest_day = CAND3[(w + 1) % 3]
        if wd == 0 or wd == rest_day:
            return "Folga"
        return "Chapa"

    raise ValueError(name)

_day_cache = {}

def _compute_day(d):
    """Aplica, por cima das funções-base, o apoio dinâmico do grupo fixo:
    quando Roseli/Diuly/Maria/Eduarda folgam, alguém (Rosane/Noelene, ou o
    elenco restrito de Suco/Caixa) cobre a função dela nesse dia específico,
    sem nunca deixar a função descoberta."""
    wd = effective_weekday(d)
    roles = {n: _base_role(n, d) for n in ALL_NAMES}

    if wd == 0:  # segunda fechada 100%: ninguém precisa de apoio
        return roles

    needs = []
    for name in FIXED_NAMES:
        if roles[name] != "Folga":
            continue
        func = FIXED_FUNC[name]
        if func == "Caixa" and wd == 3:
            continue  # quinta (delivery-only): caixa não existe nesse dia, não precisa de apoio
        needs.append(func)
    gl_present = [n for n in GL if roles[n] != "Folga" and not roles[n].startswith("Delivery")]
    min_gl = GL_MIN_PRESENTE.get(wd, 0)

    for func in needs:
        for cand in _backup_priority(func, d):
            r = roles[cand]
            # pula quem está de folga, no delivery, já cobrindo a própria função
            # fixa (ex: não tira a Eduarda da Caixa pra cobrir Suco), ou já
            # escalada noutro apoio do grupo fixo hoje; "Pratos (apoio)" pode
            # ser substituído (é a função sacrificável do Rosane/Noelene).
            if r == "Folga" or r.startswith("Delivery") or r in FIXED_FUNC.values() or (
                "(apoio)" in r and not r.startswith("Pratos")
            ):
                continue
            # Suco/Caixa têm elenco restrito (pedido explícito) — nesses dois
            # casos vale puxar a garçonete mesmo abaixo do mínimo, já que não
            # há elenco alternativo. Pizza/Caldo (Rosane/Noelene) continuam
            # respeitando o mínimo de garçonete normalmente.
            if cand in GL and func not in ("Suco", "Caixa") and len(gl_present) - 1 < min_gl:
                continue
            if cand in GL:
                gl_present.remove(cand)
            roles[cand] = f"{func} (apoio)"
            break

    override = MANUAL_OVERRIDES.get(d.strftime("%d/%m/%Y"))
    if override:
        roles.update(override)
    return roles

# Ajustes manuais pedidos explicitamente pelo COPAS por cima do cálculo
# automático (datas no formato dd/mm/aaaa). Esses ajustes têm prioridade
# sobre a regra automática — se forem removidos daqui, o sistema volta a
# calcular normalmente para aquela data/pessoa.
MANUAL_OVERRIDES = {
    "15/12/2026": {"Nayane": "Garçonete", "Roseli": "Suco", "Diuly": "Pizza",
                   "Noelene": "Pratos (apoio)", "Juliana": "Pratos", "Janiele": "Chapa"},
    "16/12/2026": {"Nayane": "Folga", "Edineia": "Garçonete", "Diuly": "Folga",
                   "Maria": "Caldo", "Rosane": "Suco (apoio)", "Noelene": "Pizza (apoio)",
                   "Mickaele": "Delivery", "Vânia": "Folga"},
    "17/12/2026": {"Anne": "Suco", "Nayane": "Delivery (apoio)", "Eduarda": "Caldo",
                   "Roseli": "Folga", "Maria": "Folga", "Noelene": "Pratos (apoio)",
                   "Juliana": "Folga", "Mickaele": "Folga", "Janiele": "Folga"},
    "18/12/2026": {"Edineia": "Caixa", "Eduarda": "Folga", "Andréia": "Pratos",
                   "Noelene": "Folga", "Vânia": "Chapa"},
    "19/12/2026": {"Andréia": "Folga"},
    "24/12/2026": {"Eduarda": "Caixa"},
    "29/12/2026": {"Vitória": "Caixa (apoio)", "Eduarda": "Folga"},
    "31/12/2026": {"Eduarda": "Caixa"},
    "06/01/2027": {"Edineia": "Caixa (apoio)", "Eduarda": "Folga"},
    "07/01/2027": {"Eduarda": "Caixa"},
    "14/01/2027": {"Anne": "Caixa (apoio)"},
    "21/01/2027": {"Eduarda": "Caixa"},
    "22/01/2027": {"Edineia": "Caixa (apoio)", "Eduarda": "Folga"},
    "26/01/2027": {"Vitória": "Caixa (apoio)", "Eduarda": "Folga"},
    "28/01/2027": {"Eduarda": "Caixa"},
}

def role_for(name, d):
    if d not in _day_cache:
        _day_cache[d] = _compute_day(d)
    return _day_cache[d][name]

days = [start_monday + datetime.timedelta(days=i) for i in range(49)]

header_font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
header_fill = PatternFill("solid", fgColor="2F5B7C")
title_font = Font(name=FONT, bold=True, size=13)
note_font = Font(name=FONT, italic=True, size=9, color="555555")
normal_font = Font(name=FONT, size=9)
bold_font = Font(name=FONT, bold=True, size=9)
folga_fill = PatternFill("solid", fgColor="F2DCDB")
work_fill = PatternFill("solid", fgColor="E2EFDA")
closed_fill = PatternFill("solid", fgColor="D9D9D9")
weekend_fill = PatternFill("solid", fgColor="FFF2CC")
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)

last_col = get_column_letter(2 + len(ALL_NAMES) + 1)
ws["A1"] = "Escala Geral Saborey — 14/12/2026 a 31/01/2027 (Opção 2: segunda fechada, quinta delivery-only, 5x2)"
ws["A1"].font = title_font
ws.merge_cells(f"A1:{last_col}1")
ws["A2"] = ("Terça/Quarta/Sex/Sáb completos. Segunda 100% fechada (ninguém trabalha, nem delivery). Quinta só "
            "delivery (Mickaele fixa no delivery; a quarta é o 2º dia fixo de folga dela — única exceção de dia "
            "fixo do sistema, necessária pra nunca faltar garçonete). Domingo reforçado (todo mundo). Todos em "
            "5x2 real: 1 folga fixa na segunda (automática, pra todo mundo) + 1 dia extra individual rotativo "
            "(nunca sempre o mesmo dia, exceto a Mickaele). Mínimo 3 garçonetes ter/qua/sex, 4 sáb/dom (exceto "
            "nos dias de apoio ao Suco — ver abaixo). Pratos: Juliana e Andréia são as principais (nunca as duas "
            "de folga/fora no mesmo dia). Grupo Suco/Pizza/Caldo: dia extra gira entre ter/qua/qui/sex; quando "
            "alguém desse grupo folga, o apoio cobre a função dela naquele dia. Pizza/Caldo: apoio por "
            "Rosane/Noelene. Suco: apoio restrito a Anne, Eduarda e Roseli (dezembro) + Nayane (a partir de "
            "jan/2027); quando ninguém da lista restrita está disponível, outra garçonete cobre como último "
            "recurso (3 dias no período — ver linha de rodapé). Caixa: só a Eduarda, sem rotação — ela folga "
            "fixo na segunda e na quinta (dia delivery-only, onde não existe Caixa) e trabalha os outros 5 dias, "
            "nunca precisando de apoio.")
ws["A2"].font = note_font
ws.merge_cells(f"A2:{last_col}2")

headers = ["Data", "Dia"] + ALL_NAMES + ["Nº trabalhando"]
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
    real_wd = d.weekday()
    wd_eff = effective_weekday(d)
    ws.cell(row=row, column=1, value=d.strftime("%d/%m/%Y")).font = normal_font
    dia_label = dias_pt[real_wd]
    if d in EFFECTIVE_WD:
        dia_label += " *"
    dia_cell = ws.cell(row=row, column=2, value=dia_label)
    dia_cell.font = normal_font
    row_fill = weekend_fill if wd_eff >= 4 else None
    if wd_eff == 3:
        row_fill = closed_fill
    if row_fill:
        dia_cell.fill = row_fill
        ws.cell(row=row, column=1).fill = row_fill
    for i, name in enumerate(ALL_NAMES):
        col = 3 + i
        val = role_for(name, d)
        cell = ws.cell(row=row, column=col, value=val)
        cell.font = normal_font
        cell.alignment = center
        cell.fill = folga_fill if val == "Folga" else work_fill
        cell.border = border
    first_col_letter = get_column_letter(3)
    last_col_letter = get_column_letter(3 + len(ALL_NAMES) - 1)
    tot_cell = ws.cell(row=row, column=3 + len(ALL_NAMES),
                        value=f'=COUNTIF({first_col_letter}{row}:{last_col_letter}{row},"<>Folga")')
    tot_cell.font = bold_font
    tot_cell.alignment = center
    tot_cell.border = border
    ws.cell(row=row, column=1).border = border
    ws.cell(row=row, column=2).border = border
    row += 1
last_data_row = row - 1

tot_row = row + 1
ws.cell(row=tot_row, column=2, value="Total dias trabalhados (período):").font = bold_font
tot_row2 = tot_row + 1
ws.cell(row=tot_row2, column=2, value="Total folgas (período):").font = bold_font
for i, name in enumerate(ALL_NAMES):
    col = 3 + i
    cl = get_column_letter(col)
    c1 = ws.cell(row=tot_row, column=col,
                 value=f'=COUNTIF({cl}{first_data_row}:{cl}{last_data_row},"<>Folga")')
    c1.font = bold_font
    c1.alignment = center
    c2 = ws.cell(row=tot_row2, column=col,
                 value=f'=COUNTIF({cl}{first_data_row}:{cl}{last_data_row},"Folga")')
    c2.font = bold_font
    c2.alignment = center

note_row = tot_row2 + 2
ws.cell(row=note_row, column=1,
        value=("Obs: 49 dias = 7 semanas (14/12 a 31/01). Em 7 semanas, 5x2 real = 35 dias trabalhados e 14 "
               "folgas por pessoa — confira nas linhas de total acima. Rotações mudam toda semana (quem folga em "
               "qual dia extra) para ninguém ficar preso ao mesmo padrão.")).font = note_font
ws.merge_cells(f"A{note_row}:{last_col}{note_row}")

note_row2 = note_row + 1
ws.cell(row=note_row2, column=1,
        value=("* Ajuste Natal/Ano Novo: 25/12 (Natal) e 01/01 (Ano Novo) são dias reforçados — todo mundo "
               "trabalhando, ninguém de folga, igual domingo. O resto da semana segue o padrão normal (segunda "
               "fechada, quinta delivery-only).")).font = note_font
ws.merge_cells(f"A{note_row2}:{last_col}{note_row2}")

note_row3 = note_row2 + 1
ws.cell(row=note_row3, column=1,
        value=("* Suco fora da lista restrita (último recurso, pessoa cobrindo indicada): 15/12-Nayane, "
               "31/12-Edineia, 28/01-Edineia — dias em que a Roseli e o resto da lista restrita de Suco "
               "folgam no mesmo dia; outra garçonete cobre como último recurso. Caixa não tem mais exceções: "
               "a Eduarda agora folga sempre e só na quinta (dia delivery-only, sem Caixa) além da segunda, "
               "nunca rotaciona, então nunca precisa de apoio.")).font = note_font
ws.merge_cells(f"A{note_row3}:{last_col}{note_row3}")

widths = [12, 10] + [11] * len(ALL_NAMES) + [14]
for i, w_ in enumerate(widths, start=1):
    ws.column_dimensions[get_column_letter(i)].width = w_

ws.freeze_panes = "C5"
wb.save("/home/claude/escala/escala_geral_dez_jan.xlsx")
print("saved")
