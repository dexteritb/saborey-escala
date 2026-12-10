import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import datetime

FONT = "Arial"
dias_pt = ["Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado", "Domingo"]

GL = ["Anne", "Nayane", "Edineia"]
PL = ["Rosane", "Andréia", "Noelene"]
ALL_NAMES = GL + ["Eduarda", "Roseli", "Diuly", "Maria", "Rosane", "Andréia", "Noelene",
                  "Juliana", "Mickaele", "Janiele", "Vânia"]

CAND4 = [2, 3, 4, 5]  # Wed, Thu, Fri, Sat
start_monday = datetime.date(2026, 12, 14)

def week_index(d):
    return (d - start_monday).days // 7

def _pratos_role(name, wd, w):
    """Pratos (Rosane, Andréia, Noelene, Juliana): segunda e domingo todo mundo
    trabalha (segunda = regra de reposição, só 1 da cozinha pode folgar, e
    quem folga nesse dia é sempre alguém de outra função; domingo = reforço).
    Nos outros 5 dias (terça + Qua-Sáb) cada um folga exatamente 2, girando
    por semana pra ninguém ficar preso ao mesmo padrão. A Juliana nunca folga
    nos 2 dias em que cobre pizza (folga da Diuly) — só folga nos outros 2."""
    if wd in (0, 6):
        return "Pratos"
    diuly_rest = {CAND4[(w + 1) % 4], CAND4[(w + 2) % 4]}
    d1, d2 = sorted(diuly_rest)
    d3, d4 = sorted(set(CAND4) - diuly_rest)

    if name == "Juliana":
        if wd in (d1, d2):
            return "Pizza (apoio)"
        if wd in (d3, d4):
            return "Folga"
        return "Pratos"  # Terça

    idx = PL.index(name)
    role = (idx + w) % 3
    if role == 0:
        rest_days = {1, d1}      # folga Terça + d1
    elif role == 1:
        rest_days = {1, d2}      # folga Terça + d2
    else:
        rest_days = {d3, d4}     # folga d3 + d4
    return "Folga" if wd in rest_days else "Pratos"

def role_for_opcao1(name, d):
    wd = d.weekday()
    w = week_index(d)

    # Group resting Mon+Tue, working Wed-Sun (garçonetes + Eduarda + Juliana)
    if name in GL:
        if wd in (0, 1):
            return "Folga"
        # complementary rest pairs for Roseli/Mickaele across Wed-Sat
        roseli_rest = {CAND4[w % 4], CAND4[(w + 1) % 4]}
        mickaele_rest = {CAND4[(w + 2) % 4], CAND4[(w + 3) % 4]}
        if wd in (2, 3, 4, 5):
            day_offset = CAND4.index(wd)
            apoio_idx = (w + day_offset) % 3
            apoio_person = GL[apoio_idx]
            if wd in roseli_rest and name == apoio_person:
                return "Suco (apoio)"
            if wd in mickaele_rest and name == apoio_person:
                return "Delivery (apoio)"
            return "Garçonete"
        return "Garçonete"  # Sunday

    if name == "Eduarda":
        return "Folga" if wd in (0, 1) else "Caixa"

    if name == "Roseli":
        if wd in (0, 1, 6):
            return "Suco"
        roseli_rest = {CAND4[w % 4], CAND4[(w + 1) % 4]}
        return "Folga" if wd in roseli_rest else "Suco"

    if name == "Mickaele":
        if wd in (0, 1, 6):
            return "Delivery"
        mickaele_rest = {CAND4[(w + 2) % 4], CAND4[(w + 3) % 4]}
        return "Folga" if wd in mickaele_rest else "Delivery"

    if name == "Diuly":
        if wd in (0, 1, 6):
            return "Pizza"
        diuly_rest = {CAND4[(w + 1) % 4], CAND4[(w + 2) % 4]}
        return "Folga" if wd in diuly_rest else "Pizza"

    if name == "Juliana":
        return _pratos_role(name, wd, w)

    if name == "Maria":
        if wd in (0, 1, 6):
            return "Caldo"
        maria_rest = {CAND4[w % 4], CAND4[(w + 1) % 4]}
        return "Folga" if wd in maria_rest else "Caldo"

    if name == "Janiele":
        # rests Mon+Tue (like garçonetes); works Wed-Sun; covers caldo on Maria's
        # rest days (within Wed-Sat) and chapa the rest of the time.
        if wd in (0, 1):
            return "Folga"
        if wd == 6:
            return "Chapa"
        maria_rest = {CAND4[w % 4], CAND4[(w + 1) % 4]}
        return "Caldo (apoio)" if wd in maria_rest else "Chapa"

    if name == "Vânia":
        # works Mon,Tue,Sun (mandatory, chapa always needed); on Wed-Sat covers
        # chapa exactly when Janiele is busy with caldo (Maria's rest days),
        # and rests the other two Wed-Sat days (Janiele alone covers chapa then).
        if wd in (0, 1, 6):
            return "Chapa"
        maria_rest = {CAND4[w % 4], CAND4[(w + 1) % 4]}
        return "Chapa" if wd in maria_rest else "Folga"

    if name in PL:
        return _pratos_role(name, wd, w)

    raise ValueError(name)

# ---- simulation / validation ----
NEEDS = {0: 7, 1: 7, 2: 10, 3: 10, 4: 10, 5: 10, 6: 14}
days = [start_monday + datetime.timedelta(days=i) for i in range(49)]
work_count = {n: 0 for n in ALL_NAMES}
rest_count = {n: 0 for n in ALL_NAMES}
problems = []
for d in days:
    wd = d.weekday()
    working = 0
    for n in ALL_NAMES:
        r = role_for_opcao1(n, d)
        if r == "Folga":
            rest_count[n] += 1
        else:
            work_count[n] += 1
            working += 1
    if working < NEEDS[wd]:
        problems.append((d, wd, working, NEEDS[wd]))

print("Problemas (understaffing):", problems)
print("Trabalho/semana (49 dias / 7):")
for n in ALL_NAMES:
    print(f"  {n}: trabalhou {work_count[n]} dias, folgou {rest_count[n]} dias (em 49)")
