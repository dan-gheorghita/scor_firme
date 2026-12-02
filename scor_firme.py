"""
Adaugă într-un fișier Excel (câte o foaie pe an: 2025, 2024, ...) trei foi noi:
Scor, Parametri, Calcule. Scorul de siguranță este scris ca formulă Excel.

Utilizare:
    pip install openpyxl
    python scor_firme.py date.xlsx            # creează date_scor.xlsx
    python scor_firme.py date.xlsx -o rez.xlsx
"""
import argparse
import re
import unicodedata
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L


def norm(s):
    s = unicodedata.normalize("NFKD", str(s or ""))
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s).strip().lower()


# Cum recunoaștem coloanele după antet (fără diacritice, litere mici)
MATCHERS = {
    "denumire": lambda x: x == "denumire",
    "cui": lambda x: x == "cui",
    "ac": lambda x: x.startswith("active circulante"),
    "chav": lambda x: x.startswith("cheltuieli in avans"),
    "imob": lambda x: x.startswith("active imobilizate"),
    "dat": lambda x: x == "datorii",
    "cap": lambda x: x.startswith("capitaluri"),
    "ca": lambda x: x.startswith("cifra de afaceri"),
    "profit": lambda x: "net(a)" in x and x.endswith("profit"),
    "pierd": lambda x: "net(a)" in x and x.endswith("pierdere"),
    "ang": lambda x: x.startswith("numar mediu de salariati"),
}


def find_cols(header, sheet_name):
    h = [norm(x) for x in header]
    cols = {}
    for key, pred in MATCHERS.items():
        for i, x in enumerate(h):
            if pred(x):
                cols[key] = i + 1
                break
        else:
            raise ValueError(f"Foaia '{sheet_name}': nu găsesc coloana '{key}'")
    return cols


def clean_cui(v):
    if v is None or str(v).strip() == "":
        return None
    if isinstance(v, float) and v.is_integer():
        return int(v)
    return v


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("-o", "--output")
    args = ap.parse_args()
    src = Path(args.input)
    out = Path(args.output) if args.output else src.with_name(src.stem + "_scor.xlsx")

    wb = load_workbook(src)

    # 1. Foile de an
    sheets = {}
    for ws in wb.worksheets:
        if re.fullmatch(r"\d{4}", ws.title.strip()):
            header = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
            sheets[int(ws.title.strip())] = {
                "ws": ws,
                "title": ws.title,
                "cols": find_cols(header, ws.title),
                "last": max(ws.max_row, 2),
            }
    if not sheets:
        raise SystemExit("Nu am găsit foi cu nume de an (ex. 2025).")
    years = sorted(sheets, reverse=True)  # cel mai recent primul
    n = len(years)
    print("Ani găsiți:", years)

    # 2. Lista firmelor (nume luat din cel mai recent an în care apare)
    firms = {}
    text_cui = 0
    for y in years:
        info = sheets[y]
        ci, di = info["cols"]["cui"], info["cols"]["denumire"]
        for row in info["ws"].iter_rows(min_row=2, values_only=True):
            if len(row) < max(ci, di):
                continue
            cui = clean_cui(row[ci - 1])
            if cui is None:
                continue
            if isinstance(cui, str):
                text_cui += 1
            if cui not in firms:
                firms[cui] = row[di - 1]
    print(f"Firme unice: {len(firms)}")
    if text_cui:
        print(f"ATENȚIE: {text_cui} CUI sunt text, nu număr. Dacă apar și ca număr "
              "în alte foi, potrivirea eșuează. Convertește-le în număr.")

    # 3. Recreăm foile de ieșire
    for nm in ("Scor", "Parametri", "Calcule"):
        if nm in wb.sheetnames:
            del wb[nm]
    sc = wb.create_sheet("Scor")
    pr = wb.create_sheet("Parametri")
    ca_ws = wb.create_sheet("Calcule")

    bold = Font(bold=True)

    # 4. Foaia Parametri (editabilă)
    pr.append(["Indicator", "0 puncte la", "100 puncte la", "Pondere"])
    params = [
        ("Marja netă (pe toți anii)", -0.06, 0.03, 0.25),
        ("Capitaluri / total active", 0.05, 0.40, 0.25),
        ("Lichiditate curentă", 0.5, 1.5, 0.15),
        ("Tendința angajaților / an", -0.08, 0.03, 0.20),
        ("Tendința cifrei de afaceri / an", -0.08, 0.05, 0.15),
    ]
    for p in params:
        pr.append(list(p))
    pr["A8"] = "Limite interpretare (scor minim)"
    pr["A8"].font = bold
    pr["A9"], pr["B9"] = "Confortabilă", 70
    pr["A10"], pr["B10"] = "Atenție", 50
    pr["A11"], pr["B11"] = "Risc ridicat", 30
    for c in pr[1]:
        c.font = bold
    pr.column_dimensions["A"].width = 36
    for col in "BCD":
        pr.column_dimensions[col].width = 16
    P = {"marja": 2, "cap": 3, "lich": 4, "ang": 5, "ca": 6}  # rândurile din Parametri

    def clamp(x, p):
        return (f"MAX(0,MIN(1,({x}-Parametri!$B${p})/"
                f"(Parametri!$C${p}-Parametri!$B${p})))")

    # 5. Structura foii Calcule
    blocks = ["ROW", "AN", "TA", "CAP", "AC", "DAT", "NET", "CA", "ANG"]
    bstart = {b: 2 + i * n for i, b in enumerate(blocks)}
    summ = ["AnRec", "AnVech", "Ani", "NrAni", "IRec", "IVech", "CapAct", "Lich",
            "Marja", "TAng", "TCA", "S_marja", "S_cap", "S_lich", "S_ang", "S_ca",
            "Final"]
    scol = {nm: 2 + len(blocks) * n + i for i, nm in enumerate(summ)}

    hdr = ["CUI"]
    for b in blocks:
        hdr += [f"{b} {y}" for y in years]
    hdr += summ
    ca_ws.append(hdr)
    for c in ca_ws[1]:
        c.font = bold

    def rng(b, r):
        return f"${L(bstart[b])}{r}:${L(bstart[b] + n - 1)}{r}"

    def cell(nm, r):
        return f"{L(scol[nm])}{r}"

    # 6. Foaia Scor: antet
    sc.append(["Denumire firmă", "CUI", "Scor siguranță (0-100)", "Ani cu date",
               "Interpretare"])
    for c in sc[1]:
        c.font = bold
        c.alignment = Alignment(wrap_text=True, vertical="center")

    # 7. Rândurile
    for r, (cui, name) in enumerate(firms.items(), start=2):
        sc.cell(r, 1, name)
        sc.cell(r, 2, cui)
        sc.cell(r, 3, f"=Calcule!{cell('Final', r)}").number_format = "0.0"
        sc.cell(r, 4, f"=Calcule!{cell('NrAni', r)}")
        sc.cell(r, 5, (f'=IF(C{r}="","Fără date financiare",'
                       f'IF(C{r}>=Parametri!$B$9,"Confortabilă",'
                       f'IF(C{r}>=Parametri!$B$10,"Atenție",'
                       f'IF(C{r}>=Parametri!$B$11,"Risc ridicat",'
                       f'"Dificultate serioasă"))))'))

        ca_ws.cell(r, 1, f"=Scor!B{r}")

        # blocuri per an
        for k, y in enumerate(years):
            info = sheets[y]
            t, last, c = info["title"], info["last"], info["cols"]

            def rg(key):
                return f"'{t}'!${L(c[key])}$2:${L(c[key])}${last}"

            row = f"{L(bstart['ROW'] + k)}{r}"
            an = f"{L(bstart['AN'] + k)}{r}"

            f = {
                "ROW": f'=IFERROR(MATCH($A{r},{rg("cui")},0),"")',
                "AN": (f'=IF(ISNUMBER({row}),IF(ISNUMBER(INDEX({rg("cap")},{row})),'
                       f'{y},""),"")'),
                "TA": (f'=IF({an}="","",N(INDEX({rg("ac")},{row}))'
                       f'+N(INDEX({rg("chav")},{row}))+N(INDEX({rg("imob")},{row})))'),
                "CAP": f'=IF({an}="","",N(INDEX({rg("cap")},{row})))',
                "AC": f'=IF({an}="","",N(INDEX({rg("ac")},{row})))',
                "DAT": f'=IF({an}="","",N(INDEX({rg("dat")},{row})))',
                "NET": (f'=IF({an}="","",N(INDEX({rg("profit")},{row}))'
                        f'-N(INDEX({rg("pierd")},{row})))'),
                "CA": f'=IF({an}="","",N(INDEX({rg("ca")},{row})))',
                "ANG": f'=IF({an}="","",N(INDEX({rg("ang")},{row})))',
            }
            for b in blocks:
                ca_ws.cell(r, bstart[b] + k, f[b])

        AN = rng("AN", r)
        ar, av, ani = cell("AnRec", r), cell("AnVech", r), cell("Ani", r)
        ir, iv = cell("IRec", r), cell("IVech", r)

        def idx(b, which):
            return f"INDEX({rng(b, r)},{which})"

        S = {
            "AnRec": f'=IF(COUNT({AN})=0,"",MAX({AN}))',
            "AnVech": f'=IF({ar}="","",MIN({AN}))',
            "Ani": f'=IF({ar}="","",{ar}-{av})',
            "NrAni": f"=COUNT({AN})",
            "IRec": f'=IF({ar}="","",MATCH({ar},{AN},0))',
            "IVech": f'=IF({ar}="","",MATCH({av},{AN},0))',
            "CapAct": (f'=IF({ar}="","",IF({idx("TA", ir)}>0,'
                       f'{idx("CAP", ir)}/{idx("TA", ir)},""))'),
            "Lich": (f'=IF({ar}="","",IF({idx("DAT", ir)}>0,'
                     f'{idx("AC", ir)}/{idx("DAT", ir)},"fără datorii"))'),
            "Marja": (f'=IF({ar}="","",IF(SUM({rng("CA", r)})>0,'
                      f'SUM({rng("NET", r)})/SUM({rng("CA", r)}),""))'),
            "TAng": (f'=IF({ani}="","",IF({ani}=0,"",IF({idx("ANG", iv)}>0,'
                     f'({idx("ANG", ir)}/{idx("ANG", iv)})^(1/{ani})-1,"")))'),
            "TCA": (f'=IF({ani}="","",IF({ani}=0,"",IF({idx("CA", iv)}>0,'
                    f'({idx("CA", ir)}/{idx("CA", iv)})^(1/{ani})-1,"")))'),
        }
        m, cp, lc, tg, tc = (cell(x, r) for x in
                             ("Marja", "CapAct", "Lich", "TAng", "TCA"))
        S["S_marja"] = f'=IF(ISNUMBER({m}),{clamp(m, P["marja"])},"")'
        S["S_cap"] = f'=IF(ISNUMBER({cp}),{clamp(cp, P["cap"])},"")'
        S["S_lich"] = (f'=IF(ISNUMBER({lc}),{clamp(lc, P["lich"])},'
                       f'IF({lc}="fără datorii",1,""))')
        S["S_ang"] = f'=IF(ISNUMBER({tg}),{clamp(tg, P["ang"])},"")'
        S["S_ca"] = f'=IF(ISNUMBER({tc}),{clamp(tc, P["ca"])},"")'

        pairs = [(cell(s, r), P[p]) for s, p in
                 (("S_marja", "marja"), ("S_cap", "cap"), ("S_lich", "lich"),
                  ("S_ang", "ang"), ("S_ca", "ca"))]
        num = "+".join(f"N({s})*Parametri!$D${p}" for s, p in pairs)
        den = "+".join(f"ISNUMBER({s})*Parametri!$D${p}" for s, p in pairs)
        S["Final"] = f'=IF(({den})=0,"",100*({num})/({den}))'

        for nm in summ:
            ca_ws.cell(r, scol[nm], S[nm])

    # 8. Aspect
    last_row = len(firms) + 1
    sc.freeze_panes = "A2"
    ca_ws.freeze_panes = "B2"
    sc.column_dimensions["A"].width = 45
    sc.column_dimensions["B"].width = 14
    sc.column_dimensions["C"].width = 18
    sc.column_dimensions["D"].width = 12
    sc.column_dimensions["E"].width = 22
    sc.auto_filter.ref = f"A1:E{last_row}"

    green = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    yellow = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
    red = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    rng_c = f"C2:C{last_row}"
    sc.conditional_formatting.add(rng_c, CellIsRule(
        operator="greaterThanOrEqual", formula=["Parametri!$B$9"], fill=green,
        stopIfTrue=True))
    sc.conditional_formatting.add(rng_c, CellIsRule(
        operator="greaterThanOrEqual", formula=["Parametri!$B$10"], fill=yellow,
        stopIfTrue=True))
    sc.conditional_formatting.add(rng_c, CellIsRule(
        operator="lessThan", formula=["Parametri!$B$10"], fill=red))

    wb.calculation.fullCalcOnLoad = True
    wb.active = wb.sheetnames.index("Scor")
    wb.save(out)
    print("Salvat:", out)


if __name__ == "__main__":
    main()