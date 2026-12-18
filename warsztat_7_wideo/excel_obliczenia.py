"""Ćwiczenie „Metryki dla materiałów multimedialnych” – sama część liczbowa (polecenia 1 i 2).

Uruchomienie:  python3 excel_obliczenia.py
Zapisuje Metryki_wideo_obliczenia.xlsx: zakładki „Zadanie 1”, „Zadanie 2” i „Zadanie 3”, liczby liczone formułami.
"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

KAT = Path(__file__).resolve().parent
XLSX = KAT / "Metryki_wideo_obliczenia.xlsx"

NAGLOWEK = PatternFill("solid", fgColor="D9E2F3")
WPISZ = PatternFill("solid", fgColor="FFF2CC")
LIDER_TLO = PatternFill("solid", fgColor="C6EFCE")
LIDER_FONT = Font(bold=True, color="006100")
CIENKA = Side(style="thin", color="000000")
RAMKA = Border(left=CIENKA, right=CIENKA, top=CIENKA, bottom=CIENKA)
PROC = "0.00%"
LICZBA = "#,##0"

# Materiał, długość (s), starty, odtw. ≥3 s, ≥50%, ≥95%, średni czas (s), interakcje, udostępnienia
DANE = [
    ("Video 1", 90, 15000, 12000, 7500, 3000, 35, 450, 120),
    ("Video 2", 100, 18500, 14800, 9250, 3700, 40, 550, 180),
    ("Video 3", 75, 22000, 17600, 11000, 4400, 45, 650, 240),
    ("Tutorial 1", 240, 8500, 7000, 4800, 2800, 120, 780, 350),
    ("Tutorial 2", 280, 9200, 7600, 5520, 3200, 135, 850, 420),
    ("Tutorial 3", 300, 10000, 8200, 6000, 3500, 150, 920, 490),
    ("Reels 1", 30, 30000, 27000, 15000, 6000, 15, 1400, 580),
    ("Reels 2", 40, 35000, 31500, 17500, 7000, 18, 1600, 680),
    ("Reels 3", 40, 40000, 36000, 20000, 8000, 20, 1800, 780),
]
SERIE = ["Video", "Tutorial", "Reels"]


def ramka(ws, r0, r1, c0, c1):
    for r in range(r0, r1 + 1):
        for c in range(c0, c1 + 1):
            ws.cell(row=r, column=c).border = RAMKA
    for c in range(c0, c1 + 1):
        k = ws.cell(row=r0, column=c)
        k.font = Font(bold=True)
        k.fill = NAGLOWEK
        k.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")


def wyroznij_max(ws, kol, w0, w1):
    ws.conditional_formatting.add(f"{kol}{w0}:{kol}{w1}",
                                  FormulaRule(formula=[f"{kol}{w0}=MAX(${kol}${w0}:${kol}${w1})"], fill=LIDER_TLO, font=LIDER_FONT))


wb = Workbook()

# ================================================================ Zadanie 1
ws = wb.active
ws.title = "Zadanie 1"
ws["A1"] = "Zadanie 1. Wskaźniki dla każdego materiału"
ws["A1"].font = Font(bold=True, size=14)
ws["A2"] = "Imiona i nazwiska:"
ws["A2"].font = Font(bold=True)
ws.merge_cells("B2:G2")
ws["B2"].fill = WPISZ

NAGL = ["Materiał", "Seria", "Długość (s)", "Starty", "Odtworzenia ≥3 s", "Odtworzenia ≥50%", "Odtworzenia ≥95%",
        "Średni czas (s)", "Interakcje", "Udostępnienia",
        "Osiągnięcie 95% długości", "ER względem startów", "Udostępnienia względem startów", "Średni procent obejrzenia"]
R0 = 4
for c, n in enumerate(NAGL, 1):
    ws.cell(row=R0, column=c, value=n)
ws.row_dimensions[R0].height = 46
for i, w in enumerate(DANE):
    r = R0 + 1 + i
    ws.cell(row=r, column=1, value=w[0])
    ws.cell(row=r, column=2, value=f'=LEFT(A{r},FIND(" ",A{r})-1)')
    for c, v in enumerate(w[1:], 3):
        ws.cell(row=r, column=c, value=v).number_format = LICZBA
    for c, f in ((11, f"=ROUND(G{r}/D{r},4)"), (12, f"=ROUND(I{r}/D{r},4)"),
                 (13, f"=ROUND(J{r}/D{r},4)"), (14, f"=ROUND(H{r}/C{r},4)")):
        ws.cell(row=r, column=c, value=f).number_format = PROC
R1 = R0 + len(DANE)
ramka(ws, R0, R1, 1, 14)
for kol in "DKLMN":
    wyroznij_max(ws, kol, R0 + 1, R1)
for c, szer in zip("ABCDEFGHIJKLMN", (18, 10, 10, 9, 13, 13, 13, 9, 11, 14, 13, 12, 14, 13)):
    ws.column_dimensions[c].width = szer
ws.freeze_panes = ws.cell(row=R0 + 1, column=2)

# liderzy
r = R1 + 2
ws.cell(row=r, column=1, value="Liderzy metryk").font = Font(bold=True, size=12)
r += 1
rl0 = r
for c, n in ((1, "Metryka"), (3, "Lider"), (4, "Wynik")):
    ws.cell(row=r, column=c, value=n)
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
for nazwa, kol, fmt in (("Starty", "D", LICZBA), ("Osiągnięcie 95%", "K", PROC), ("ER / starty", "L", PROC),
                        ("Udostępnienia / starty", "M", PROC), ("Średni % obejrzenia", "N", PROC)):
    r += 1
    zakres = f"${kol}${R0 + 1}:${kol}${R1}"
    ws.cell(row=r, column=1, value=nazwa)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws.cell(row=r, column=3, value=f"=INDEX($A${R0 + 1}:$A${R1},MATCH(MAX({zakres}),{zakres},0))").font = Font(bold=True)
    ws.cell(row=r, column=4, value=f"=MAX({zakres})").number_format = fmt
ramka(ws, rl0, r, 1, 4)

# wpływ długości filmu
r = R1 + 2
ws.cell(row=r, column=6, value="Ocena zmienia się po uwzględnieniu długości").font = Font(bold=True, size=12)
r += 1
rd0 = r
for c, n in enumerate(["Materiał", "Długość (s)", "Średni czas (s)", "Średni procent obejrzenia"], 6):
    ws.cell(row=r, column=c, value=n)
for wiersz in (R0 + 6, R0 + 3):        # Tutorial 3, Video 3
    r += 1
    ws.cell(row=r, column=6, value=f"=A{wiersz}")
    ws.cell(row=r, column=7, value=f"=C{wiersz}")
    ws.cell(row=r, column=8, value=f"=H{wiersz}")
    ws.cell(row=r, column=9, value=f"=N{wiersz}").number_format = PROC
ramka(ws, rd0, r, 6, 9)
ws.row_dimensions[rd0].height = 46

# ================================================================ Zadanie 2
wsr = wb.create_sheet("Zadanie 2")
wsr["A1"] = "Zadanie 2. Porównanie trzech serii"
wsr["A1"].font = Font(bold=True, size=14)
NS = ["Seria", "Starty", "Odtworzenia ≥95%", "Interakcje", "Udostępnienia",
      "Osiągnięcie 95% długości (%)", "ER względem startów (%)", "Udostępnienia względem startów (%)",
      "Średni % obejrzenia: min", "Średni % obejrzenia: max"]
S0 = 3
for c, n in enumerate(NS, 1):
    wsr.cell(row=S0, column=c, value=n)
wsr.row_dimensions[S0].height = 48
Z = "'Zadanie 1'!"
zak = lambda kol: f"{Z}${kol}${R0 + 1}:${kol}${R1}"
SR = S0 + 4
for i, seria in enumerate(SERIE):
    r = S0 + 1 + i
    wsr.cell(row=r, column=1, value=seria).font = Font(bold=True)
    for c, kol in zip((2, 3, 4, 5), ("D", "G", "I", "J")):
        wsr.cell(row=r, column=c, value=f"=SUMIF({zak('B')},$A{r},{zak(kol)})").number_format = LICZBA
    p0, p1 = R0 + 1 + 3 * i, R0 + 3 + 3 * i
    wsr.cell(row=r, column=9, value=f"=MIN({Z}N{p0}:N{p1})").number_format = PROC
    wsr.cell(row=r, column=10, value=f"=MAX({Z}N{p0}:N{p1})").number_format = PROC
wsr.cell(row=SR, column=1, value="Razem").font = Font(bold=True)
for c in (2, 3, 4, 5):
    kl = "ABCDE"[c - 1]
    k = wsr.cell(row=SR, column=c, value=f"=SUM({kl}{S0 + 1}:{kl}{S0 + 3})")
    k.number_format = LICZBA
    k.font = Font(bold=True)
for r in range(S0 + 1, SR + 1):
    for c, f in ((6, "=ROUND(C{r}/B{r},4)"), (7, "=ROUND(D{r}/B{r},4)"), (8, "=ROUND(E{r}/B{r},4)")):
        k = wsr.cell(row=r, column=c, value=f.format(r=r))
        k.number_format = PROC
        if r == SR:
            k.font = Font(bold=True)
ramka(wsr, S0, SR, 1, 10)
for kol in "BFGH":
    wyroznij_max(wsr, kol, S0 + 1, S0 + 3)
for c, szer in zip("ABCDEFGHIJ", (11, 11, 13, 11, 14, 14, 13, 15, 13, 13)):
    wsr.column_dimensions[c].width = szer

wyk = BarChart()
wyk.type, wyk.grouping, wyk.style = "col", "clustered", 10
wyk.title = "ER i udostępnienia względem startów w seriach (%)"
wyk.y_axis.title = "% startów"
wyk.x_axis.title = "Seria"
wyk.y_axis.number_format = "0%"
wyk.y_axis.scaling.min = 0
wyk.y_axis.majorGridlines = None
wyk.x_axis.delete = wyk.y_axis.delete = False
for kol, kolor in ((7, "4472C4"), (8, "ED7D31")):
    wyk.add_data(Reference(wsr, min_col=kol, min_row=S0, max_row=S0 + 3), titles_from_data=True)
    wyk.series[-1].graphicalProperties.solidFill = kolor
    wyk.series[-1].graphicalProperties.line.solidFill = kolor
wyk.set_categories(Reference(wsr, min_col=1, min_row=S0 + 1, max_row=S0 + 3))
wyk.dataLabels = DataLabelList(showVal=True, showCatName=False, showSerName=False, showLegendKey=False,
                               showPercent=False, showBubbleSize=False, showLeaderLines=False, numFmt="0.00%")
wyk.legend.position = "b"
wyk.gapWidth = 80
wyk.width, wyk.height = 18, 9
wsr.add_chart(wyk, "A10")

# ================================================================ Zadanie 3
w3 = wb.create_sheet("Zadanie 3")
w3["A1"] = "Zadanie 3. Dobór materiału do celu kampanii"
w3["A1"].font = Font(bold=True, size=14)
for c, szer in zip("ABCDEFG", (24, 12, 30, 12, 30, 12, 70)):
    w3.column_dimensions[c].width = szer
N3 = ["Cel", "Materiał", "Główny KPI", "Wynik", "Metryka pomocnicza", "Wynik", "Uzasadnienie"]
T0 = 3
for c, n in enumerate(N3, 1):
    w3.cell(row=T0, column=c, value=n)
Z1 = "'Zadanie 1'!"
WR = {nazwa: R0 + 1 + i for i, (nazwa, *_) in enumerate(DANE)}   # wiersz filmu w zakładce Zadanie 1
CELE = [
    ("Duża liczba startów", "Reels 3", "Liczba startów", f"={Z1}D{WR['Reels 3']}", LICZBA,
     "Odtworzenia ≥3 s / starty", f"=ROUND({Z1}E{WR['Reels 3']}/{Z1}D{WR['Reels 3']},4)",
     "Najwięcej startów ze wszystkich: 40 000, czyli o 5 000 więcej niż Reels 2 i o 18 000 więcej niż najlepszy film Video (22 000). "
     "90,00% startów trwa co najmniej 3 sekundy, więc ludzie nie wyłączają filmu od razu."),
    ("Utrzymanie uwagi przez większą część filmu", "Video 3", "Średni procent obejrzenia", f"={Z1}N{WR['Video 3']}", PROC,
     "Osiągnięcie 95% długości", f"={Z1}K{WR['Video 3']}",
     "Widz ogląda średnio 45 s z 75 s, czyli 60,00% filmu, najwięcej ze wszystkich. Do końca dochodzi jednak tylko 20,00% startów. "
     "Gdyby ważne było dotarcie do samego końca, lepszy byłby Tutorial 3 (35,00%)."),
    ("Zachęcanie do udostępniania", "Tutorial 3", "Udostępnienia względem startów", f"={Z1}M{WR['Tutorial 3']}", PROC,
     "ER względem startów", f"={Z1}L{WR['Tutorial 3']}",
     "490 udostępnień na 10 000 startów, czyli 4,90%, najwięcej ze wszystkich. ER 9,20%. "
     "Reels 3 ma więcej udostępnień w sztukach (780), ale przy 4 razy większej liczbie startów to tylko 1,95%."),
]
r = T0
for cel, mat, kpi, f1, fmt1, pom, f2, uz in CELE:
    r += 1
    for c, v in ((1, cel), (2, mat), (3, kpi), (5, pom), (7, uz)):
        w3.cell(row=r, column=c, value=v)
    w3.cell(row=r, column=2).font = Font(bold=True)
    w3.cell(row=r, column=4, value=f1).number_format = fmt1
    w3.cell(row=r, column=6, value=f2).number_format = PROC
    for c in range(1, 8):
        w3.cell(row=r, column=c).alignment = Alignment(wrap_text=True, vertical="top", horizontal="right" if c in (4, 6) else "left")
ramka(w3, T0, r, 1, 7)

# miejsca w rankingach
r += 2
w3.cell(row=r, column=1, value="Miejsca w rankingach (1 = najlepszy)").font = Font(bold=True, size=12)
r += 1
K0 = r
RANKI = [("Starty", "D"), ("Osiągnięcie 95%", "K"), ("ER / starty", "L"), ("Udostępnienia / starty", "M"), ("Średni % obejrzenia", "N")]
w3.cell(row=r, column=1, value="Materiał")
for j, (n, _) in enumerate(RANKI):
    w3.cell(row=r, column=2 + j, value=n)
for i in range(len(DANE)):
    r += 1
    zr = R0 + 1 + i
    w3.cell(row=r, column=1, value=f"={Z1}A{zr}")
    for j, (_, kol) in enumerate(RANKI):
        k = w3.cell(row=r, column=2 + j, value=f"=RANK({Z1}{kol}{zr},{Z1}${kol}${R0 + 1}:${kol}${R1},0)")
        k.alignment = Alignment(horizontal="center")
ramka(w3, K0, r, 1, 1 + len(RANKI))
w3.row_dimensions[K0].height = 32
w3.conditional_formatting.add(f"B{K0 + 1}:{chr(ord('A') + len(RANKI))}{r}",
                              FormulaRule(formula=[f"B{K0 + 1}=1"], fill=LIDER_TLO, font=LIDER_FONT))
r += 1
w3.cell(row=r, column=1, value="Remis = to samo miejsce (sześć filmów ma 20,00% osiągnięcia 95%, więc wszystkie są na 4. miejscu).").font = Font(size=9, color="595959")

r += 2
w3.cell(row=r, column=1, value="Dlaczego rankingi się różnią").font = Font(bold=True, size=12)
for txt in [
    "Liczby a procenty: Reels mają najwięcej startów, więc wygrywają w liczbach (np. 780 udostępnień). Po podzieleniu przez starty wygrywają Tutoriale (4,90%).",
    "Sekundy a procent filmu: Tutorial 3 jest oglądany najdłużej (150 s), ale to 50,00% filmu. Video 3 tylko 45 s, ale to 60,00%.",
    "Średni procent a dotarcie do końca: Video 3 ma 60,00% średnio, ale do końca dochodzi 20,00% startów. Tutorial 3 ma 50,00% średnio, a do końca dochodzi 35,00%.",
    "ER: Tutorial 2 (9,24%) i Tutorial 3 (9,20%) różnią się tylko o 0,04 punktu procentowego, to praktycznie remis.",
]:
    r += 1
    w3.cell(row=r, column=1, value="• " + txt)

# pytanie końcowe
r += 2
w3.cell(row=r, column=1, value="Czy tabela pozwala wskazać materiał, który najlepiej sprzedaje?").font = Font(bold=True, size=12)
r += 1
w3.cell(row=r, column=1, value="Nie. Tabela ma tylko dane o oglądaniu i reakcjach, nie ma żadnych danych o sprzedaży. Brakuje:").font = Font(bold=True)
for txt in ["kliknięć w link pod filmem i CTR,", "wejść do sklepu z linków oznaczonych UTM,", "liczby zakupów przypisanych do filmu i przychodu,",
            "kosztu filmu i promocji (do policzenia ROAS),", "liczby unikalnych odbiorców, bo starty to nie osoby,",
            "danych z dłuższego okresu niż 7 dni, bo zakup może przyjść później."]:
    r += 1
    w3.cell(row=r, column=1, value="• " + txt)

wb.save(XLSX)
print("Zapisano", XLSX)
