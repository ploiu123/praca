"""Ćwiczenie „Metryki dla materiałów multimedialnych” – skoroszyt Excel.

Uruchomienie:  python3 excel.py
Zapisuje Metryki_materialow_wideo.xlsx z zakładkami: Założenia i wzory, Wskaźniki, Serie, Wnioski.
Wszystkie wskaźniki są liczone formułami i zaokrąglone do dwóch miejsc po przecinku (w procentach).
"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

KAT = Path(__file__).resolve().parent
XLSX = KAT / "Metryki_materialow_wideo.xlsx"

NAGLOWEK = PatternFill("solid", fgColor="D9E2F3")
GRUPA = PatternFill("solid", fgColor="B4C6E7")
WPISZ = PatternFill("solid", fgColor="FFF2CC")
LIDER_TLO = PatternFill("solid", fgColor="C6EFCE")
LIDER_FONT = Font(bold=True, color="006100")
CIENKA = Side(style="thin", color="000000")
RAMKA = Border(left=CIENKA, right=CIENKA, top=CIENKA, bottom=CIENKA)
PROC = "0.00%"
LICZBA = "#,##0"
GODZ = "#,##0.00"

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


def ramka(ws, r0, r1, c0, c1, naglowek=True):
    for r in range(r0, r1 + 1):
        for c in range(c0, c1 + 1):
            ws.cell(row=r, column=c).border = RAMKA
    if naglowek:
        for c in range(c0, c1 + 1):
            k = ws.cell(row=r0, column=c)
            k.font = Font(bold=True)
            k.fill = NAGLOWEK
            k.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")


def wyroznij_max(ws, zakres):
    """Zielone tło dla najwyższej wartości w kolumnie (lider metryki)."""
    pierwsza, ostatnia = zakres.split(":")
    kol = "".join(z for z in pierwsza if z.isalpha())
    w0 = "".join(z for z in pierwsza if z.isdigit())
    w1 = "".join(z for z in ostatnia if z.isdigit())
    ws.conditional_formatting.add(zakres, FormulaRule(formula=[f"{kol}{w0}=MAX(${kol}${w0}:${kol}${w1})"], fill=LIDER_TLO, font=LIDER_FONT))


def podpis_wykresu(numfmt):
    return DataLabelList(showVal=True, showCatName=False, showSerName=False, showLegendKey=False,
                         showPercent=False, showBubbleSize=False, showLeaderLines=False, numFmt=numfmt)


wb = Workbook()

# ================================================================ Założenia i wzory
wz = wb.active
wz.title = "Założenia i wzory"
wz.column_dimensions["A"].width = 40
wz.column_dimensions["B"].width = 46
wz.column_dimensions["C"].width = 12
wz.column_dimensions["D"].width = 44
wz["A1"] = "Metryki dla materiałów multimedialnych"
wz["A1"].font = Font(bold=True, size=14)
wz["A3"] = "Imiona i nazwiska:"
wz["A3"].font = Font(bold=True)
wz.merge_cells("B3:D3")
wz["B3"].fill = WPISZ
wz["A5"] = "Założenia z zadania"
wz["A5"].font = Font(bold=True, size=12)
ZALOZENIA = [
    "Dane są symulowane i dotyczą pierwszych 7 dni od publikacji, tej samej platformy i ruchu organicznego.",
    "Starty to rozpoczęte odtworzenia. Jedna osoba może zacząć film kilka razy, więc starty to nie liczba osób.",
    "Odtworzenia ≥3 s, ≥50% i ≥95% to grupy zagnieżdżone (≥95% zawiera się w ≥50%), dlatego tych kolumn nie sumujemy.",
    "Interakcje to reakcje, komentarze, zapisy i udostępnienia. Udostępnienia są częścią interakcji.",
    "Średni czas odnosi się do startów z tabeli.",
    "Wskaźniki są ilorazem w formacie procentowym, zaokrąglonym do dwóch miejsc po przecinku.",
    "Wskaźniki serii liczymy z sum (np. ER serii = suma interakcji / suma startów), a nie jako średnią z procentów.",
]
for i, t in enumerate(ZALOZENIA):
    wz.cell(row=6 + i, column=1, value=f"{i + 1}. {t}")
r = 6 + len(ZALOZENIA) + 1
wz.cell(row=r, column=1, value="Wzory").font = Font(bold=True, size=12)
r += 1
rw0 = r
for c, n in enumerate(["Wskaźnik", "Wzór", "Kolumna w arkuszu Wskaźniki", "Co pokazuje"], 1):
    wz.cell(row=r, column=c, value=n)
WZORY = [
    ("Osiągnięcie 95% długości", "odtworzenia ≥95% / starty × 100%", "K", "ile startów doszło prawie do końca filmu"),
    ("ER względem startów", "interakcje / starty × 100%", "L", "interakcje na 100 startów"),
    ("Udostępnienia względem startów", "udostępnienia / starty × 100%", "M", "udostępnienia na 100 startów"),
    ("Średni procent obejrzenia", "średni czas / długość filmu × 100%", "N", "jaką część filmu oglądano średnio"),
    ("Dodatkowo: odtworzenia ≥3 s / starty", "odtworzenia ≥3 s / starty × 100%", "O", "ile startów nie odpadło od razu"),
    ("Dodatkowo: odtworzenia ≥50% / starty", "odtworzenia ≥50% / starty × 100%", "P", "ile startów doszło do połowy filmu"),
    ("Dodatkowo: łączny czas oglądania", "średni czas × starty / 3600", "Q", "ile godzin w sumie oglądano film"),
]
for w in WZORY:
    r += 1
    for c, v in enumerate(w, 1):
        wz.cell(row=r, column=c, value=v)
    wz.cell(row=r, column=1).font = Font(bold=True)
    wz.cell(row=r, column=3).alignment = Alignment(horizontal="center")
ramka(wz, rw0, r, 1, 4)

# ================================================================ Wskaźniki
ws = wb.create_sheet("Wskaźniki")
ws["A1"] = "Wskaźniki dla każdego materiału"
ws["A1"].font = Font(bold=True, size=14)
ws["A2"] = "Zielone pole = najlepszy wynik w kolumnie. Kolumna Kontrola sprawdza, czy dane są spójne (≥95% ≤ ≥50% ≤ ≥3 s ≤ starty, udostępnienia ≤ interakcje)."

G = 4  # wiersz z nazwami grup kolumn
for c0, c1, napis in ((1, 10, "Dane z zadania"), (11, 14, "Wskaźniki z zadania"), (15, 17, "Dodatkowe miary"), (18, 18, "")):
    if c1 > c0:
        ws.merge_cells(start_row=G, start_column=c0, end_row=G, end_column=c1)
    k = ws.cell(row=G, column=c0, value=napis)
    k.font = Font(bold=True)
    k.fill = GRUPA
    k.alignment = Alignment(horizontal="center")
    for c in range(c0, c1 + 1):
        ws.cell(row=G, column=c).border = RAMKA
NAGL = ["Materiał", "Seria", "Długość (s)", "Starty", "Odtworzenia ≥3 s", "Odtworzenia ≥50%", "Odtworzenia ≥95%",
        "Średni czas (s)", "Interakcje", "Udostępnienia",
        "Osiągnięcie 95% długości", "ER względem startów", "Udostępnienia względem startów", "Średni procent obejrzenia",
        "Odtworzenia ≥3 s / starty", "Odtworzenia ≥50% / starty", "Łączny czas oglądania (godz.)", "Kontrola danych"]
R0 = G + 1
for c, n in enumerate(NAGL, 1):
    ws.cell(row=R0, column=c, value=n)
ws.row_dimensions[R0].height = 46
for i, w in enumerate(DANE):
    r = R0 + 1 + i
    ws.cell(row=r, column=1, value=w[0])
    ws.cell(row=r, column=2, value=f'=LEFT(A{r},FIND(" ",A{r})-1)')
    for c, v in enumerate(w[1:], 3):
        ws.cell(row=r, column=c, value=v).number_format = LICZBA
    wzory = {11: f"=ROUND(G{r}/D{r},4)", 12: f"=ROUND(I{r}/D{r},4)", 13: f"=ROUND(J{r}/D{r},4)", 14: f"=ROUND(H{r}/C{r},4)",
             15: f"=ROUND(E{r}/D{r},4)", 16: f"=ROUND(F{r}/D{r},4)", 17: f"=ROUND(H{r}*D{r}/3600,2)"}
    for c, f in wzory.items():
        ws.cell(row=r, column=c, value=f).number_format = GODZ if c == 17 else PROC
    ws.cell(row=r, column=18, value=f'=IF(AND(G{r}<=F{r},F{r}<=E{r},E{r}<=D{r},J{r}<=I{r}),"OK","sprawdź")')
    ws.cell(row=r, column=18).alignment = Alignment(horizontal="center")
R1 = R0 + len(DANE)
ramka(ws, R0, R1, 1, 18)
for kol in "DKLMNOPQ":
    wyroznij_max(ws, f"{kol}{R0 + 1}:{kol}{R1}")
for c, szer in zip("ABCDEFGHIJKLMNOPQR", (12, 10, 11, 9, 13, 13, 13, 9, 11, 14, 13, 12, 14, 12, 13, 13, 13, 10)):
    ws.column_dimensions[c].width = szer
ws.freeze_panes = ws.cell(row=R0 + 1, column=2)

# liderzy metryk
r = R1 + 2
ws.cell(row=r, column=1, value="Liderzy metryk").font = Font(bold=True, size=12)
r += 1
rl0 = r
for c, n in ((1, "Metryka"), (3, "Lider"), (4, "Wynik")):
    ws.cell(row=r, column=c, value=n)
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
LIDERZY = [("Starty", "D", LICZBA), ("Średni czas (s)", "H", "0"), ("Osiągnięcie 95%", "K", PROC),
           ("ER / starty", "L", PROC), ("Udostępnienia / starty", "M", PROC), ("Średni % obejrzenia", "N", PROC),
           ("≥3 s / starty", "O", PROC), ("≥50% / starty", "P", PROC), ("Łączny czas (godz.)", "Q", GODZ)]
for nazwa, kol, fmt in LIDERZY:
    r += 1
    zakres = f"${kol}${R0 + 1}:${kol}${R1}"
    ws.cell(row=r, column=1, value=nazwa)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws.cell(row=r, column=3, value=f"=INDEX($A${R0 + 1}:$A${R1},MATCH(MAX({zakres}),{zakres},0))").font = Font(bold=True)
    ws.cell(row=r, column=4, value=f"=MAX({zakres})").number_format = fmt
rl1 = r
ramka(ws, rl0, rl1, 1, 4)
ws.cell(row=rl1 + 1, column=1, value="Przy remisie widać pierwszy materiał z tabeli.").font = Font(size=9, color="595959")

# ranking materiałów (1 = najlepszy)
r = R1 + 2
ws.cell(row=r, column=6, value="Miejsce w rankingu (1 = najlepszy)").font = Font(bold=True, size=12)
r += 1
rr0 = r
RANK = [("Starty", "D"), ("Osiągnięcie 95%", "K"), ("ER / starty", "L"), ("Udostępnienia / starty", "M"),
        ("Średni % obejrzenia", "N"), ("Łączny czas", "Q")]
ws.cell(row=r, column=6, value="Materiał")
for j, (nazwa, _) in enumerate(RANK):
    ws.cell(row=r, column=7 + j, value=nazwa)
ws.row_dimensions[r].height = 32
for i in range(len(DANE)):
    r += 1
    zr = R0 + 1 + i
    ws.cell(row=r, column=6, value=f"=A{zr}")
    for j, (_, kol) in enumerate(RANK):
        k = ws.cell(row=r, column=7 + j, value=f"=RANK({kol}{zr},${kol}${R0 + 1}:${kol}${R1},0)")
        k.alignment = Alignment(horizontal="center")
rr1 = r
ramka(ws, rr0, rr1, 6, 6 + len(RANK))
ws.conditional_formatting.add(f"G{rr0 + 1}:{chr(ord('F') + len(RANK))}{rr1}",
                              FormulaRule(formula=[f"G{rr0 + 1}=1"], fill=LIDER_TLO, font=LIDER_FONT))
ws.cell(row=rr1 + 1, column=6, value="Te same wyniki dostają to samo miejsce (np. sześć materiałów ma 20,00% osiągnięcia 95%).").font = Font(size=9, color="595959")

# wpływ długości filmu
r = max(rl1, rr1) + 3
ws.cell(row=r, column=1, value="Przykład: długość filmu zmienia ocenę").font = Font(bold=True, size=12)
r += 1
rd0 = r
for c, n in enumerate(["Materiał", "", "Długość (s)", "Średni czas (s)", "Średni % obejrzenia"], 1):
    ws.cell(row=r, column=c, value=n)
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
for nazwa, wiersz in (("Tutorial 3", R0 + 6), ("Video 3", R0 + 3), ("Reels 1", R0 + 7)):
    r += 1
    ws.cell(row=r, column=1, value=nazwa)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws.cell(row=r, column=3, value=f"=C{wiersz}")
    ws.cell(row=r, column=4, value=f"=H{wiersz}")
    ws.cell(row=r, column=5, value=f"=N{wiersz}").number_format = PROC
ramka(ws, rd0, r, 1, 5)
ws.cell(row=r + 1, column=1, value="Tutorial 3 ogląda się najdłużej w sekundach, ale po podzieleniu przez długość filmu wygrywa Video 3.")

# ================================================================ Serie
wsr = wb.create_sheet("Serie")
wsr["A1"] = "Porównanie trzech serii"
wsr["A1"].font = Font(bold=True, size=14)
wsr["A2"] = "Wskaźniki serii są liczone z sum liczników i mianowników. Średni procent obejrzenia liczymy tylko dla pojedynczych filmów, więc tu jest jego zakres."
NS = ["Seria", "Liczba filmów", "Starty", "Udział w startach", "Odtworzenia ≥3 s", "Odtworzenia ≥50%", "Odtworzenia ≥95%",
      "Interakcje", "Udostępnienia", "Osiągnięcie 95% długości (%)", "ER względem startów (%)",
      "Udostępnienia względem startów (%)", "Odtworzenia ≥3 s / starty (%)", "Odtworzenia ≥50% / starty (%)",
      "Łączny czas oglądania (godz.)", "Średni % obejrzenia: najniższy", "Średni % obejrzenia: najwyższy"]
S0 = 4
for c, n in enumerate(NS, 1):
    wsr.cell(row=S0, column=c, value=n)
wsr.row_dimensions[S0].height = 58
W = "'Wskaźniki'!"
zak = lambda kol: f"{W}${kol}${R0 + 1}:${kol}${R1}"
SR = S0 + 4  # wiersz Razem
for i, seria in enumerate(SERIE):
    r = S0 + 1 + i
    wsr.cell(row=r, column=1, value=seria).font = Font(bold=True)
    wsr.cell(row=r, column=2, value=f"=COUNTIF({zak('B')},A{r})")
    wsr.cell(row=r, column=3, value=f"=SUMIF({zak('B')},$A{r},{zak('D')})").number_format = LICZBA
    wsr.cell(row=r, column=4, value=f"=ROUND(C{r}/C${SR},4)").number_format = PROC
    for c, kol in zip((5, 6, 7, 8, 9), ("E", "F", "G", "I", "J")):
        wsr.cell(row=r, column=c, value=f"=SUMIF({zak('B')},$A{r},{zak(kol)})").number_format = LICZBA
    p0, p1 = R0 + 1 + 3 * i, R0 + 3 + 3 * i      # trzy wiersze danej serii w arkuszu Wskaźniki
    wsr.cell(row=r, column=15, value=f"=SUMIF({zak('B')},$A{r},{zak('Q')})").number_format = GODZ
    wsr.cell(row=r, column=16, value=f"=MIN({W}N{p0}:N{p1})").number_format = PROC
    wsr.cell(row=r, column=17, value=f"=MAX({W}N{p0}:N{p1})").number_format = PROC
for r in range(S0 + 1, SR + 1):
    for c, f in ((10, "=ROUND(G{r}/C{r},4)"), (11, "=ROUND(H{r}/C{r},4)"), (12, "=ROUND(I{r}/C{r},4)"),
                 (13, "=ROUND(E{r}/C{r},4)"), (14, "=ROUND(F{r}/C{r},4)")):
        wsr.cell(row=r, column=c, value=f.format(r=r)).number_format = PROC
wsr.cell(row=SR, column=1, value="Razem").font = Font(bold=True)
wsr.cell(row=SR, column=2, value=f"=SUM(B{S0 + 1}:B{S0 + 3})")
for c in (3, 5, 6, 7, 8, 9, 15):
    kl = chr(ord("A") + c - 1)
    wsr.cell(row=SR, column=c, value=f"=SUM({kl}{S0 + 1}:{kl}{S0 + 3})").number_format = GODZ if c == 15 else LICZBA
wsr.cell(row=SR, column=4, value=f"=SUM(D{S0 + 1}:D{S0 + 3})").number_format = PROC
for c in range(1, 18):
    wsr.cell(row=SR, column=c).font = Font(bold=True)
ramka(wsr, S0, SR, 1, 17)
for kol in "CJKLMNO":
    wyroznij_max(wsr, f"{kol}{S0 + 1}:{kol}{S0 + 3}")
for c, szer in zip("ABCDEFGHIJKLMNOPQ", (10, 8, 10, 10, 13, 13, 13, 11, 14, 13, 12, 14, 13, 13, 13, 12, 12)):
    wsr.column_dimensions[c].width = szer

# wykres 1: ER i udostępnienia (wymagany w zadaniu)
w1 = BarChart()
w1.type, w1.grouping, w1.style = "col", "clustered", 10
w1.title = "ER i udostępnienia względem startów w seriach (%)"
w1.y_axis.title = "% startów"
w1.x_axis.title = "Seria"
w1.y_axis.number_format = "0%"
w1.y_axis.scaling.min = 0
w1.y_axis.majorGridlines = None
w1.x_axis.delete = w1.y_axis.delete = False
for kol, kolor in ((11, "4472C4"), (12, "ED7D31")):
    w1.add_data(Reference(wsr, min_col=kol, min_row=S0, max_row=S0 + 3), titles_from_data=True)
    w1.series[-1].graphicalProperties.solidFill = kolor
    w1.series[-1].graphicalProperties.line.solidFill = kolor
w1.set_categories(Reference(wsr, min_col=1, min_row=S0 + 1, max_row=S0 + 3))
w1.dataLabels = podpis_wykresu("0.00%")
w1.legend.position = "b"
w1.gapWidth = 80
w1.width, w1.height = 17, 9
wsr.add_chart(w1, "A11")

# wykres 2: do którego miejsca filmu dochodzą starty
w2 = BarChart()
w2.type, w2.grouping, w2.style = "col", "clustered", 10
w2.title = "Jaka część startów dochodzi do progu (%)"
w2.y_axis.title = "% startów"
w2.x_axis.title = "Seria"
w2.y_axis.number_format = "0%"
w2.y_axis.scaling.min = 0
w2.y_axis.scaling.max = 1
w2.y_axis.majorGridlines = None
w2.x_axis.delete = w2.y_axis.delete = False
for kol, kolor in ((13, "A9D18E"), (14, "548235"), (10, "375623")):
    w2.add_data(Reference(wsr, min_col=kol, min_row=S0, max_row=S0 + 3), titles_from_data=True)
    w2.series[-1].graphicalProperties.solidFill = kolor
    w2.series[-1].graphicalProperties.line.solidFill = kolor
w2.set_categories(Reference(wsr, min_col=1, min_row=S0 + 1, max_row=S0 + 3))
w2.dataLabels = podpis_wykresu("0.00%")
w2.legend.position = "b"
w2.gapWidth = 80
w2.width, w2.height = 17, 9
wsr.add_chart(w2, "J11")

# ================================================================ Wnioski
wn = wb.create_sheet("Wnioski")
wn.column_dimensions["A"].width = 28
wn.column_dimensions["B"].width = 100
wn["A1"] = "Wnioski"
wn["A1"].font = Font(bold=True, size=14)
WNIOSKI = [
    ("1. Wskaźniki dla materiałów", None),
    ("Liderzy",
     "Najwięcej startów ma Reels 3 (40 000). Najwyższe osiągnięcie 95% długości ma Tutorial 3 (35,00%), najwyższe ER Tutorial 2 (9,24%), "
     "a najwięcej udostępnień na start Tutorial 3 (4,90%). Najwyższy średni procent obejrzenia ma Video 3 (60,00%)."),
    ("Długość filmu",
     "Tutorial 3 ma najdłuższy średni czas oglądania (150 s), ale to tylko 50,00% filmu, bo film trwa 300 s. "
     "Video 3 jest oglądany średnio 45 s, a to 60,00% jego długości i najlepszy wynik ze wszystkich. "
     "Gdybyśmy patrzyli tylko na sekundy, Video 3 byłby daleko za tutorialami."),
    ("Średni % a dotarcie do końca",
     "Te dwie miary nie zawsze idą w parze. Video 3 ma najwyższy średni procent obejrzenia (60,00%), ale do 95% długości dochodzi tylko 20,00% startów. "
     "W tutorialach jest odwrotnie: średnio ogląda się od 48,21% do 50,00% filmu, a do końca dochodzi od 32,94% do 35,00% startów."),
    ("Dodatkowe miary",
     "Reelsy najlepiej zatrzymują widza na pierwsze 3 sekundy (90,00% startów), Video i tutoriale od 80,00% do 82,61%. "
     "Do połowy filmu najczęściej dochodzą tutoriale (od 56,47% do 60,00% startów). "
     "Łączny czas oglądania jest największy dla Tutorialu 3 (416,67 godz.), chociaż ma tylko 10 000 startów. Reels 3 przy 40 000 startów ma 222,22 godz."),
    ("2. Porównanie serii", None),
    ("Reels",
     "Najwięcej startów: 105 000, czyli 55,79% wszystkich startów. ER 4,57%, udostępnienia 1,94%, osiągnięcie 95% 20,00%. Reelsy dają przede wszystkim zasięg."),
    ("Tutorial",
     "Najmniej startów (27 700, czyli 14,72%), ale najlepsze wskaźniki: ER 9,21%, udostępnienia 4,55%, osiągnięcie 95% 34,30%. "
     "Tutoriale mają też największy łączny czas oglądania: 1 045,00 godz."),
    ("Video",
     "55 500 startów (29,49%) i najsłabsze wyniki: ER 2,97%, udostępnienia 0,97%, osiągnięcie 95% 20,00%."),
    ("Podsumowanie serii",
     "Reelsy dają zasięg, tutoriale zaangażowanie i czas oglądania, a seria Video wypada najsłabiej w interakcjach."),
    ("3. Dobór materiału do celu", None),
    ("Duża liczba startów",
     "Materiał: Reels 3.\n"
     "Główny KPI: liczba startów, 40 000 (najwięcej ze wszystkich).\n"
     "Metryka pomocnicza: odtworzenia ≥3 s / starty, 90,00%.\n"
     "Ma o 5 000 startów więcej niż Reels 2 i o 18 000 więcej niż najlepszy z serii Video (Video 3, 22 000). "
     "90,00% startów trwa co najmniej 3 s, więc to nie są przypadkowe kliknięcia."),
    ("Utrzymanie uwagi przez większą część filmu",
     "Materiał: Video 3.\n"
     "Główny KPI: średni procent obejrzenia, 60,00% (45 s z 75 s).\n"
     "Metryka pomocnicza: osiągnięcie 95% długości, 20,00%.\n"
     "Jeśli zależy nam, żeby ludzie dotrwali do samego końca (np. bo na końcu jest link), lepszy byłby Tutorial 3 z wynikiem 35,00%."),
    ("Zachęcanie do udostępniania",
     "Materiał: Tutorial 3.\n"
     "Główny KPI: udostępnienia / starty, 4,90%.\n"
     "Metryka pomocnicza: ER względem startów, 9,20%.\n"
     "Reels 3 ma więcej udostępnień w sztukach (780 wobec 490), ale w stosunku do startów tylko 1,95%."),
    ("Różnice w rankingach",
     "Rankingi się różnią, bo jedne metryki to liczby, a inne wskaźniki. Reelsy wygrywają w liczbach, bo mają najwięcej startów, a tutoriale we wskaźnikach. "
     "Sekundy oglądania premiują długie filmy, a procent obejrzenia krótkie. "
     "W ER prowadzi Tutorial 2 (9,24%), ale Tutorial 3 jest tylko 0,04 punktu procentowego niżej (9,20%), więc to praktycznie remis."),
    ("Pytanie końcowe", None),
    ("Czy tabela pozwala wskazać, który materiał najlepiej sprzedaje?",
     "Nie. W tabeli są tylko dane o oglądaniu i reakcjach, a nie ma żadnych danych o sprzedaży. Żeby to ocenić, potrzebowalibyśmy:\n"
     "- kliknięć w link i CTR,\n"
     "- wejść do sklepu z linków oznaczonych UTM,\n"
     "- liczby zakupów przypisanych do każdego filmu i przychodu,\n"
     "- kosztu filmu i promocji (żeby policzyć ROAS),\n"
     "- liczby unikalnych odbiorców, bo starty to nie osoby,\n"
     "- danych z dłuższego okresu niż 7 dni, bo zakup może przyjść później.\n"
     "Duże zaangażowanie nie musi oznaczać sprzedaży. Widzieliśmy to w zadaniu SCV: najwięcej reakcji miał Reels, a najlepiej sprzedawał post z obrazem."),
]
r = 2
for etykieta, tekst in WNIOSKI:
    r += 1
    if tekst is None:
        r += 1
        wn.cell(row=r, column=1, value=etykieta).font = Font(bold=True, size=12)
        continue
    a = wn.cell(row=r, column=1, value=etykieta)
    b = wn.cell(row=r, column=2, value=tekst)
    a.font = Font(bold=True)
    a.alignment = Alignment(wrap_text=True, vertical="top")
    b.alignment = Alignment(wrap_text=True, vertical="top")
    a.border = b.border = RAMKA

wb.save(XLSX)
print("Zapisano", XLSX)
