"""Ćwiczenie „Metryki dla materiałów multimedialnych” – skoroszyt Excel.

Uruchomienie:  python3 excel.py
Zapisuje Metryki_materialow_wideo.xlsx: wskaźniki liczone formułami, podsumowanie serii z wykresem i wnioski.
"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

KAT = Path(__file__).resolve().parent
XLSX = KAT / "Metryki_materialow_wideo.xlsx"

NAGLOWEK = PatternFill("solid", fgColor="D9E2F3")
WYNIK = PatternFill("solid", fgColor="FFF2CC")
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


def tabela(ws, r0, r1, c0, c1):
    for r in range(r0, r1 + 1):
        for c in range(c0, c1 + 1):
            ws.cell(row=r, column=c).border = RAMKA
    for c in range(c0, c1 + 1):
        k = ws.cell(row=r0, column=c)
        k.font = Font(bold=True)
        k.fill = NAGLOWEK
        k.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")


wb = Workbook()

# ---------------------------------------------------------------- Wskaźniki
ws = wb.active
ws.title = "Wskaźniki"
ws["A1"] = "Metryki dla materiałów multimedialnych"
ws["A1"].font = Font(bold=True, size=14)
ws["A2"] = "Imiona i nazwiska:"
ws["A2"].font = Font(bold=True)
ws.merge_cells("B2:G2")
ws["B2"].fill = WYNIK
ws["A3"] = ("Dane symulowane: pierwsze 7 dni od publikacji, ta sama platforma, ruch organiczny. Starty to rozpoczęte odtworzenia, "
            "a nie unikalni odbiorcy. Kolumn ≥3 s, ≥50% i ≥95% nie sumujemy, bo to grupy zagnieżdżone.")
ws["A3"].font = Font(italic=True, size=9, color="595959")

NAGL = ["Materiał", "Seria", "Długość (s)", "Starty", "Odtworzenia ≥3 s", "Odtworzenia ≥50%", "Odtworzenia ≥95%",
        "Średni czas (s)", "Interakcje", "Udostępnienia",
        "Osiągnięcie 95% długości", "ER względem startów", "Udostępnienia względem startów", "Średni procent obejrzenia"]
R0 = 5
for c, n in enumerate(NAGL, 1):
    ws.cell(row=R0, column=c, value=n)
ws.row_dimensions[R0].height = 45
for i, w in enumerate(DANE):
    r = R0 + 1 + i
    ws.cell(row=r, column=1, value=w[0])
    ws.cell(row=r, column=2, value=f'=LEFT(A{r},FIND(" ",A{r})-1)')
    for c, v in enumerate(w[1:], 3):
        ws.cell(row=r, column=c, value=v).number_format = LICZBA
    ws.cell(row=r, column=11, value=f"=G{r}/D{r}")   # odtworzenia ≥95% / starty
    ws.cell(row=r, column=12, value=f"=I{r}/D{r}")   # interakcje / starty
    ws.cell(row=r, column=13, value=f"=J{r}/D{r}")   # udostępnienia / starty
    ws.cell(row=r, column=14, value=f"=H{r}/C{r}")   # średni czas / długość
    for c in range(11, 15):
        ws.cell(row=r, column=c).number_format = PROC
        ws.cell(row=r, column=c).fill = WYNIK
R1 = R0 + len(DANE)
tabela(ws, R0, R1, 1, 14)
for c, szer in zip("ABCDEFGHIJKLMN", (19, 10, 10, 10, 12, 12, 12, 10, 11, 13, 14, 13, 16, 14)):
    ws.column_dimensions[c].width = szer
ws.freeze_panes = "B6"

# liderzy metryk
r = R1 + 2
ws.cell(row=r, column=1, value="Liderzy metryk").font = Font(bold=True, size=12)
r += 1
rl0 = r
for c, n in enumerate(["Metryka", "", "Lider", "Wynik"], 1):
    ws.cell(row=r, column=c, value=n)
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
LIDERZY = [("Starty (liczba)", "D", LICZBA), ("Średni czas (s)", "H", "0"), ("Osiągnięcie 95%", "K", PROC),
           ("ER / starty", "L", PROC), ("Udostępnienia / starty", "M", PROC), ("Średni % obejrzenia", "N", PROC)]
for nazwa, kol, fmt in LIDERZY:
    r += 1
    zakres = f"${kol}${R0 + 1}:${kol}${R1}"
    ws.cell(row=r, column=1, value=nazwa)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws.cell(row=r, column=3, value=f"=INDEX($A${R0 + 1}:$A${R1},MATCH(MAX({zakres}),{zakres},0))").font = Font(bold=True)
    ws.cell(row=r, column=4, value=f"=MAX({zakres})").number_format = fmt
tabela(ws, rl0, r, 1, 4)

r += 2
ws.cell(row=r, column=1, value="Ocena zmienia się po uwzględnieniu długości filmu").font = Font(bold=True, size=12)
for t in ["Tutorial 3 ma najdłuższy średni czas oglądania (150 s), ale to tylko 50,00% filmu, bo film trwa 300 s.",
          "Video 3 ogląda się średnio 45 s, ponad 3 razy krócej, a to 60,00% jego długości, najwięcej ze wszystkich.",
          "Reels 1 ma najkrótszy średni czas (15 s), a obejrzana część to też 50,00%, tyle samo co w Tutorialu 3."]:
    r += 1
    ws.cell(row=r, column=1, value=t)

# ---------------------------------------------------------------- Serie
wsr = wb.create_sheet("Serie")
wsr["A1"] = "Porównanie trzech serii"
wsr["A1"].font = Font(bold=True, size=14)
wsr["A2"] = ("Wskaźniki grupowe liczymy z sum liczników i mianowników, a nie jako średnią z procentów. "
             "Średni procent obejrzenia oceniamy dla pojedynczych materiałów, więc dla serii podajemy tylko zakres (min–max).")
wsr["A2"].font = Font(italic=True, size=9, color="595959")
NS = ["Seria", "Liczba materiałów", "Starty", "Odtworzenia ≥95%", "Interakcje", "Udostępnienia",
      "Osiągnięcie 95% długości (%)", "ER względem startów (%)", "Udostępnienia względem startów (%)",
      "Średni procent obejrzenia: min", "Średni procent obejrzenia: max"]
S0 = 4
for c, n in enumerate(NS, 1):
    wsr.cell(row=S0, column=c, value=n)
wsr.row_dimensions[S0].height = 48
W = "Wskaźniki!"
zak = lambda kol: f"{W}${kol}${R0 + 1}:${kol}${R1}"
for i, seria in enumerate(SERIE):
    r = S0 + 1 + i
    wsr.cell(row=r, column=1, value=seria).font = Font(bold=True)
    wsr.cell(row=r, column=2, value=f"=COUNTIF({zak('B')},A{r})")
    for c, kol in zip((3, 4, 5, 6), ("D", "G", "I", "J")):
        wsr.cell(row=r, column=c, value=f"=SUMIF({zak('B')},$A{r},{zak(kol)})").number_format = LICZBA
    wsr.cell(row=r, column=7, value=f"=D{r}/C{r}")
    wsr.cell(row=r, column=8, value=f"=E{r}/C{r}")
    wsr.cell(row=r, column=9, value=f"=F{r}/C{r}")
    p0, p1 = R0 + 1 + 3 * i, R0 + 3 + 3 * i       # trzy wiersze danej serii w arkuszu Wskaźniki
    wsr.cell(row=r, column=10, value=f"=MIN({W}N{p0}:N{p1})")
    wsr.cell(row=r, column=11, value=f"=MAX({W}N{p0}:N{p1})")
    for c in range(7, 12):
        wsr.cell(row=r, column=c).number_format = PROC
    for c in range(7, 10):
        wsr.cell(row=r, column=c).fill = WYNIK
r = S0 + 4
wsr.cell(row=r, column=1, value="Razem").font = Font(bold=True)
wsr.cell(row=r, column=2, value=f"=SUM(B{S0 + 1}:B{S0 + 3})")
for c in range(3, 7):
    kl = "ABCDEF"[c - 1]
    wsr.cell(row=r, column=c, value=f"=SUM({kl}{S0 + 1}:{kl}{S0 + 3})").number_format = LICZBA
wsr.cell(row=r, column=7, value=f"=D{r}/C{r}").number_format = PROC
wsr.cell(row=r, column=8, value=f"=E{r}/C{r}").number_format = PROC
wsr.cell(row=r, column=9, value=f"=F{r}/C{r}").number_format = PROC
for c in range(1, 12):
    wsr.cell(row=r, column=c).font = Font(bold=True)
tabela(wsr, S0, r, 1, 11)
for c, szer in zip("ABCDEFGHIJK", (12, 11, 11, 12, 11, 13, 14, 13, 16, 14, 14)):
    wsr.column_dimensions[c].width = szer

wyk = BarChart()
wyk.type = "col"
wyk.grouping = "clustered"
wyk.style = 10
wyk.title = "ER i udostępnienia względem startów – serie (%)"
wyk.y_axis.title = "% startów"
wyk.x_axis.title = "Seria"
wyk.y_axis.number_format = "0%"
wyk.y_axis.scaling.min = 0
wyk.y_axis.majorGridlines = None
wyk.x_axis.delete = False
wyk.y_axis.delete = False
for kol, kolor in ((8, "4472C4"), (9, "ED7D31")):
    wyk.add_data(Reference(wsr, min_col=kol, min_row=S0, max_row=S0 + 3), titles_from_data=True)
    wyk.series[-1].graphicalProperties.solidFill = kolor
    wyk.series[-1].graphicalProperties.line.solidFill = kolor
wyk.set_categories(Reference(wsr, min_col=1, min_row=S0 + 1, max_row=S0 + 3))
wyk.dataLabels = DataLabelList(showVal=True, showCatName=False, showSerName=False, showLegendKey=False,
                               showPercent=False, showBubbleSize=False, showLeaderLines=False, numFmt="0.00%")
wyk.legend.position = "b"
wyk.gapWidth = 80
wyk.width, wyk.height = 18, 9
wsr.add_chart(wyk, "A11")

# ---------------------------------------------------------------- Wnioski
wn = wb.create_sheet("Wnioski")
wn.column_dimensions["A"].width = 30
wn.column_dimensions["B"].width = 105
wn["A1"] = "Wnioski"
wn["A1"].font = Font(bold=True, size=14)
WNIOSKI = [
    ("1. Wskaźniki dla materiałów", None),
    ("Liderzy metryk",
     "Osiągnięcie 95% długości: Tutorial 3, 35,00% (3 500 z 10 000 startów).\n"
     "ER względem startów: Tutorial 2, 9,24% (850 interakcji na 9 200 startów). Tutorial 3 jest tuż za nim (9,20%).\n"
     "Udostępnienia względem startów: Tutorial 3, 4,90% (490 udostępnień na 10 000 startów).\n"
     "Średni procent obejrzenia: Video 3, 60,00% (średnio 45 s z 75 s).\n"
     "Najwięcej startów ma Reels 3 (40 000), a najdłuższy średni czas Tutorial 3 (150 s)."),
    ("Wpływ długości filmu",
     "Tutorial 3 ma najdłuższy średni czas oglądania (150 s), ale to tylko 50,00% filmu, bo film trwa 300 s. "
     "Video 3 ogląda się średnio 45 s, ponad 3 razy krócej, a to 60,00% jego długości, czyli najwięcej ze wszystkich. "
     "W sekundach wygrywają długie filmy, a po przeliczeniu na procent długości ranking się odwraca."),
    ("Różne cechy oglądania",
     "Średni procent obejrzenia i osiągnięcie 95% mówią o czym innym. Video 3 ma najwyższy średni procent (60,00%), "
     "ale do 95% długości dociera tylko 20,00% startów. W Tutorialu 3 średnio ogląda się połowę filmu (50,00%), "
     "a prawie do końca dociera 35,00% startów. Wszystkie Video i Reels mają osiągnięcie 95% równe 20,00%."),
    ("2. Porównanie serii", None),
    ("Reels",
     "Najwięcej startów: 105 000, czyli 56% wszystkich startów (188 200). ER 4,57%, udostępnienia 1,94%, osiągnięcie 95% 20,00%. "
     "To seria, która daje skalę."),
    ("Tutorial",
     "Najmniej startów (27 700), ale najwyższe wskaźniki: ER 9,21%, udostępnienia 4,55%, osiągnięcie 95% 34,30%. "
     "Na 100 startów wypada ok. 9 interakcji i 4,5 udostępnienia, czyli 2 razy więcej interakcji niż w Reels i 3 razy więcej niż w Video."),
    ("Video",
     "55 500 startów, najniższe ER (2,97%) i udostępnienia (0,97%), osiągnięcie 95% 20,00%. "
     "Za to Video 3 ma najwyższy średni procent obejrzenia (60,00%)."),
    ("3. Dobór materiału do celu", None),
    ("Duża liczba startów",
     "Materiał: Reels 3.\n"
     "Główny KPI: liczba startów, 40 000 (najwięcej; o 5 000 więcej niż Reels 2 i prawie 2 razy więcej niż najlepsze Video, 22 000).\n"
     "Metryka pomocnicza: odsetek odtworzeń ≥3 s, 90,00% (36 000), więc starty to nie tylko przypadkowe kliknięcia."),
    ("Utrzymanie uwagi przez większą część filmu",
     "Materiał: Video 3.\n"
     "Główny KPI: średni procent obejrzenia, 60,00% (średnio 45 s z 75 s, najwięcej ze wszystkich materiałów).\n"
     "Metryka pomocnicza: osiągnięcie 95% długości, 20,00% (4 400 z 22 000 startów).\n"
     "Uwaga: jeśli ważne jest dotarcie do samego końca (np. wezwanie do działania na końcu filmu), lepszy jest Tutorial 3 z osiągnięciem 95% równym 35,00%."),
    ("Zachęcanie do udostępniania",
     "Materiał: Tutorial 3.\n"
     "Główny KPI: udostępnienia względem startów, 4,90% (490 udostępnień na 10 000 startów).\n"
     "Metryka pomocnicza: ER względem startów, 9,20%.\n"
     "Reels 3 ma więcej udostępnień w sztukach (780), ale przy 4 razy większej liczbie startów to tylko 1,95%."),
    ("Różnice między rankingami",
     "Liczby bezwzględne faworyzują Reels: mają najwięcej startów, więc i najwięcej interakcji (1 800) i udostępnień (780). "
     "Po podzieleniu przez starty prowadzą Tutoriale. Sekundy oglądania faworyzują długie filmy (Tutorial 3: 150 s), "
     "a procent obejrzenia krótkie (Video 3: 60,00%). Dlatego wybór materiału zależy od celu i od tego, który KPI do niego pasuje."),
    ("Pytanie końcowe", None),
    ("Czy tabela pokazuje, który materiał najlepiej sprzedaje?",
     "Nie. Tabela mierzy tylko oglądanie i interakcje, a nie sprzedaż. Brakuje: kliknięć w link lub przycisk i ich CTR, "
     "przejść do sklepu oznaczonych UTM, liczby zamówień i konwersji przypisanych do materiału, przychodu i wartości koszyka "
     "oraz kosztu produkcji i promocji (żeby policzyć ROAS albo koszt pozyskania klienta). Brakuje też liczby unikalnych odbiorców, "
     "bo starty to nie osoby, i danych dłuższych niż 7 dni, bo zakup może przyjść później. Wysokie zaangażowanie nie musi oznaczać "
     "sprzedaży: w zadaniu SCV najwięcej reakcji miał Reels, a najlepiej sprzedawał post z obrazem."),
]
r = 2
for etykieta, tekst in WNIOSKI:
    r += 1
    if tekst is None:
        r += 1
        k = wn.cell(row=r, column=1, value=etykieta)
        k.font = Font(bold=True, size=12)
        continue
    a = wn.cell(row=r, column=1, value=etykieta)
    b = wn.cell(row=r, column=2, value=tekst)
    a.font = Font(bold=True)
    a.alignment = Alignment(wrap_text=True, vertical="top")
    b.alignment = Alignment(wrap_text=True, vertical="top")
    a.border = b.border = RAMKA

wb.save(XLSX)
print("Zapisano", XLSX)
