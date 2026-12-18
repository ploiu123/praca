// Ćwiczenie „Metryki dla materiałów multimedialnych” – odpowiedzi w Wordzie.
// Uruchomienie: NODE_PATH=/opt/node22/lib/node_modules node raport.js   (wykresy z wykresy.py)
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, AlignmentType,
  LevelFormat, BorderStyle, ImageRun, ShadingType, Footer, PageNumber, VerticalAlign,
} = require("docx");

const KAT = __dirname;
const OUT = path.join(KAT, "Metryki_materialow_wideo.docx");
const FONT = "Calibri";
const SZARY = "595959";

// Materiał, długość (s), starty, ≥3 s, ≥50%, ≥95%, średni czas (s), interakcje, udostępnienia
const DANE = [
  ["Video 1", 90, 15000, 12000, 7500, 3000, 35, 450, 120],
  ["Video 2", 100, 18500, 14800, 9250, 3700, 40, 550, 180],
  ["Video 3", 75, 22000, 17600, 11000, 4400, 45, 650, 240],
  ["Tutorial 1", 240, 8500, 7000, 4800, 2800, 120, 780, 350],
  ["Tutorial 2", 280, 9200, 7600, 5520, 3200, 135, 850, 420],
  ["Tutorial 3", 300, 10000, 8200, 6000, 3500, 150, 920, 490],
  ["Reels 1", 30, 30000, 27000, 15000, 6000, 15, 1400, 580],
  ["Reels 2", 40, 35000, 31500, 17500, 7000, 18, 1600, 680],
  ["Reels 3", 40, 40000, 36000, 20000, 8000, 20, 1800, 780],
];
const SERIE = ["Video", "Tutorial", "Reels"];

// --- liczby ------------------------------------------------------------------------
const proc = (a, b) => Math.round((a / b) * 10000) / 100;          // procent z dwoma miejscami
const pl = (v) => v.toFixed(2).replace(".", ",") + "%";
const tys = (n) => String(n).replace(/\B(?=(\d{3})+(?!\d))/g, "\u00A0");
const godz = (v) => tys(Math.floor(v)) + "," + v.toFixed(2).split(".")[1];

const W = DANE.map(([m, dl, st, a3, a50, a95, sc, i, u]) => ({
  m, dl, st, sc, i, u,
  p95: proc(a95, st), er: proc(i, st), ud: proc(u, st), sr: proc(sc, dl),
  p3: proc(a3, st), p50: proc(a50, st), czas: Math.round((sc * st / 3600) * 100) / 100,
}));
const maks = (k) => Math.max(...W.map((w) => w[k]));
const S = SERIE.map((s) => {
  const r = DANE.filter((d) => d[0].startsWith(s));
  const suma = (k) => r.reduce((a, d) => a + d[k], 0);
  return { s, st: suma(2), a95: suma(5), i: suma(7), u: suma(8) };
});
const RAZEM = { s: "Razem", st: 0, a95: 0, i: 0, u: 0 };
S.forEach((x) => { RAZEM.st += x.st; RAZEM.a95 += x.a95; RAZEM.i += x.i; RAZEM.u += x.u; });

// --- klocki ------------------------------------------------------------------------
const t = (text, o = {}) => new TextRun({ text, font: FONT, ...o });
const p = (children, o = {}) => new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 110, line: 276 }, ...o, children: typeof children === "string" ? [t(children)] : children });
const h1 = (text) => new Paragraph({ keepNext: true, spacing: { before: 300, after: 110 }, children: [t(text, { bold: true, size: 26 })] });
const li = (children) => new Paragraph({ numbering: { reference: "kropki", level: 0 }, spacing: { after: 50, line: 276 }, children: typeof children === "string" ? [t(children)] : children });

let nrTabeli = 0, nrWykresu = 0;
const podpis = (text) => new Paragraph({ keepNext: true, alignment: AlignmentType.CENTER, spacing: { before: 150, after: 60 }, children: [t(text, { bold: true, size: 20 })] });
const zrodlo = () => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 40, after: 180 }, children: [t("Źródło: opracowanie własne na podstawie danych z ćwiczenia.", { italics: true, size: 18, color: SZARY })] });

// komórka: tekst albo { text, bold }
function tabela(tytul, naglowki, wiersze, widths, prawo = [], rozmiar = 19) {
  const linia = { style: BorderStyle.SINGLE, size: 4, color: "000000" };
  const ramka = { top: linia, bottom: linia, left: linia, right: linia };
  const komorka = (v, w, nag, pr) => {
    const c = typeof v === "object" ? v : { text: String(v) };
    return new TableCell({
      width: { size: w, type: WidthType.DXA },
      borders: ramka,
      shading: nag ? { type: ShadingType.CLEAR, fill: "D9E2F3", color: "auto" } : undefined,
      margins: { top: 45, bottom: 45, left: 70, right: 70 },
      verticalAlign: VerticalAlign.CENTER,
      children: [new Paragraph({ alignment: nag ? AlignmentType.CENTER : pr ? AlignmentType.RIGHT : AlignmentType.LEFT,
        children: [t(c.text, { bold: nag || c.bold, size: rozmiar })] })],
    });
  };
  nrTabeli += 1;
  return [
    podpis(`Tabela ${nrTabeli}. ${tytul}`),
    new Table({
      width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA },
      columnWidths: widths,
      rows: [
        new TableRow({ tableHeader: true, children: naglowki.map((n, i) => komorka(n, widths[i], true, false)) }),
        ...wiersze.map((w) => new TableRow({ cantSplit: true, children: w.map((v, i) => komorka(v, widths[i], false, prawo[i])) })),
      ],
    }),
    zrodlo(),
  ];
}

function wykres(plik, tytul, skala = 0.36) {
  const b = fs.readFileSync(path.join(KAT, plik));
  const w = b.readUInt32BE(16), h = b.readUInt32BE(20);
  nrWykresu += 1;
  return [
    podpis(`Wykres ${nrWykresu}. ${tytul}`),
    new Paragraph({ keepNext: true, alignment: AlignmentType.CENTER, children: [new ImageRun({ type: "png", data: b, transformation: { width: Math.round(w * skala), height: Math.round(h * skala) } })] }),
    zrodlo(),
  ];
}

// lider kolumny pogrubiony
const lid = (w, k, txt) => ({ text: txt, bold: w[k] === maks(k) });

// --- treść -------------------------------------------------------------------------
const tresc = [
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 40, after: 120 }, children: [t("Metryki dla materiałów multimedialnych", { bold: true, size: 32 })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 300 }, children: [t("Imiona i nazwiska: ............................................................................", { size: 22 })] }),

  p("Celem ćwiczenia było obliczenie wskaźników dla dziewięciu publikacji z trzech serii (Video, Tutorial i Reels), porównanie serii i wybranie materiału pasującego do celu kampanii. Obliczenia zrobiliśmy w Excelu, w pliku Metryki_materialow_wideo.xlsx. Wyniki podajemy w procentach z dokładnością do dwóch miejsc po przecinku."),
  p("Przyjęliśmy założenia z zadania:"),
  li("dane dotyczą pierwszych 7 dni od publikacji, tej samej platformy i ruchu organicznego,"),
  li("starty to rozpoczęte odtworzenia, a nie liczba osób, bo jedna osoba może włączyć film kilka razy,"),
  li("odtworzenia ≥3 s, ≥50% i ≥95% to grupy zagnieżdżone, więc tych kolumn nie sumujemy,"),
  li("udostępnienia są częścią interakcji,"),
  li("wskaźniki dla serii liczymy z sum liczników i mianowników, a nie jako średnią z procentów."),

  h1("1. Wskaźniki dla każdego materiału"),
  ...tabela("Wzory użyte w obliczeniach", ["Wskaźnik", "Wzór"], [
    ["Osiągnięcie 95% długości", "odtworzenia ≥95% / starty × 100%"],
    ["ER względem startów", "interakcje / starty × 100%"],
    ["Udostępnienia względem startów", "udostępnienia / starty × 100%"],
    ["Średni procent obejrzenia", "średni czas / długość filmu × 100%"],
  ], [3600, 5426]),
  ...tabela("Wskaźniki dla dziewięciu materiałów", ["Materiał", "Długość (s)", "Starty", "Osiągnięcie 95% długości", "ER względem startów", "Udostępnienia względem startów", "Średni procent obejrzenia"],
    W.map((w) => [w.m, String(w.dl), tys(w.st), lid(w, "p95", pl(w.p95)), lid(w, "er", pl(w.er)), lid(w, "ud", pl(w.ud)), lid(w, "sr", pl(w.sr))]),
    [1350, 1000, 1076, 1400, 1400, 1400, 1400], [false, true, true, true, true, true, true]),
  p("Pogrubione są najlepsze wyniki w każdej kolumnie."),
  p([t("Liderzy. ", { bold: true }), t("Najwyższe osiągnięcie 95% długości ma Tutorial 3 (35,00%), czyli 3 500 z 10 000 startów doszło prawie do końca filmu. Najwyższe ER ma Tutorial 2 (9,24%), a Tutorial 3 jest tuż za nim (9,20%). Najwięcej udostępnień na start ma Tutorial 3 (4,90%), a najwyższy średni procent obejrzenia Video 3 (60,00%). Najwięcej startów zebrał Reels 3 (40 000).")]),
  p([t("Długość filmu zmienia ocenę. ", { bold: true }), t("Tutorial 3 ma najdłuższy średni czas oglądania, aż 150 s, ale to tylko 50,00% filmu, bo film trwa 300 s. Video 3 jest oglądany średnio 45 s, czyli ponad 3 razy krócej, a mimo to jest to 60,00% jego długości i najlepszy wynik ze wszystkich. Gdybyśmy patrzyli tylko na sekundy, Video 3 byłby daleko za tutorialami. Podobnie Reels 1: średnio tylko 15 s, a obejrzana część filmu to też 50,00%.")]),
  p([t("Średni procent obejrzenia to nie to samo co dotarcie do końca. ", { bold: true }), t("Video 3 ma najwyższy średni procent obejrzenia (60,00%), ale do 95% długości dochodzi tylko 20,00% startów. W tutorialach jest odwrotnie: średnio ogląda się od 48,21% do 50,00% filmu, ale do końca dochodzi od 32,94% do 35,00% startów.")]),
  p("Policzyliśmy też trzy dodatkowe miary: jaka część startów trwała co najmniej 3 sekundy, ile doszło do połowy filmu i jaki był łączny czas oglądania (średni czas × starty)."),
  ...tabela("Dodatkowe miary oglądania", ["Materiał", "Odtworzenia ≥3 s / starty", "Odtworzenia ≥50% / starty", "Łączny czas oglądania (godz.)"],
    W.map((w) => [w.m, pl(w.p3), pl(w.p50), { text: godz(w.czas), bold: w.czas === maks("czas") }]),
    [2000, 2342, 2342, 2342], [false, true, true, true]),
  p("Reelsy najlepiej zatrzymują widza na pierwsze 3 sekundy (90,00% startów), a Video i tutoriale od 80,00% do 82,61%. Do połowy filmu najczęściej dochodzą tutoriale (od 56,47% do 60,00% startów). Największy łączny czas oglądania ma Tutorial 3: 416,67 godz., chociaż ma tylko 10 000 startów. Reels 3 przy 40 000 startów daje 222,22 godz."),

  h1("2. Porównanie trzech serii"),
  ...tabela("Sumy i wskaźniki dla serii", ["Seria", "Starty", "Odtworzenia ≥95%", "Interakcje", "Udostępnienia", "Osiągnięcie 95% długości", "ER względem startów", "Udostępnienia względem startów"],
    [...S, RAZEM].map((x) => {
      const b = x.s === "Razem";
      return [{ text: x.s, bold: true }, { text: tys(x.st), bold: b }, { text: tys(x.a95), bold: b }, { text: tys(x.i), bold: b }, { text: tys(x.u), bold: b },
        { text: pl(proc(x.a95, x.st)), bold: b }, { text: pl(proc(x.i, x.st)), bold: b }, { text: pl(proc(x.u, x.st)), bold: b }];
    }),
    [850, 950, 1250, 1000, 1400, 1150, 1100, 1326], [false, true, true, true, true, true, true, true], 18),
  p("Średniego procentu obejrzenia nie liczymy dla serii, bo zgodnie z poleceniem analizujemy go dla pojedynczych materiałów. W serii Video wynosi od 38,89% do 60,00%, w serii Tutorial od 48,21% do 50,00%, a w serii Reels od 45,00% do 50,00%."),
  ...wykres("wykres_er_udostepnienia.png", "ER i udostępnienia względem startów w seriach (%)"),
  p([t("Reels ", { bold: true }), t("mają najwięcej startów: 105 000, czyli 55,79% wszystkich startów. ER wynosi 4,57%, udostępnienia 1,94%, a osiągnięcie 95% 20,00%. Ta seria daje przede wszystkim zasięg.")]),
  p([t("Tutoriale ", { bold: true }), t("mają najmniej startów (27 700, czyli 14,72%), ale najlepsze wskaźniki: ER 9,21%, udostępnienia 4,55% i osiągnięcie 95% 34,30%. Mają też największy łączny czas oglądania, 1 045,00 godz., czyli więcej niż Video (626,39 godz.) i Reels (522,22 godz.).")]),
  p([t("Video ", { bold: true }), t("ma 55 500 startów (29,49%) i najsłabsze wyniki: ER 2,97%, udostępnienia 0,97% i osiągnięcie 95% 20,00%.")]),
  ...wykres("wykres_progi.png", "Jaka część startów dochodzi do progu (%)"),
  p("Na drugim wykresie widać, ile startów dochodzi do kolejnych progów. Reels mają najlepszy start (90,00% ogląda co najmniej 3 s), ale potem tracą widzów tak samo jak Video: do połowy dochodzi 50,00%, a do końca 20,00%. Tutoriale tracą najmniej: 58,92% dochodzi do połowy, a 34,30% prawie do końca."),

  h1("3. Dobór materiału do celu kampanii"),
  ...tabela("Wybrany materiał dla każdego celu", ["Cel", "Materiał", "Główny KPI", "Metryka pomocnicza"], [
    ["Duża liczba startów", { text: "Reels 3", bold: true }, "liczba startów: 40 000", "odtworzenia ≥3 s / starty: 90,00%"],
    ["Utrzymanie uwagi przez większą część filmu", { text: "Video 3", bold: true }, "średni procent obejrzenia: 60,00%", "osiągnięcie 95% długości: 20,00%"],
    ["Zachęcanie do udostępniania", { text: "Tutorial 3", bold: true }, "udostępnienia względem startów: 4,90%", "ER względem startów: 9,20%"],
  ], [2400, 1300, 2700, 2626]),
  p([t("Duża liczba startów: Reels 3. ", { bold: true }), t("Ma najwięcej startów, 40 000, czyli o 5 000 więcej niż Reels 2 i o 18 000 więcej niż najlepszy z serii Video (Video 3, 22 000). Do tego 90,00% startów trwa co najmniej 3 sekundy, więc to nie są przypadkowe kliknięcia.")]),
  p([t("Utrzymanie uwagi przez większą część filmu: Video 3. ", { bold: true }), t("Widzowie oglądają średnio 45 s z 75 s, czyli 60,00% filmu, najwięcej ze wszystkich materiałów. Do 95% długości dochodzi jednak tylko 20,00% startów. Jeśli zależałoby nam, żeby ludzie dotrwali do samego końca, np. bo na końcu jest link, lepszy byłby Tutorial 3 z wynikiem 35,00%.")]),
  p([t("Zachęcanie do udostępniania: Tutorial 3. ", { bold: true }), t("Na 10 000 startów przypada 490 udostępnień, czyli 4,90%, najwięcej ze wszystkich. ER wynosi 9,20%. Reels 3 ma więcej udostępnień w sztukach (780 wobec 490), ale w stosunku do startów to tylko 1,95%.")]),
  p([t("Różnice w rankingach. ", { bold: true }), t("Rankingi się różnią, bo jedne metryki to liczby, a inne wskaźniki. Reelsy wygrywają w liczbach, bo mają najwięcej startów, więc mają też najwięcej interakcji (1 800) i udostępnień (780). Po podzieleniu przez starty prowadzą tutoriale. Sekundy oglądania premiują długie filmy, a procent obejrzenia krótkie. W ER prowadzi Tutorial 2 (9,24%), ale Tutorial 3 jest tylko 0,04 punktu procentowego niżej (9,20%), więc to praktycznie remis.")]),

  h1("4. Czy tabela pozwala wskazać materiał, który najlepiej sprzedaje?"),
  p("Nie. W tabeli są tylko dane o oglądaniu i reakcjach, a nie ma żadnych danych o sprzedaży. To, że film dużo osób obejrzało albo udostępniło, nie znaczy, że ktoś po nim coś kupił. Żeby wskazać materiał, który najlepiej sprzedaje, potrzebowalibyśmy:"),
  li("kliknięć w link pod filmem i CTR,"),
  li("wejść do sklepu z linków oznaczonych UTM, żeby wiedzieć, z którego filmu ktoś przyszedł,"),
  li("liczby zakupów przypisanych do każdego filmu i przychodu z tych zakupów,"),
  li("kosztu przygotowania i promocji filmu, żeby policzyć ROAS albo koszt pozyskania klienta,"),
  li("liczby unikalnych odbiorców, bo starty to nie osoby,"),
  li("danych z dłuższego okresu niż 7 dni, bo zakup może przyjść później."),
  p("Widzieliśmy to już w zadaniu SCV: najwięcej reakcji miał tam Reels, a najlepiej sprzedawał post z obrazem. Duże zaangażowanie nie musi więc oznaczać sprzedaży."),
];

const stopka = new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 20 })] })] });

const doc = new Document({
  styles: { default: { document: { run: { font: FONT, size: 22 } } } },
  numbering: { config: [{ reference: "kropki", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] }] },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1418, bottom: 1418, left: 1440, right: 1440 } } }, footers: { default: stopka }, children: tresc }],
});

Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(OUT, buf); console.log("Zapisano", OUT); });
