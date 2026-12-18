// Ćwiczenie „Metryki dla materiałów multimedialnych” – odpowiedzi w Wordzie, prostym językiem.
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
const h1 = (text) => new Paragraph({ keepNext: true, spacing: { before: 320, after: 110 }, children: [t(text, { bold: true, size: 26 })] });
const h2 = (text) => new Paragraph({ keepNext: true, spacing: { before: 200, after: 80 }, children: [t(text, { bold: true, size: 23 })] });
const li = (children) => new Paragraph({ numbering: { reference: "kropki", level: 0 }, spacing: { after: 50, line: 276 }, children: typeof children === "string" ? [t(children)] : children });
const B = (x) => t(x, { bold: true });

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

const lid = (w, k, txt) => ({ text: txt, bold: w[k] === maks(k) });

// --- treść -------------------------------------------------------------------------
const tresc = [
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 40, after: 120 }, children: [t("Metryki dla materiałów multimedialnych", { bold: true, size: 32 })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 300 }, children: [t("Imiona i nazwiska: ............................................................................", { size: 22 })] }),

  h1("O co chodzi w zadaniu"),
  p("Mamy 9 filmów z trzech serii: Video, Tutorial i Reels. Dla każdego filmu liczymy 4 wskaźniki, potem porównujemy całe serie, a na końcu wybieramy film do konkretnego celu kampanii. Obliczenia są w Excelu (plik Metryki_materialow_wideo.xlsx). Wszystkie wyniki podajemy w procentach z dwoma miejscami po przecinku."),
  p("Kilka zasad z zadania, o których trzeba pamiętać:"),
  li([B("Start to nie osoba. "), t("Start to włączenie filmu. Jedna osoba może włączyć film kilka razy, więc 15 000 startów nie znaczy 15 000 ludzi.")]),
  li([B("Kolumn z progami nie dodajemy. "), t("Odtworzenie, które doszło do 95% filmu, wcześniej przeszło też przez 3 sekundy i przez połowę. Gdybyśmy te kolumny dodali, to samo odtworzenie policzylibyśmy kilka razy.")]),
  li([B("Udostępnienia są częścią interakcji. "), t("Interakcje to polubienia, komentarze, zapisy i udostępnienia razem.")]),
  li([B("Wszystkie dane są z pierwszych 7 dni, "), t("z tej samej platformy i bez płatnej reklamy, więc filmy można ze sobą porównywać.")]),

  h1("1. Wskaźniki dla każdego filmu"),
  p("Każdy wskaźnik to proste dzielenie: coś dzielimy przez liczbę startów (albo przez długość filmu) i wynik pokazujemy w procentach. Poniżej każdy wzór z przykładem dla filmu Video 1."),
  ...tabela("Cztery wskaźniki: co znaczą i jak je liczymy", ["Wskaźnik", "Wzór", "Co to znaczy po ludzku", "Przykład: Video 1"], [
    [{ text: "Osiągnięcie 95% długości", bold: true }, "odtworzenia ≥95% / starty", "ile startów na 100 dochodzi prawie do końca filmu", "3 000 / 15 000 = 20,00%, czyli co piąty start"],
    [{ text: "ER względem startów", bold: true }, "interakcje / starty", "ile reakcji (polubień, komentarzy, zapisów, udostępnień) przypada na 100 startów", "450 / 15 000 = 3,00%, czyli 3 reakcje na 100 startów"],
    [{ text: "Udostępnienia względem startów", bold: true }, "udostępnienia / starty", "ile razy film udostępniono na 100 startów", "120 / 15 000 = 0,80%, czyli 0,80 udostępnienia na 100 startów"],
    [{ text: "Średni procent obejrzenia", bold: true }, "średni czas / długość filmu", "jaką część filmu ogląda przeciętnie jeden start", "35 s / 90 s = 38,89%, czyli trochę ponad 1/3 filmu"],
  ], [1900, 1800, 2700, 2626], [], 18),
  ...tabela("Wyniki dla 9 filmów (pogrubione = najlepszy wynik w kolumnie)", ["Film", "Długość (s)", "Starty", "Osiągnięcie 95% długości", "ER względem startów", "Udostępnienia względem startów", "Średni procent obejrzenia"],
    W.map((w) => [w.m, String(w.dl), tys(w.st), lid(w, "p95", pl(w.p95)), lid(w, "er", pl(w.er)), lid(w, "ud", pl(w.ud)), lid(w, "sr", pl(w.sr))]),
    [1350, 1000, 1076, 1400, 1400, 1400, 1400], [false, true, true, true, true, true, true]),

  h2("Kto wygrywa w czym"),
  li([B("Najwięcej startów: "), t("Reels 3, 40 000.")]),
  li([B("Najwięcej dochodzi do końca: "), t("Tutorial 3, 35,00% (3 500 z 10 000 startów).")]),
  li([B("Najwyższe ER: "), t("Tutorial 2, 9,24%. Tutorial 3 jest tuż za nim (9,20%).")]),
  li([B("Najwięcej udostępnień na start: "), t("Tutorial 3, 4,90%.")]),
  li([B("Największa część filmu obejrzana: "), t("Video 3, 60,00%.")]),

  h2("Uwaga na długość filmu"),
  p("Długi film zawsze będzie miał więcej sekund oglądania niż krótki, nawet jeśli ludzie szybko z niego wychodzą. Dlatego sekundy trzeba podzielić przez długość filmu. Widać to dobrze na trzech filmach:"),
  ...tabela("Ten sam średni procent przy bardzo różnym czasie", ["Film", "Długość (s)", "Średni czas (s)", "Średni procent obejrzenia"], [
    ["Tutorial 3", "300", "150", "50,00%"],
    ["Video 3", "75", "45", { text: "60,00%", bold: true }],
    ["Reels 1", "30", "15", "50,00%"],
  ], [2500, 2100, 2100, 2326], [false, true, true, true]),
  p("Tutorial 3 jest oglądany średnio 150 sekund, czyli najdłużej, ale to tylko połowa filmu. Video 3 jest oglądany tylko 45 sekund, ale to 60,00% filmu, najwięcej ze wszystkich. Gdybyśmy patrzyli tylko na sekundy, Video 3 wyglądałby słabo, a po uwzględnieniu długości jest najlepszy."),

  h2("Średni procent to nie to samo co dotarcie do końca"),
  p("Te dwa wskaźniki brzmią podobnie, ale mówią o czym innym. Średni procent mówi, jaką część filmu ogląda przeciętny start. Osiągnięcie 95% mówi, ile startów dotrwało prawie do końca. Video 3 ma najlepszy średni procent (60,00%), ale do końca dochodzi tylko 20,00% startów. W Tutorialu 3 średnio ogląda się połowę filmu, ale do końca dochodzi aż 35,00% startów."),

  h2("Dodatkowe miary"),
  p("Dla pełniejszego obrazu policzyliśmy jeszcze, ile startów trwało co najmniej 3 sekundy (czy film „złapał” widza), ile doszło do połowy filmu i ile godzin w sumie oglądano każdy film (średni czas × starty / 3600)."),
  ...tabela("Dodatkowe miary oglądania", ["Film", "Odtworzenia ≥3 s / starty", "Odtworzenia ≥50% / starty", "Łączny czas oglądania (godz.)"],
    W.map((w) => [w.m, pl(w.p3), pl(w.p50), { text: godz(w.czas), bold: w.czas === maks("czas") }]),
    [2000, 2342, 2342, 2342], [false, true, true, true]),
  p("Reelsy najlepiej łapią widza na początku: 90,00% startów trwa co najmniej 3 sekundy. Najwięcej godzin oglądania ma Tutorial 3 (416,67 godz.), chociaż ma tylko 10 000 startów, bo jest długi i ludzie go oglądają."),

  h1("2. Porównanie trzech serii"),
  p("Wynik serii liczymy tak: najpierw dodajemy liczby z trzech filmów, a dopiero potem dzielimy. Na przykład ER serii Video:"),
  p([B("(450 + 550 + 650) / (15 000 + 18 500 + 22 000) = 1 650 / 55 500 = 2,97%")], { alignment: AlignmentType.CENTER }),
  p("Nie liczymy zwykłej średniej z trzech procentów, bo filmy mają różną liczbę startów i każdy start powinien ważyć tyle samo."),
  ...tabela("Sumy i wskaźniki dla serii", ["Seria", "Starty", "Odtworzenia ≥95%", "Interakcje", "Udostępnienia", "Osiągnięcie 95% długości", "ER względem startów", "Udostępnienia względem startów"],
    [...S, RAZEM].map((x) => {
      const b = x.s === "Razem";
      return [{ text: x.s, bold: true }, { text: tys(x.st), bold: b }, { text: tys(x.a95), bold: b }, { text: tys(x.i), bold: b }, { text: tys(x.u), bold: b },
        { text: pl(proc(x.a95, x.st)), bold: b }, { text: pl(proc(x.i, x.st)), bold: b }, { text: pl(proc(x.u, x.st)), bold: b }];
    }),
    [850, 950, 1250, 1000, 1400, 1150, 1100, 1326], [false, true, true, true, true, true, true, true], 18),
  ...wykres("wykres_er_udostepnienia.png", "ER i udostępnienia względem startów w seriach (%)"),
  li([B("Reels: "), t("dużo widzów, średnie zaangażowanie. Mają 105 000 startów, czyli 55,79% wszystkich. ER 4,57%, udostępnienia 1,94%.")]),
  li([B("Tutorial: "), t("mało widzów, ale bardzo zaangażowanych. Tylko 27 700 startów, ale ER 9,21% i udostępnienia 4,55%, czyli najwięcej. Do tego najwięcej godzin oglądania: 1 045,00 godz.")]),
  li([B("Video: "), t("wypada najsłabiej. 55 500 startów, ER 2,97%, udostępnienia 0,97%.")]),
  p("Średniego procentu obejrzenia nie liczymy dla całej serii, bo zadanie każe go oceniać dla pojedynczych filmów. W serii Video wynosi od 38,89% do 60,00%, w serii Tutorial od 48,21% do 50,00%, a w serii Reels od 45,00% do 50,00%."),
  ...wykres("wykres_progi.png", "Jaka część startów dochodzi do progu (%)"),
  p("Ten wykres pokazuje, ilu widzów „zostaje” na kolejnych etapach filmu. Reelsy mają najlepszy początek (90,00% ogląda co najmniej 3 sekundy), ale potem tracą widzów tak samo jak Video: do połowy dochodzi 50,00%, a do końca 20,00%. Tutoriale tracą widzów najwolniej: do połowy dochodzi 58,92%, a do końca 34,30%."),

  h1("3. Który film do jakiego celu"),
  p("Do każdego celu wybieramy jeden film. Główny KPI to liczba, po której oceniamy, czy cel się udał. Metryka pomocnicza to druga liczba, która sprawdza, czy wynik jest naprawdę dobry."),
  ...tabela("Wybrany film dla każdego celu", ["Cel", "Film", "Główny KPI", "Metryka pomocnicza"], [
    ["Dużo startów", { text: "Reels 3", bold: true }, "liczba startów: 40 000", "odtworzenia ≥3 s / starty: 90,00%"],
    ["Ludzie oglądają większą część filmu", { text: "Video 3", bold: true }, "średni procent obejrzenia: 60,00%", "osiągnięcie 95% długości: 20,00%"],
    ["Ludzie udostępniają film", { text: "Tutorial 3", bold: true }, "udostępnienia względem startów: 4,90%", "ER względem startów: 9,20%"],
  ], [2400, 1300, 2700, 2626]),
  p([B("Dużo startów: Reels 3. "), t("Ma najwięcej startów ze wszystkich, 40 000. To o 5 000 więcej niż Reels 2 i o 18 000 więcej niż najlepszy film Video (22 000). Do tego 90,00% startów trwa co najmniej 3 sekundy, więc ludzie nie wyłączają go od razu.")]),
  p([B("Większa część filmu: Video 3. "), t("Widz ogląda średnio 45 sekund z 75, czyli 60,00% filmu. To najlepszy wynik ze wszystkich. Słabszą stroną jest to, że do samego końca dochodzi tylko 20,00% startów. Gdyby na końcu filmu był ważny link albo hasło, lepiej wybrać Tutorial 3, bo tam do końca dochodzi 35,00% startów.")]),
  p([B("Udostępnianie: Tutorial 3. "), t("Na 10 000 startów ma 490 udostępnień, czyli 4,90%. Ma też wysokie ER, 9,20%. Reels 3 ma więcej udostępnień w sztukach (780), ale ma też 4 razy więcej startów, więc na 100 startów wychodzi mu tylko 1,95%.")]),
  h2("Dlaczego rankingi się różnią"),
  li([B("Liczby a procenty. "), t("Reelsy mają najwięcej startów, więc wygrywają w liczbach (najwięcej interakcji: 1 800, i udostępnień: 780). Gdy podzielimy przez starty, wygrywają tutoriale.")]),
  li([B("Sekundy a procent filmu. "), t("W sekundach wygrywają długie filmy (Tutorial 3: 150 s), a w procencie filmu krótsze (Video 3: 60,00%).")]),
  li([B("Prawie remis w ER. "), t("Tutorial 2 ma 9,24%, a Tutorial 3 9,20%. Różnica to tylko 0,04 punktu procentowego, czyli praktycznie tyle samo.")]),

  h1("4. Czy tabela pokazuje, który film najlepiej sprzedaje?"),
  p([B("Nie. "), t("W tabeli są tylko dane o oglądaniu i reakcjach. Nie ma tam ani jednej informacji o sprzedaży. To, że ktoś obejrzał albo polubił film, nie znaczy, że coś kupił. Żeby wskazać film, który najlepiej sprzedaje, potrzebowalibyśmy:")]),
  li("ile osób kliknęło link pod filmem (i CTR),"),
  li("ile osób weszło z tego linku do sklepu (linki oznaczone UTM),"),
  li("ile było zakupów po każdym filmie i za ile,"),
  li("ile kosztował film i jego promocja, żeby policzyć, czy się opłacił (ROAS),"),
  li("ile było różnych osób, bo starty to nie ludzie,"),
  li("danych z dłuższego czasu niż 7 dni, bo ktoś może kupić później."),
  p("Widzieliśmy to już w zadaniu SCV: najwięcej reakcji miał tam Reels, a najlepiej sprzedawał zwykły post z obrazem."),

  h1("Słowniczek"),
  ...tabela("Trudniejsze słowa z zadania", ["Słowo", "Co znaczy"], [
    [{ text: "Start", bold: true }, "jedno włączenie filmu (ta sama osoba może mieć kilka startów)"],
    [{ text: "Interakcja", bold: true }, "reakcja na film: polubienie, komentarz, zapis albo udostępnienie"],
    [{ text: "ER (engagement rate)", bold: true }, "współczynnik zaangażowania: ile interakcji przypada na 100 startów"],
    [{ text: "KPI", bold: true }, "najważniejsza liczba, po której oceniamy, czy cel kampanii się udał"],
    [{ text: "Metryka pomocnicza", bold: true }, "druga liczba, która uzupełnia KPI i pokazuje, czy wynik jest naprawdę dobry"],
    [{ text: "Punkt procentowy (p.p.)", bold: true }, "różnica między dwoma procentami, np. 9,24% − 9,20% = 0,04 p.p."],
    [{ text: "UTM", bold: true }, "dopisek w linku, dzięki któremu sklep wie, z którego filmu ktoś przyszedł"],
    [{ text: "ROAS", bold: true }, "ile złotych sprzedaży daje 1 zł wydany na reklamę"],
  ], [2600, 6426]),
];

const stopka = new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 20 })] })] });

const doc = new Document({
  styles: { default: { document: { run: { font: FONT, size: 22 } } } },
  numbering: { config: [{ reference: "kropki", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] }] },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1418, bottom: 1418, left: 1440, right: 1440 } } }, footers: { default: stopka }, children: tresc }],
});

Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(OUT, buf); console.log("Zapisano", OUT); });
