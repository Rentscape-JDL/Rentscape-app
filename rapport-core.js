/* ============================================================
 * Rentscape — rapport-core.js
 * Bouwt het Word-rapport (docx-document) uit het dossier-model.
 * Gedeeld door de app (browser) en door json2docx.js (Node).
 *
 *   buildDocument(docx, D, A) → docx.Document
 *     docx : de docx-bibliotheek (browser: window.docx, Node: require("docx"))
 *     D    : dossier-model (dossier.json)
 *     A    : { logoFull:Uint8Array, logoBadge:Uint8Array,
 *              photos:{ [nr]:{data:Uint8Array,w,h} }, cover:{data,w,h}|null }
 * ============================================================ */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.RentscapeRapport = factory();
})(typeof self !== "undefined" ? self : this, function () {

/* JPEG-afmetingen lezen (werkt op Uint8Array/Buffer) */
function jpegSize(buf) {
  let i = 2;
  while (i < buf.length - 9) {
    if (buf[i] !== 0xFF) { i++; continue; }
    const m = buf[i + 1];
    if (m >= 0xC0 && m <= 0xCF && m !== 0xC4 && m !== 0xC8 && m !== 0xCC)
      return { h: (buf[i + 5] << 8) | buf[i + 6], w: (buf[i + 7] << 8) | buf[i + 8] };
    i += 2 + ((buf[i + 2] << 8) | buf[i + 3]);
  }
  return null;
}

function buildDocument(docx, D, A) {
const {
  Document, Packer, Paragraph, TextRun, ImageRun, Table, TableRow, TableCell,
  WidthType, AlignmentType, HeadingLevel, BorderStyle, ShadingType, PageBreak,
  Header, Footer, PageNumber, VerticalAlign, LevelFormat,
  convertMillimetersToTwip, TableOfContents,
} = docx;

// ---------- huisstijl ----------
const NAVY = "364F6B", COPPER = "B98572", GRAY = "6B7280", LIGHTGRAY = "E5E7EB";
const FONT = "Calibri";
const LOGO_FULL = A.logoFull, LOGO_BADGE = A.logoBadge;

const soortTitel = /einde/i.test(D.meta.soort || "") ? "Plaatsbeschrijving Einde Huur" : "Plaatsbeschrijving Aanvang Huur";
const PAND = `${D.meta.type}: ${D.meta.adres}, ${D.meta.gemeente}`;
const fotoByNr = {};
for (const p of D.photos || []) fotoByNr[p.nr] = p;

// ---------- helpers ----------
const t = (text, o = {}) => new TextRun({ text, font: FONT, size: 21, color: "333333", ...o });
const p = (ch, o = {}) => new Paragraph({ children: Array.isArray(ch) ? ch : [ch], ...o });
const spacer = (after = 120) => new Paragraph({ children: [], spacing: { after } });
const bulletP = txt => new Paragraph({
  numbering: { reference: "bullets", level: 0 }, spacing: { after: 40 }, children: [t(txt)] });
const heading1 = txt => new Paragraph({ heading: HeadingLevel.HEADING_1, spacing: { after: 240 },
  children: [new TextRun({ text: txt, font: FONT, bold: true, size: 44, color: NAVY })] });
const heading2 = txt => new Paragraph({ heading: HeadingLevel.HEADING_2, spacing: { before: 200, after: 160 },
  children: [new TextRun({ text: txt, font: FONT, bold: true, size: 30, color: NAVY })] });
const copperRule = () => new Paragraph({ spacing: { after: 260 },
  border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: COPPER } }, children: [] });
const NB = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noBorders = { top: NB, bottom: NB, left: NB, right: NB, insideHorizontal: NB, insideVertical: NB };
const CW = convertMillimetersToTwip(170);
const mm = convertMillimetersToTwip;

// foto's komen kant-en-klaar binnen: { data: Uint8Array, w, h } — nooit uitrekken
function mkImg(ph, maxW, maxH) {
  if (!ph || !ph.data) return null;
  let w = maxW, h = maxH;
  if (ph.w && ph.h) { const k = Math.min(maxW / ph.w, maxH / ph.h); w = Math.round(ph.w * k); h = Math.round(ph.h * k); }
  return new ImageRun({ type: "jpg", data: ph.data, transformation: { width: w, height: h } });
}
function imgRun(nr, w, h) { return mkImg(A.photos && A.photos[nr], w, h); }

// ---------- header & footer ----------
const pageHeader = () => new Header({ children: [
  p(new TextRun({ text: "Plaatsbeschrijving voor", font: FONT, size: 16, color: GRAY }),
    { alignment: AlignmentType.CENTER, spacing: { after: 60 } }),
  new Paragraph({ alignment: AlignmentType.CENTER,
    border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: LIGHTGRAY } },
    children: [new TextRun({ text: PAND, font: FONT, size: 16, color: GRAY })] }),
] });
function pageFooter() {
  const tbl = new Table({ width: { size: CW, type: WidthType.DXA },
    columnWidths: [mm(45), mm(65), mm(60)], borders: noBorders, rows: [new TableRow({ children: [
      new TableCell({ width: { size: mm(45), type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, borders: noBorders,
        children: [p(new ImageRun({ type: "png", data: LOGO_BADGE, transformation: { width: 95, height: 75 } }), { spacing: { after: 0 } })] }),
      new TableCell({ width: { size: mm(65), type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, borders: noBorders,
        children: [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 0 }, children: [
          new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 18, color: GRAY }),
          new TextRun({ text: " / ", font: FONT, size: 18, color: GRAY }),
          new TextRun({ children: [PageNumber.TOTAL_PAGES], font: FONT, size: 18, color: GRAY })] })] }),
      new TableCell({ width: { size: mm(60), type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, borders: noBorders,
        children: [
          p(new TextRun({ text: "Rentscape", font: FONT, size: 18, bold: true, color: NAVY }), { alignment: AlignmentType.RIGHT, spacing: { after: 0 } }),
          p(new TextRun({ text: "Schrijberg 91 · 9111 Belsele", font: FONT, size: 16, color: GRAY }), { alignment: AlignmentType.RIGHT, spacing: { after: 0 } }),
          p(new TextRun({ text: "BE 0800.271.675 · info@rentscape.be", font: FONT, size: 16, color: GRAY }), { alignment: AlignmentType.RIGHT, spacing: { after: 0 } }),
        ] }),
    ] })] });
  return new Footer({ children: [
    new Paragraph({ border: { top: { style: BorderStyle.SINGLE, size: 4, color: COPPER } }, spacing: { after: 60 }, children: [] }),
    tbl] });
}

// ---------- info-tabel ----------
function infoTable(rows) {
  const c1 = mm(70), c2 = mm(100);
  const B = { style: BorderStyle.SINGLE, size: 4, color: LIGHTGRAY };
  return new Table({ width: { size: CW, type: WidthType.DXA }, columnWidths: [c1, c2],
    borders: { top: B, bottom: B, left: B, right: B, insideHorizontal: B, insideVertical: B },
    rows: rows.map(([k, v]) => new TableRow({ children: [
      new TableCell({ width: { size: c1, type: WidthType.DXA }, shading: { type: ShadingType.CLEAR, fill: "F3F6F9" },
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        children: [p(new TextRun({ text: k, font: FONT, size: 20, bold: true, color: NAVY }), { spacing: { after: 0 } })] }),
      new TableCell({ width: { size: c2, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
        children: [p(t(String(v || "—"), { size: 20 }), { spacing: { after: 0 } })] }),
    ] })) });
}

// ---------- muurtabel ----------
function wallTable(walls) {
  const c1 = mm(38), c2 = mm(132);
  const B = { style: BorderStyle.SINGLE, size: 4, color: LIGHTGRAY };
  return new Table({ width: { size: CW, type: WidthType.DXA }, columnWidths: [c1, c2],
    borders: { top: B, bottom: B, left: NB, right: NB, insideHorizontal: B, insideVertical: NB },
    rows: walls.map(w => new TableRow({ children: [
      new TableCell({ width: { size: c1, type: WidthType.DXA }, margins: { top: 100, bottom: 100, left: 60, right: 120 },
        children: [
          p(new TextRun({ text: w.name, font: FONT, size: 21, bold: true, color: NAVY }), { spacing: { after: 20 } }),
          p(new TextRun({ text: w.photos && w.photos.length ? `Foto's: ${w.photos.join(", ")}` : "", font: FONT, size: 16, color: COPPER }), { spacing: { after: 0 } }),
        ] }),
      new TableCell({ width: { size: c2, type: WidthType.DXA }, margins: { top: 100, bottom: 100, left: 120, right: 60 },
        children: (w.bullets && w.bullets.length ? w.bullets : ["Geen opmerkingen"]).map(bulletP) }),
    ] })) });
}

// ---------- fotoraster ----------
function photoGrid(nrs) {
  const colW = mm(56.6); const rows = [];
  for (let i = 0; i < nrs.length; i += 3) {
    const cells = [];
    for (let j = 0; j < 3; j++) {
      const nr = nrs[i + j];
      if (nr != null && fotoByNr[nr]) {
        const kids = [p(new TextRun({ text: fotoByNr[nr].caption, font: FONT, size: 15, color: GRAY }), { spacing: { after: 60 } })];
        const im = imgRun(nr, 150, 200);
        if (im) kids.push(new Paragraph({ spacing: { after: 60 }, children: [im] }));
        cells.push(new TableCell({ width: { size: colW, type: WidthType.DXA },
          margins: { top: 60, bottom: 60, left: 60, right: 60 }, children: kids }));
      } else cells.push(new TableCell({ width: { size: colW, type: WidthType.DXA }, children: [spacer(0)] }));
    }
    rows.push(new TableRow({ children: cells, cantSplit: true }));
  }
  return new Table({ width: { size: CW, type: WidthType.DXA }, columnWidths: [colW, colW, colW], borders: noBorders, rows });
}

// ---------- opbouw ----------
const body = [];

// Titelblad
body.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 240 },
  children: [new ImageRun({ type: "png", data: LOGO_FULL, transformation: { width: 520, height: 247 } })] }));
body.push(p(new TextRun({ text: "P R O C E S - V E R B A A L", font: FONT, size: 24, color: COPPER, bold: true }), { alignment: AlignmentType.CENTER, spacing: { after: 60 } }));
body.push(p(new TextRun({ text: soortTitel, font: FONT, size: 48, bold: true, color: NAVY }), { alignment: AlignmentType.CENTER, spacing: { after: 100 } }));
body.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 220 },
  border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: COPPER } }, children: [] }));
body.push(p(new TextRun({ text: D.meta.adres, font: FONT, size: 32 }), { alignment: AlignmentType.CENTER, spacing: { after: 30 } }));
body.push(p(new TextRun({ text: D.meta.gemeente, font: FONT, size: 32 }), { alignment: AlignmentType.CENTER, spacing: { after: 220 } }));
// voorpaginafoto: eigen foto (D.cover); oudere exports zonder "cover" vallen terug op foto 1
const firstPhoto = ("cover" in D)
  ? (D.cover ? mkImg(A.cover, 360, 270) : null)
  : ((D.photos && D.photos[0]) ? imgRun(D.photos[0].nr, 320, 240) : null);
if (firstPhoto) body.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 220 }, children: [firstPhoto] }));
body.push(p(new TextRun({ text: `Type: ${D.meta.type}`, font: FONT, size: 26 }), { alignment: AlignmentType.CENTER, spacing: { after: 120 } }));
body.push(p(new TextRun({ text: `Datum van opmaak: ${D.meta.datumOpmaak || D.meta.datumBezoek}`, font: FONT, size: 21, color: GRAY }), { alignment: AlignmentType.CENTER, spacing: { after: 30 } }));
body.push(p(new TextRun({ text: `Opgesteld door: ${D.meta.opgesteldDoor}`, font: FONT, size: 21, color: GRAY }), { alignment: AlignmentType.CENTER, spacing: { after: 0 } }));
body.push(new Paragraph({ children: [new PageBreak()] }));

// Inhoudsopgave (automatisch veld)
body.push(heading1("Inhoudsopgave"), copperRule());
body.push(new TableOfContents("Inhoudsopgave", { hyperlink: true, headingStyleRange: "1-2" }));
body.push(p(new TextRun({ text: "Word vraagt bij het openen om de velden bij te werken — bevestig dit om de paginanummers in te vullen.", font: FONT, size: 16, italics: true, color: GRAY }), { spacing: { before: 200 } }));
body.push(new Paragraph({ children: [new PageBreak()] }));

// Inleiding
const aanvang = !/einde/i.test(D.meta.soort || "");
body.push(heading1("Inleiding"), copperRule());
body.push(p(new TextRun({ text: `PROCES-VERBAAL VAN PLAATSBESCHRIJVING ${aanvang ? "AANVANG" : "EINDE"} HUUR`, font: FONT, size: 22, bold: true, color: NAVY }), { spacing: { after: 200 } }));
[
  "Beide partijen gaan akkoord met het tegensprekelijk laten uitvoeren van een gedetailleerde plaatsbeschrijving, in gemeenschappelijk akkoord, om de toestand te laten vastleggen in dewelke de huurder het onroerend goed ontvangt en terug aan de eigenaar dient aan te bieden bij het einde van de huurovereenkomst, uitzondering gemaakt voor de schade welke te wijten zou zijn aan slijtage of aan overmacht. Dit conform de Federale bepalingen van Artikels 1728, 1730, 1731 en 1732 van het Burgerlijk Wetboek, gewijzigd bij de wetten van 01/11/1973, 29/12/1983 en 25/04/2007.",
  "De wetgeving rond het huren van een woning is een Gewestelijke bevoegdheid en wordt:",
].forEach(x => body.push(p(t(x), { spacing: { after: 160 }, alignment: AlignmentType.JUSTIFIED })));
[
  "In Vlaanderen (Vlaams Gewest) geregeld door het Vlaams Woninghuurdecreet van 09/11/2018, in werking getreden op 01/01/2019. De plaatsbeschrijving wordt gespecificeerd in Hoofdstuk II Artikel 9, Hoofdstuk IV Artikel 39 en Titel III Artikel 56 voor studentenhuisvesting.",
  "In Brussel (Brussels Hoofdstedelijk Gewest) geregeld door de Ordonnantie van 30/10/2017, in werking getreden op 01/01/2018, opgenomen in de Brusselse Huisvestingscode. De plaatsbeschrijving wordt gespecificeerd in Titel XI Hoofdstuk II Artikel 220 voor woninghuur, Titel XI Hoofdstuk V Artikel 261 voor medehuur en Titel XI Hoofdstuk IV Artikel 255 voor studentenwoninghuur.",
  "In Wallonië (Waals Gewest) geregeld door het Waals Decreet betreffende de woninghuurovereenkomst van 15/03/2018, in werking getreden op 01/09/2018. De plaatsbeschrijving wordt gespecificeerd in Hoofdstuk II Afdeling 7 met Artikels 27 en 28.",
].forEach(x => body.push(bulletP(x)));
body.push(spacer(120));
[
  `Overeenkomstig mijn opdracht heb ik mij ter plaatse begeven op datum van: ${D.meta.datumBezoek}. Het goed wordt beschouwd in goede staat van verhuring, behalve wat hierna expliciet wordt vermeld of anders wordt aangeduid. Al wat niet beschreven wordt in onderhavig rapport is te beschouwen als zijnde in goede staat. De beschrijving van de huidige staat is een gedetailleerde beschrijving van de staat waarin het onroerend goed zich op dat moment bevindt. Door deze gedetailleerde beschrijving kan de verantwoordelijkheid voor mogelijke schade objectief vastgesteld worden bij einde van de verhuring. De foto's zijn een verduidelijking van de bijhorende teksten.`,
  "Ik heb de verschillende lokalen bezocht in aanwezigheid van de partijen of voorzien van een mandaat op het voormelde adres zoals voorzien in het huurcontract. Beide partijen erkennen bij ondertekening dat het onroerend goed in de beschreven staat ter beschikking werd gesteld aan de huurder(s), door de verhuurder(s).",
  "Conform mijn opdracht heb ik geen onderzoek gedaan naar de staat van de basisconstructie en stabiliteit. Indien zekere gebreken of schadegevallen van constructieve aard vermeld worden is dit louter ter titel van inlichting zonder enige nadelige erkentenis van één der partijen. Wij zijn niet overgegaan tot de controle van het goed functioneren van de verschillende uitrustingen, zoals afvoerleidingen, leidingen, lichtpunten, kokers, waterput, riolering, TV, telefoon, elektrische huishoudapparaten in de keuken enz. Deze uitrustingen zullen beschouwd worden als in normale staat van onderhoud.",
  "Binnen de 14 dagen na ontvangst van het rapport kunnen beide partijen in voorkomend geval hierop hun opmerkingen formuleren. Dit kan via aangetekend schrijven geadresseerd aan Rentscape, Schrijberg 91, 9111 Belsele, of via het e-mailadres info@rentscape.be met vermelding van het adres van het gehuurde goed ter referentie. De opmerkingen zullen in een addendum toegevoegd worden aan het rapport en mee geregistreerd worden. Bij verdere vragen kan u contact opnemen via het e-mailadres info@rentscape.be.",
].forEach(x => body.push(p(t(x), { spacing: { after: 160 }, alignment: AlignmentType.JUSTIFIED })));
body.push(new Paragraph({ children: [new PageBreak()] }));

// Algemene bepalingen
body.push(heading1("Algemene Bepalingen"), copperRule());
body.push(p(new TextRun({ text: "BIJ CONVENTIE WORDT DE STRAATZIJDE DE NOORDMUUR GENOEMD", font: FONT, size: 22, bold: true, color: NAVY }), { spacing: { after: 200 } }));
[
  "De plaatsbeschrijving is een gedetailleerde beschrijving van de staat waarin een onroerend goed zich bevindt bij binnenkomst van de intredende huurder in het onroerend goed. Door de gedetailleerde beschrijving kan bij einde van de verhuring de verantwoordelijkheid voor mogelijke schade objectief vastgesteld worden. Indien de verhuurder desgevallend kan bewijzen dat de schade werd veroorzaakt door de huurder of een familielid moet de huurder de herstellingskosten betalen.",
  "Tenzij anders vermeld in de plaatsbeschrijving werd er geen specifiek onderzoek verricht naar de funderingstoestand van het beschreven onroerend goed. De toevoer- en afvoerleidingen, noch van gas of elektriciteit, noch deze van water en noch de leidingen van de riolering of verwarming werden onderzocht. Enkel de zichtbare schade van en/of aan de muren, plafonds en vloeren werd in deze plaatsbeschrijving opgenomen. Indien er meubels staan van huurder(s) en/of verhuurder(s) die oppervlakken aan het zicht onttrekken, dan kunnen deze oppervlakken niet opgenomen worden in de plaatsbeschrijving en worden zij in goede staat geacht. Er wordt geen melding gemaakt van openstaande verstekken aan de deur- en raambekleding en de normale afscheidingen bij de overgang van diverse bouwmaterialen. De eigenaars worden erop gewezen een controlebezoek aan te vragen indien het nodig blijkt als er werken worden uitgevoerd of als er bijkomende elementen een aanpassing van de plaatsbeschrijving vereisen. Alle beschreven afstanden en afmetingen zijn indicatief en werden naar het beste vermogen ingeschat.",
  "Onderstaande vaststellingen en opmerkingen werden in alle onpartijdigheid, neutraal en waarheidsgetrouw opgesteld onder voorbehoud van alle rechten en zonder enige nadelige erkentenis van de uitvoerder. De uitvoerder kan niet aansprakelijk gesteld worden voor het niet vermelden van zichtbare, ongekende noch verborgen gebreken.",
  "Tenzij anders overeengekomen dienen bij het einde van de huurovereenkomst alle ruimtes in het gehuurde goed toegankelijk, leeg en proper te zijn. Eventuele schoonmaakkosten en kosten om de goederen die eigendom zijn van de huurder te verwijderen zijn ten laste van de huurder.",
  "Deze plaatsbeschrijving wordt op een digitale manier opgesteld en beheerd. Alle digitale foto's die de vaststellingen detailleren, maken er integraal deel van uit, kunnen worden uitvergroot en bij eventuele betwisting dienstdoen als bewijs.",
  "Graag verwijzen wij u naar uw huurcontract waar vermeld staat wat u als huurder wel en niet kan doen met uw gehuurd onroerend goed. Bij vragen raden wij u aan contact op te nemen met uw verhuurder.",
].forEach(x => body.push(p(t(x), { spacing: { after: 160 }, alignment: AlignmentType.JUSTIFIED })));
body.push(heading2("Het Onroerend Goed"));
body.push(infoTable([
  ["Type onroerend goed", D.meta.type],
  ["Aard van de opdracht", `Plaatsbeschrijving bij ${aanvang ? "aanvang" : "einde"} van een huurovereenkomst`],
  ["Weersgesteldheid", D.meta.weer],
  ["Waren de lokalen gemeubeld?", D.meta.gemeubeld],
  ["De huurovereenkomst dateert van", D.meta.contractDatum],
  ["De huurovereenkomst gaat in vanaf", D.meta.contractIngang],
]));
body.push(new Paragraph({ children: [new PageBreak()] }));

// Interieur — standaardafwerking
body.push(heading1("Interieur"), copperRule());
body.push(p(t("Onderstaande afwerkingen gelden als standaard voor alle ruimtes, tenzij anders vermeld in de beschrijving per ruimte. Waar in dit verslag \u201Czoals standaard omschreven\u201D staat, wordt naar deze tabel verwezen."), { spacing: { after: 200 }, alignment: AlignmentType.JUSTIFIED }));
body.push(infoTable((D.standaard || []).filter(s => s.text).map(s => [s.label, s.text])));
body.push(new Paragraph({ children: [new PageBreak()] }));

// Ruimtes
for (const r of D.rooms || []) {
  body.push(heading2(r.title));
  if (r.intro && r.intro.length) {
    body.push(p(new TextRun({ text: "Algemene opmerking", font: FONT, size: 21, bold: true, color: COPPER }), { spacing: { after: 60 } }));
    r.intro.forEach(b => body.push(bulletP(b)));
    body.push(spacer(120));
  }
  const walls = r.elements.filter(e => (e.bullets && e.bullets.length) || (e.photos && e.photos.length));
  if (walls.length) body.push(wallTable(walls));
  const nrs = r.elements.flatMap(e => e.photos || []);
  if (nrs.length) {
    body.push(new Paragraph({ children: [new PageBreak()] }));
    body.push(heading2(`Foto's ${r.title}`));
    body.push(photoGrid(nrs));
  }
  body.push(new Paragraph({ children: [new PageBreak()] }));
}

// Exterieur
if ((D.exterieur || []).length) {
  body.push(heading1("Exterieur"), copperRule());
  body.push(wallTable(D.exterieur.map(e => ({ name: e.name, photos: e.photos, bullets: e.bullets }))));
  const nrs = D.exterieur.flatMap(e => e.photos || []);
  if (nrs.length) {
    body.push(new Paragraph({ children: [new PageBreak()] }));
    body.push(heading2("Foto's Exterieur details"));
    body.push(photoGrid(nrs));
  }
  body.push(new Paragraph({ children: [new PageBreak()] }));
}

// Meters
if ((D.meters || []).length) {
  body.push(heading1("Meters"), copperRule());
  body.push(p(t("De meterstanden werden fotografisch vastgelegd op datum van het plaatsbezoek. De foto's gelden als bewijs van de meterstanden bij aanvang van de huurovereenkomst."), { spacing: { after: 200 }, alignment: AlignmentType.JUSTIFIED }));
  body.push(infoTable(D.meters.map(m => [m.label, m.value])));
  const nrs = D.meters.flatMap(m => m.photos || []);
  if (nrs.length) { body.push(spacer(200)); body.push(photoGrid(nrs)); }
  body.push(new Paragraph({ children: [new PageBreak()] }));
}

// Handtekeningen
body.push(heading1("Handtekeningen"), copperRule());
const nFotos = (D.photos || []).length;
body.push(p(t(`Dit proces-verbaal, met inbegrip van alle foto's (${nFotos} foto's), is opgemaakt door ${D.meta.opgesteldDoor} op datum van ${D.meta.datumOpmaak || D.meta.datumBezoek}, om te laten dienen en te gelden als naar recht. De ondergetekenden tekenen voor akkoord met deze beschrijving welke aldus tegensprekelijk werd opgesteld.`), { spacing: { after: 160 }, alignment: AlignmentType.JUSTIFIED }));
body.push(p(t("Ik verklaar in eer en geweten, nauwgezet en eerlijk mijn opdracht te hebben uitgevoerd."), { spacing: { after: 120 } }));
body.push(p(new TextRun({ text: "Voor akkoord,", font: FONT, size: 21, bold: true, color: NAVY }), { spacing: { after: 300 } }));
const c = mm(85);
const B2 = { style: BorderStyle.SINGLE, size: 4, color: LIGHTGRAY };
const sigCell = (title, party) => new TableCell({
  width: { size: c, type: WidthType.DXA }, margins: { top: 120, bottom: 120, left: 120, right: 120 },
  borders: { top: B2, bottom: B2, left: B2, right: B2 },
  children: [
    p(new TextRun({ text: title, font: FONT, size: 22, bold: true, color: NAVY }), { spacing: { after: 80 } }),
    p(t(party.naam || "—", { size: 20 }), { spacing: { after: 20 } }),
    p(t(party.adres1 || "", { size: 20 }), { spacing: { after: 20 } }),
    p(t(party.adres2 || "", { size: 20 }), { spacing: { after: 20 } }),
    spacer(500),
    p(new TextRun({ text: "(datum en handtekening)", font: FONT, size: 18, italics: true, color: GRAY }), { spacing: { after: 0 } }),
  ] });
body.push(new Table({ width: { size: CW, type: WidthType.DXA }, columnWidths: [c, c], borders: noBorders,
  rows: [new TableRow({ children: [sigCell("Verhuurder", D.partijen.verhuurder), sigCell("Huurder", D.partijen.huurder)] })] }));
body.push(spacer(300));
body.push(p(new TextRun({ text: `Opgemaakt door ${D.meta.opgesteldDoor} — Rentscape · Schrijberg 91, 9111 Belsele · BE 0800.271.675 · info@rentscape.be`, font: FONT, size: 18, color: GRAY }), { alignment: AlignmentType.CENTER }));

// ---------- document ----------
const doc = new Document({
  creator: "Rentscape",
  title: `${soortTitel} – ${D.meta.adres}, ${D.meta.gemeente}`,
  features: { updateFields: true },
  numbering: { config: [{ reference: "bullets", levels: [{
    level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
    style: { paragraph: { indent: { left: 280, hanging: 200 } }, run: { color: COPPER } } }] }] },
  styles: { default: { document: { run: { font: FONT, size: 21, color: "333333" } } } },
  sections: [{
    properties: { page: { margin: { top: mm(22), bottom: mm(26), left: mm(20), right: mm(20) } }, titlePage: true },
    headers: { default: pageHeader(), first: new Header({ children: [] }) },
    footers: { default: pageFooter(), first: pageFooter() },
    children: body,
  }],
});
return doc;
}

return { buildDocument, jpegSize };
});
