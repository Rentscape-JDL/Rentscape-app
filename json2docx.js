/* ============================================================
 * Rentscape — json2docx.js  (Node-versie, voor op de pc)
 * Zet een export van de Rentscape-app om naar het Word-rapport.
 * LET OP: de app zelf kan dit nu ook rechtstreeks (knop "Word-rapport").
 *
 * Gebruik:
 *   1. Pak de export-ZIP uit (dossier.json + map "fotos/")
 *   2. npm install docx          (eenmalig, Node.js ≥ 18 vereist)
 *   3. node json2docx.js <map-met-export> [uitvoer.docx]
 *
 * Vereist in dezelfde map: rapport-core.js, logo_full.png en logo_badge.png
 * ============================================================ */
const fs = require("fs");
const path = require("path");
const docx = require("docx");
const { buildDocument, jpegSize } = require("./rapport-core.js");

const inDir = process.argv[2];
if (!inDir || !fs.existsSync(path.join(inDir, "dossier.json"))) {
  console.error("Gebruik: node json2docx.js <map-met-dossier.json> [uitvoer.docx]");
  process.exit(1);
}
const D = JSON.parse(fs.readFileSync(path.join(inDir, "dossier.json"), "utf8"));
const outFile = process.argv[3] ||
  `Plaatsbeschrijving_${(D.meta.adres || "rapport").replace(/[^\w\- ]+/g, "").replace(/\s+/g, "_")}.docx`;

function loadPhoto(rel) {
  const f = path.join(inDir, rel);
  if (!fs.existsSync(f)) return null;
  const data = fs.readFileSync(f);
  const s = jpegSize(data) || {};
  return { data, w: s.w, h: s.h };
}
const A = {
  logoFull: fs.readFileSync(path.join(__dirname, "logo_full.png")),
  logoBadge: fs.readFileSync(path.join(__dirname, "logo_badge.png")),
  photos: {},
  cover: D.cover ? loadPhoto(D.cover) : null,
};
for (const p of D.photos || []) A.photos[p.nr] = loadPhoto(p.file);

docx.Packer.toBuffer(buildDocument(docx, D, A)).then(buf => {
  fs.writeFileSync(outFile, buf);
  console.log(`✔ Rapport aangemaakt: ${outFile} (${(buf.length / 1e6).toFixed(1)} MB, ${(D.photos || []).length} foto's)`);
});
