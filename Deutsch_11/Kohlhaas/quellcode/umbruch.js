// Zeilenumbruch nach echter Schriftbreite (Carlito = metrisch gleich mit Calibri) – für Blocksatz mit festen Zeilennummern
const fontkit = require("fontkit");
const FONT = fontkit.openSync("/usr/share/fonts/truetype/crosextra/Carlito-Regular.ttf");
const breite = (s, pt) => FONT.layout(s).advanceWidth / FONT.unitsPerEm * pt;
function umbrechen(text, pt, maxPt) {
  const z = []; let a = "";
  for (const w of text.split(/\s+/).filter(Boolean)) {
    const probe = a ? a + " " + w : w;
    if (a && breite(probe, pt) > maxPt) { z.push(a); a = w; } else a = probe;
  }
  if (a) z.push(a);
  return z;
}
module.exports = { umbrechen, breite };
