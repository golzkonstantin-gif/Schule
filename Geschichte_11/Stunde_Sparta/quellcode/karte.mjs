// Karte „Wo liegt Sparta?“: Küstenlinien aus Natural Earth (world-atlas, land-10m), Projektion Mercator, Ausschnitt Griechenland/Ägäis.
// Aufruf: node karte.mjs <node_modules-Pfad> <ausgabe.svg>. Tintensparend: Land weiß mit Kontur, Meer leicht getönt nur in der Bildschirmfassung.
import fs from "fs";
import path from "path";
const [, , NM, OUT] = process.argv;
const topo = JSON.parse(fs.readFileSync(path.join(NM, "world-atlas/land-10m.json")));
const { feature } = await import(path.join(NM, "topojson-client/src/index.js"));
const d3 = await import(path.join(NM, "d3-geo/src/index.js"));
const landAll = feature(topo, topo.objects.land);
// nur Landflächen in der Nähe behalten (sonst füllen z. B. Antarktis oder Eurasien nach dem Zuschneiden die ganze Fläche)
const geom = landAll.features ? landAll.features[0].geometry : landAll.geometry;
const nah = poly => poly[0].some(([lon, lat]) => lon > 18 && lon < 30 && lat > 34 && lat < 42);
const land = { type: "Feature", geometry: { type: "MultiPolygon", coordinates: geom.coordinates.filter(nah) } };
const W = 1600, H = 1000;
const bbox = { type: "Feature", geometry: { type: "Polygon", coordinates: [[[20.9, 36.25], [20.9, 38.85], [24.9, 38.85], [24.9, 36.25], [20.9, 36.25]]] } };
const proj = d3.geoMercator().fitSize([W, H], bbox).clipExtent([[0, 0], [W, H]]);
const clip = d3.geoClipRectangle(0, 0, W, H);
const pathGen = d3.geoPath(proj);
const P = (lon, lat) => proj([lon, lat]);
const orte = [
  { n: "Athen", lon: 23.73, lat: 37.98, dx: 24, dy: -10, big: true },
  { n: "Sparta", lon: 22.43, lat: 37.07, dx: 24, dy: 20, big: true, terra: true },
  { n: "Korinth", lon: 22.93, lat: 37.91, dx: -170, dy: -16 },
];
const gebiete = [
  { n: "Lakonien", lon: 22.62, lat: 36.72, terra: true },
  { n: "Messenien", lon: 21.82, lat: 37.22, terra: true },
  { n: "Attika", lon: 23.75, lat: 38.3 },
  { n: "PELOPONNES", lon: 22.15, lat: 37.62, spaced: true },
  { n: "Ägäisches Meer", lon: 24.55, lat: 37.15, sea: true },
  { n: "Ionisches Meer", lon: 21.0, lat: 36.55, sea: true },
  { n: "Mittelgriechenland", lon: 22.35, lat: 38.62 },
];
const km = 50, lat0 = 36.4;
const [x1] = P(21.0, lat0), [x2] = P(21.0 + km / (111.32 * Math.cos(lat0 * Math.PI / 180)), lat0);
const [ax, ay] = P(23.73, 37.98), [sx, sy] = P(22.43, 37.07);
let svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" font-family="Carlito, Calibri, sans-serif">
<rect width="${W}" height="${H}" fill="#DDE8EE"/>
<path d="${pathGen(land)}" fill="#FBF8F2" stroke="#2B2318" stroke-width="2"/>
<line x1="${ax}" y1="${ay}" x2="${sx}" y2="${sy}" stroke="#AD4426" stroke-width="3" stroke-dasharray="12 8"/>
<text x="${(ax + sx) / 2 + 30}" y="${(ay + sy) / 2 + 40}" font-size="40" font-weight="700" fill="#AD4426">ca. 150 km</text>`;
for (const g of gebiete) { const [x, y] = P(g.lon, g.lat);
  svg += `<text x="${x}" y="${y}" text-anchor="middle" font-size="${g.sea ? 44 : g.spaced ? 46 : 42}" ${g.sea ? 'font-style="italic" fill="#3E5C76"' : g.terra ? 'fill="#AD4426" font-weight="700"' : 'fill="#5A5044" font-weight="700"'} ${g.spaced ? 'letter-spacing="6"' : ""}>${g.n}</text>`; }
for (const o of orte) { const [x, y] = P(o.lon, o.lat);
  svg += `<circle cx="${x}" cy="${y}" r="${o.big ? 16 : 10}" fill="${o.terra ? "#AD4426" : "#2B2318"}"/><text x="${x + o.dx}" y="${y + o.dy}" font-size="${o.big ? 64 : 40}" font-weight="700" fill="${o.terra ? "#AD4426" : "#2B2318"}">${o.n}</text>`; }
svg += `<line x1="${x1}" y1="${H - 40}" x2="${x2}" y2="${H - 40}" stroke="#2B2318" stroke-width="5"/><text x="${x1}" y="${H - 55}" font-size="32" fill="#2B2318">${km} km</text>`;
svg += `<text x="${W - 20}" y="${H - 16}" text-anchor="end" font-size="16" fill="#5A5044">Küstenlinien: Natural Earth</text></svg>`;
fs.writeFileSync(OUT, svg);
console.log("done");
