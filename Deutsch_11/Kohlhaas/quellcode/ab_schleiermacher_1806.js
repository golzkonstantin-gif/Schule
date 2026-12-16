// Arbeitsblatt: Originalquelle F. Schleiermacher, „Die Weihnachtsfeier. Ein Gespräch“ (Halle 1806), S. 3–7 (Bescherungsszene)
// Aus der Fraktur der Erstausgabe (Digitalisat Bayerische Staatsbibliothek) in Antiqua übertragen; Rechtschreibung und Zeichensetzung
// des Originals (ſ → s). Oberstufenregel: nur Quelle, höchstens gekürzt, keine Worterklärungen. Blocksatz, feste Zeilen, Zeilennummern.
const fs = require("fs");
const { umbrechen } = require("./umbruch");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, Footer, LineRuleType } = require("docx");
const NAVY = "1E2761", MUTED = "5B6B8C";
const W = 10206, NW = 560, PT = 11.5, SZ = 23, LINE = 305;

const ABSAETZE = [
  "Der freundliche Saal war festlich aufgeschmükkt, alle Fenster des Hauses hatten ihre Blumen an ihn abgetreten; aber die Vorhänge waren nicht herunter gelassen, damit der hereinleuchtende Schnee an die Jahrszeit erinnern möchte. Was von Kupferstichen und Gemälden sich auf das heilige Fest bezog, zierte die Wände, und ein Paar schöne Blätter dieser Art waren das Geschenk der Hausfrau an ihren Gatten. Die zahlreich und hoch gestellten durchscheinenden Lampen verbreiteten ein feierliches Licht, welches doch zugleich schalkhaft mit der Neugierde spielte. Denn die bekannten Dinge zeigte es deutlich genug; das Fremde aber und Neue konnte nur langsam und bei genauer Betrachtung recht bestimmt wahrgenommen werden. So hatte es die heitere und verständige Ernestine angeordnet, damit nur allmählig die halb im Scherz halb ernsthaft aufgeregte Ungeduld sich befriedigte, und die bunten kleinen Gaben noch ein Weilchen von einem vergrößernden Schimmer umgeben blieben.",
  "Alle nämlich, die den eng verbundenen Kreis bildeten, Männer und Frauen, Jünglinge und Mädchen hatten es diesmal ihr übertragen, das, womit sie einander erfreuen wollten, einem Jeden zusammenzustellen, und so was vereinzelt unscheinbar würde, zu einem stattlichen Ganzen zu ordnen. Nun hatte sie es vollbracht. Wie man in einem Wintergarten zwischen den immergrünen Stauden die kleinen Blüthen des Galanthus und der Viole noch unter dem Schnee oder unter der schirmenden Dekke des Mooses hervorholen muß: so war Jedem sein Gebiet durch Epheu, Myrthen und Amaranthen eingehegt, und das zierlichste lag unter weißen Dekken oder bunten Tüchern verhüllt, indeß die größeren Geschenke rund umher oder unter den Tafeln mußten aufgesucht werden. Die Namenszeichen fanden sich mit eßbaren Kleinigkeiten geschrieben auf den Dekken, und Jedem lag nun ob, zu den einzelnen Gaben den Geber aufzufinden. Die Gesellschaft wartete in den anstoßenden Zimmern, und die Ungeduld gab dem Scherz, der unterdeß getrieben wurde, einen leichten Stachel. Unter dem Vorwande zu errathen oder zu verrathen, wurden Gaben ersonnen, deren Beziehung auf kleine Fehler und Gewohnheiten, auf lustige Vorfälle und lächerliche Mißverständnisse oder Verlegenheiten nicht zu verkennen waren; und wem ein kleiner Streich dieser Art gespielt war, der säumte nicht, ihn nach allen Seiten hin zu erwiedern. Nur die kleine Sofie ging in sich gekehrt mit den größten ihrer Schrittchen auf und ab, und war den muthwillig durch einander laufenden und redenden mit ihrer unruhigen Gleichförmigkeit fast eben so sehr im Wege, als diese ihr. Endlich fragte Anton sie mit verstellter Verdrüßlichkeit, ob sie nicht jezt alle ihre Geschenke gern hingeben würde für ein Glas, welches ihr vergönnte, durch die verschlossnen Thüren zu schauen. — Wenigstens, sagte sie, thäte ich das eher als du. Denn du bist gewiß mehr eigennüzig als neugierig, und glaubst wol ohnedies, daß die Strahlen deiner wunderbaren Klugheit durch keine Thür aufgehalten werden. Und nun sezte sie sich in den dunkelsten Winkel, und wiegte das Köpfchen bedachtsam in den aufgestüzten Händen.",
  "Nicht lange so öffnete Ernestine die Thüre, an der sie angelehnt stehen blieb. Allein anstatt daß die muntere Schaar begierig, wie man erwarten sollte, zu den besezten Tafeln geeilt wäre, wendeten sich in der Mitte des Saales, wo man das Ganze überschauen konnte, alle Blikke auf sie. So schön war die Anordnung und ein so vollkommner Ausdrukk ihres Sinnes, daß unbewußt und nothwendig Gefühl und Auge zu ihr hingezogen wurden. Halb im Dunkel stand sie da, und gedachte sich unbemerkt an den geliebten Gestalten und an der leichten Freude zu ergözen: aber sie war es, an der sich alles zuerst ergözte. Als hätte man das übrige schon genossen, und als wäre sie die Geberin von Allem, so sammelte man sich um sie her.",
];
let nr = 0;
const BLOECKE = ABSAETZE.map((a) => umbrechen(a, PT, 470).map((z) => ({ nr: ++nr, z })));

const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noB = { top: none, bottom: none, left: none, right: none };
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || SZ, bold: o.bold, italics: o.italics, color: o.color || "000000", break: o.br });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, spacing: { before: o.before ?? 0, after: o.after ?? 60, line: o.line ?? 260, lineRule: LineRuleType.AUTO } });
const cell = (children, w, o = {}) => new TableCell({ children, width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, verticalAlign: VerticalAlign.TOP, margins: { top: o.mt ?? 0, bottom: o.mb ?? 0, left: o.ml ?? 100, right: o.mr ?? 100 }, borders: noB });

const kopf = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W], rows: [new TableRow({ children: [cell([
  p(t("DEUTSCH 11 · QUELLE · WEIHNACHTEN UM 1800", { size: 17, bold: true, color: "B9C6E8" }), { after: 40 }),
  p(t("Friedrich Schleiermacher: Die Weihnachtsfeier. Ein Gespräch (1806)", { font: "Cambria", size: 32, bold: true, color: "FFFFFF" }), { after: 0, line: 330 }),
  p(t("Auszug: der Anfang des Buches (S. 3–7)", { size: 20, italics: true, color: "DCE3F5" }), { before: 40, after: 0 }),
], W, { fill: NAVY, mt: 100, mb: 110, ml: 220 })] })] });

const sp = { before: 0, after: 80, line: LINE, lineRule: LineRuleType.EXACT };
const rows = BLOECKE.map((b) => new TableRow({ children: [
  cell([new Paragraph({ children: b.map((x, k) => new TextRun({ text: x.nr % 5 === 0 ? String(x.nr) : " ", font: "Calibri", size: 17, color: MUTED, break: k ? 1 : 0 })), alignment: AlignmentType.RIGHT, spacing: sp })], NW, { mr: 150 }),
  cell([new Paragraph({ children: b.map((x, k) => t(x.z, { br: k ? 1 : 0 })), alignment: AlignmentType.BOTH, spacing: sp, indent: { firstLine: 0 } })], W - NW, { ml: 80 }),
] }));
const textTab = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [NW, W - NW], rows });

const QUELLE = "Friedrich Schleiermacher: Die Weihnachtsfeier. Ein Gespräch. Halle: Schimmelpfennig und Kompagnie 1806, S. 3–7. Digitalisat der Bayerischen Staatsbibliothek München. Aus der Fraktur übertragen; Rechtschreibung und Zeichensetzung des Originals.";
const footer = new Footer({ children: [p(t("Deutsch 11 · Quelle: Schleiermacher 1806 · Die Aufgaben stehen auf der Folie.", { size: 16, color: MUTED }), { align: AlignmentType.RIGHT, after: 0 })] });
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: SZ } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 600, bottom: 520, left: 850, right: 850, footer: 260 } } }, footers: { default: footer }, children: [
    kopf, p(t(""), { after: 100 }), textTab,
    p(t(QUELLE, { size: 16, italics: true, color: MUTED }), { before: 100, after: 0, align: AlignmentType.BOTH }),
  ] }],
});
fs.mkdirSync("../Weihnachten_1800", { recursive: true });
Packer.toBuffer(doc).then((b) => fs.writeFileSync("../Weihnachten_1800/Quelle_Schleiermacher_1806.docx", b));
console.log("Zeilen:", nr, "Wörter:", ABSAETZE.join(" ").split(/\s+/).length);
