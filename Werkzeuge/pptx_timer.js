// Timer für PowerPoint-Folien (pptxgenjs + Nachbearbeitung der Folien-XML).
// Ein Timer = ablaufender Balken (Beenden-Animation „Wischen“) + Minutenanzeige („noch 7 Min.“ … „Stopp!“).
// Start per Klick; mehrere Timer auf einer Folie laufen nacheinander (je ein Klick).
//
// Nutzung:
//   const T = require(".../Werkzeuge/pptx_timer.js");
//   const timer = T.create(pres);                       // nach new pptxgen()
//   timer.add(slide, { min: 7, label: "Lesen" });        // auf einer Folie (beliebig oft)
//   await pres.writeFile({ fileName: OUT }); await timer.finish(OUT);
const fs = require("fs");
const JSZip = require("jszip");

function create(pres, opt = {}) {
  const C = { bar: opt.bar || "AD4426", track: opt.track || "F4ECDE", text: opt.text || "2B2318", stop: opt.stop || "AD4426" };
  const specs = []; // { slideNum, timers: [{ bar, labels: [names], min }] }
  let n = 0;
  function add(slide, { min, label = "", x = 0.45, y = 5.08, w = 6.4, h = 0.22, tx = 7.0, ty = 4.86, tw = 2.6, th = 0.6, font = "Calibri", size = 27 }) {
    const id = ++n, slideNum = slide._slideNum;
    let e = specs.find(s => s.slideNum === slideNum); if (!e) specs.push(e = { slideNum, timers: [] });
    const k = e.timers.length; // zweiter Timer auf derselben Folie etwas höher
    const dy = -k * (h + 0.12);
    slide.addShape(pres.shapes.RECTANGLE, { x, y: y + dy, w, h, fill: { color: C.track }, line: { color: C.track }, objectName: `timertrack_${id}` });
    slide.addShape(pres.shapes.RECTANGLE, { x, y: y + dy, w, h, fill: { color: C.bar }, line: { color: C.bar }, objectName: `timerbar_${id}` });
    const labels = [];
    for (let m = min; m >= 0; m--) {
      const name = `timerlabel_${id}_${m}`; labels.push(name);
      slide.addText(m ? `${label ? label + ": " : ""}noch ${m} Min.` : `${label ? label + ": " : ""}Stopp!`, { x: tx - (label ? 2.2 : 0), y: ty - k * 0.65, w: tw + (label ? 2.2 : 0), h: th, fontFace: font, fontSize: size,
        bold: true, color: m ? C.text : C.stop, align: "right", valign: "middle", margin: 0, objectName: name });
    }
    e.timers.push({ bar: `timerbar_${id}`, labels, min });
  }

  async function finish(file) {
    const zip = await JSZip.loadAsync(fs.readFileSync(file));
    for (const e of specs) {
      const path = `ppt/slides/slide${e.slideNum}.xml`;
      let xml = await zip.file(path).async("string");
      const sid = name => { const m = xml.match(new RegExp(`<p:cNvPr id="(\\d+)" name="${name}"`)); if (!m) throw new Error("Form nicht gefunden: " + name); return m[1]; };
      let ct = 3; const nid = () => ++ct; const bld = [];
      const set = (spid, val, delay, nodeType, cls, grp) => {
        const a = nid(), b = nid();
        return `<p:par><p:cTn id="${a}" presetID="1" presetClass="${cls}" presetSubtype="0" fill="hold" grpId="${grp}" nodeType="${nodeType}"><p:stCondLst><p:cond delay="${delay}"/></p:stCondLst><p:childTnLst>` +
          `<p:set><p:cBhvr><p:cTn id="${b}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="${val}"/></p:to></p:set>` +
          `</p:childTnLst></p:cTn></p:par>`;
      };
      const clicks = e.timers.map(t => {
        const ms = t.min * 60000, bar = sid(t.bar);
        const c1 = nid(), c2 = nid(), c3 = nid(), c4 = nid(), c5 = nid();
        let inner = `<p:par><p:cTn id="${c3}" presetID="22" presetClass="exit" presetSubtype="2" fill="hold" grpId="0" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>` +
          `<p:animEffect transition="out" filter="wipe(right)"><p:cBhvr><p:cTn id="${c4}" dur="${ms}"/><p:tgtEl><p:spTgt spid="${bar}"/></p:tgtEl></p:cBhvr></p:animEffect>` +
          `<p:set><p:cBhvr><p:cTn id="${c5}" dur="1" fill="hold"><p:stCondLst><p:cond delay="${ms - 1}"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="${bar}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="hidden"/></p:to></p:set>` +
          `</p:childTnLst></p:cTn></p:par>`;
        bld.push(`<p:bldP spid="${bar}" grpId="0" animBg="1"/>`);
        t.labels.forEach((name, i) => { const sp = sid(name);
          inner += set(sp, "visible", i * 60000, "withEffect", "entr", 0);
          bld.push(`<p:bldP spid="${sp}" grpId="0"/>`);
          if (i < t.labels.length - 1) { inner += set(sp, "hidden", (i + 1) * 60000, "withEffect", "exit", 1); bld.push(`<p:bldP spid="${sp}" grpId="1"/>`); } });
        return `<p:par><p:cTn id="${c1}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="${c2}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${inner}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`;
      }).join("");
      const timing = `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>` +
        `<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${clicks}</p:childTnLst></p:cTn>` +
        `<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>` +
        `</p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst>${bld.join("")}</p:bldLst></p:timing>`;
      if (xml.includes("<p:timing>")) throw new Error("Folie hat schon Animationen: " + path);
      xml = xml.includes("<p:extLst>") && xml.lastIndexOf("<p:extLst>") > xml.indexOf("</p:cSld>")
        ? xml.replace(/(<p:extLst>(?![\s\S]*<p:extLst>))/, timing + "$1")
        : xml.replace("</p:sld>", timing + "</p:sld>");
      zip.file(path, xml);
    }
    fs.writeFileSync(file, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
  }
  return { add, finish };
}
module.exports = { create };
