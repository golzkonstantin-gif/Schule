# Schreibt automatische Weiterschaltung (advTm, ms) in die Blitz-Folien der Präsentation. Klick schaltet weiterhin früher weiter.
# Aufruf aus Leseband/: python3 quellcode/blitz_timing.py
import json, zipfile, shutil, os, re
src = "Blitzlesen_Woche5_Hiddensee.pptx"
timing = dict(json.load(open("quellcode/blitz_timing.json")))
tmp = src + ".tmp"
with zipfile.ZipFile(src) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        if item.filename.endswith("/"): continue
        data = zin.read(item.filename)
        m = re.match(r"ppt/slides/slide(\d+)\.xml$", item.filename)
        if m and int(m.group(1)) in timing:
            x = data.decode("utf-8")
            x = re.sub(r"<p:transition[^>]*/>|<p:transition.*?</p:transition>", "", x, flags=re.S)
            tr = '<p:transition spd="fast" advClick="1" advTm="%d"/>' % (int(timing[int(m.group(1))]) * 1000)
            x = x.replace("</p:clrMapOvr>", "</p:clrMapOvr>" + tr, 1) if "</p:clrMapOvr>" in x else x.replace("</p:cSld>", "</p:cSld>" + tr, 1)
            data = x.encode("utf-8")
        zout.writestr(item, data)
shutil.move(tmp, src)
print("Timing gesetzt für", len(timing), "Folien")
