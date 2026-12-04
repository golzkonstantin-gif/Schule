# Fügt die Planung „Was ist das für ein Mensch?“ zu einem PDF zusammen:
# Deckblatt · Tafelskript · Arbeitsblatt · Stationskarten (2 je A4 quer) · Präsentation (2 Folien je A4 hoch)
# Aufruf: python gesamt_kleist.py <Ordner Kleist_Einstieg> <Deckblatt.pdf> <Ausgabe.pdf>
import sys
from pypdf import PdfReader, PdfWriter, PageObject, Transformation

ordner, deck, aus = sys.argv[1], sys.argv[2], sys.argv[3]
A4 = (595.28, 841.89)

def n_up(pfad, quer):
    """Zwei Seiten nebeneinander (quer) bzw. untereinander (hoch) auf A4."""
    r = PdfReader(pfad); seiten = []
    pw, ph = (A4[1], A4[0]) if quer else A4
    rand = 18
    for i in range(0, len(r.pages), 2):
        neu = PageObject.create_blank_page(width=pw, height=ph)
        for k, src in enumerate(r.pages[i:i + 2]):
            sw, sh = float(src.mediabox.width), float(src.mediabox.height)
            if quer:
                bw, bh = (pw - 3 * rand) / 2, ph - 2 * rand
                s = min(bw / sw, bh / sh); x = rand + k * (bw + rand) + (bw - sw * s) / 2; y = (ph - sh * s) / 2
            else:
                bw, bh = pw - 2 * rand, (ph - 3 * rand) / 2
                s = min(bw / sw, bh / sh); x = (pw - sw * s) / 2; y = ph - rand - (k + 1) * bh - k * rand + (bh - sh * s) / 2
            neu.merge_transformed_page(src, Transformation().scale(s).translate(x, y))
        seiten.append(neu)
    return seiten

w = PdfWriter()
teile = [("deck", list(PdfReader(deck).pages)),
         ("tafel", list(PdfReader(f"{ordner}/Tafelskript_Kleist_Einstieg.pdf").pages)),
         ("ab", list(PdfReader(f"{ordner}/Arbeitsblatt_Brief_1811.pdf").pages)),
         ("stat", n_up(f"{ordner}/Stationskarten_Kleist.pdf", True)),
         ("ppt", n_up(f"{ordner}/Praesentation_Kleist_Einstieg.pdf", False))]
start = {}; nr = 1
for name, seiten in teile:
    start[name] = nr
    for s in seiten: w.add_page(s)
    nr += len(seiten)
w.add_metadata({"/Title": "Planung: Was ist das für ein Mensch? – Kleist-Einstieg (Deutsch 11)"})
with open(aus, "wb") as f: w.write(f)
print(start, nr - 1)
