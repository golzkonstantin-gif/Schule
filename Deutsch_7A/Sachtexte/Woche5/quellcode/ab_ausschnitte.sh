#!/bin/bash
# Ausschnitt aus AB_Interview_Weltsprachen.pdf (S. 1: „Muster: …“ bis vor „Fremdwörter erklären“) für Folie 5, 200 dpi.
# Koordinaten werden per pdftotext -bbox automatisch ermittelt. Aufruf aus Woche5/: bash quellcode/ab_ausschnitte.sh
set -e
read Y0 Y1 < <(pdftotext -bbox -f 1 -l 1 AB_Interview_Weltsprachen.pdf - 2>/dev/null | python3 -c '
import sys,re
s=sys.stdin.read()
y=lambda w: float(re.search(r"yMin=\"([\d.]+)\"[^>]*>"+w+"<", s).group(1))
print(int((y("Muster:")-5)*200/72), int((y("Fremdwörter")-1.5)*200/72))')
pdftoppm -r 200 -f 1 -l 1 -x 67 -y $Y0 -W 1520 -H $((Y1-Y0)) -png -singlefile AB_Interview_Weltsprachen.pdf bilder/AB_Ausschnitt_Muster
echo "Ausschnitt: y=$Y0 h=$((Y1-Y0))"
