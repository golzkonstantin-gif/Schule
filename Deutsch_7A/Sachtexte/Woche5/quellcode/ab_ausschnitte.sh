#!/bin/bash
# Ausschnitte aus AB_Interview_Weltsprachen.pdf für die Präsentation (200 dpi). Nach Änderungen am AB neu ausführen,
# Koordinaten ggf. per „pdftotext -bbox“ anpassen. Aufruf aus Woche5/: bash quellcode/ab_ausschnitte.sh
set -e
pdftoppm -r 200 -f 1 -l 1 -x 67 -y 311 -W 1520 -H 626 -png -singlefile AB_Interview_Weltsprachen.pdf bilder/AB_Ausschnitt_Muster
pdftoppm -r 200 -f 1 -l 1 -x 67 -y 1127 -W 1520 -H 790 -png -singlefile AB_Interview_Weltsprachen.pdf bilder/AB_Ausschnitt_Bausteine
