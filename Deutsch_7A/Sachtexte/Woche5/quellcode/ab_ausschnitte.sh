#!/bin/bash
# Ausschnitt aus AB_Interview_Weltsprachen.pdf (S. 1: Muster + Kasten „Nicht abschreiben“) für die Präsentation, 200 dpi.
# Nach Änderungen am AB neu ausführen; Koordinaten ggf. per „pdftotext -bbox“ anpassen (Muster: … bis vor „Fremdwörter“).
# Aufruf aus Woche5/: bash quellcode/ab_ausschnitte.sh
set -e
pdftoppm -r 200 -f 1 -l 1 -x 67 -y 372 -W 1520 -H 662 -png -singlefile AB_Interview_Weltsprachen.pdf bilder/AB_Ausschnitt_Muster
