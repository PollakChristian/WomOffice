# WomOffice – WomText & WomTabelle

Zwei schlanke Windows-Programme im Stil von WomMail (WPF / .NET 8):

| | WomText | WomTabelle |
|---|---|---|
| Ersetzt | Word | Excel |
| Dateien | .docx, .rtf, .txt | .xlsx, .xlsm, .csv |
| Besonderes | Brief-Assistent DIN 5008 (Fensterkuvert), Rechtschreibprüfung | Formeln auf Deutsch (`=SUMME(A1:A3;2,5)`), Ausfüllkästchen, Σ-Summe |

Beide sind **eine** exe (`WomOffice.exe`); das Setup legt sie als `WomText.exe` und `WomTabelle.exe` ab,
der Dateiname entscheidet über die Oberfläche (alternativ `/text` bzw. `/tabelle`).

## Funktionen (bewusst nur das, was Privatleute brauchen)
**WomText:** Neu, Brief, Öffnen/Zuletzt, Speichern (docx/rtf/txt), Drucken, Als PDF · Rückgängig · Absatzarten (Titel, Überschrift 1–3) ·
Schriftart/-größe, fett/kursiv/unterstrichen, Farbe, Textmarker · Ausrichtung · Aufzählung/Nummerierung, Einzug, Zeilenabstand ·
Bild, Tabelle (Raster-Auswahl, Zeilen/Spalten per Rechtsklick), Seitenumbruch (Strg+Enter), Datum · Suchen & Ersetzen · Wörter/Zeichen.

**WomTabelle:** Neu, Öffnen/Zuletzt, Speichern (xlsx/csv), Drucken/PDF (quer bei breiten Tabellen) · Rückgängig (40 Schritte) ·
Kopieren/Einfügen (auch von/nach Excel) · Schrift, Farben, Ausrichtung, Umbruch, Zellen verbinden, Rahmen ·
Zahlenformate (Euro, Prozent, Datum …), Nachkommastellen · Σ Summe, Funktionsliste mit Hilfe (85 Funktionen) ·
Sortieren, Zeilen/Spalten einfügen/löschen, Spaltenbreite ziehen/anpassen · mehrere Blätter · Suchen · Summe/Mittelwert der Auswahl.

## Technik
- `.docx`: eigener Leser/Schreiber auf Basis von DocumentFormat.OpenXml (`src/Text/Docx*.cs`). Beim Speichern einer geöffneten
  Word-Datei bleiben Kopf-/Fußzeilen, Formatvorlagen und Einstellungen erhalten; nur der Textkörper wird neu geschrieben.
  Nicht darstellbare Inhalte (Textfelder, Fußnoten, Kommentare …) melden eine gelbe Hinweisleiste.
- `.xlsx`: ClosedXML (MIT) inkl. Formel-Engine; `FormulaLang.cs` übersetzt deutsche ↔ englische Funktionsnamen und `;`/`,`.
  Diagramme und Pivot-Tabellen werden nicht angezeigt und beim Speichern nicht erhalten (Hinweisleiste).
- Nicht unterstützt: .doc/.xls (vor 2007), .odt/.ods.

## Bauen
```bash
DOTNET=/pfad/zu/dotnet ./build.sh          # dist/WomOffice-Setup-x64.exe, -arm64.exe, Anleitung.html/.pdf
```
Setup: `WomOffice-Setup.exe [/quiet] [/nodesktop] [/noassoc]`, Deinstallation `Deinstallieren.exe [/quiet] [/removedata]`.
Ohne Administratorrechte nach `%LOCALAPPDATA%\Programs\WomOffice`; Dateitypen werden für den Benutzer (HKCU) angemeldet.

## Selbsttest (Entwicklung)
`test/Selbsttest.cmd` in Windows doppelklicken – prüft docx/xlsx lesen+schreiben, Brief, Formeln und Druckaufbau ohne Oberfläche
(`WomOffice.exe /selbsttest <Ordner>`), Ergebnis in `test/ergebnis/selbsttest.txt`. Dateien in `test/ergebnis/proben/` werden mitgeprüft.

© Christian Pollak – alle Rechte vorbehalten (siehe LICENSE).
