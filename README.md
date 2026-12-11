# WomOffice – WomText & WomCalc

Zwei schlanke Windows-Programme für Windows 10/11 im Design von Christian Pollak: **WomText** ersetzt Word, **WomCalc** ersetzt Excel –
mit genau den Funktionen, die man im Alltag braucht.

**[⬇ Neueste Version herunterladen](../../releases/latest)** · aktuell **1.1.0** · Website: [it-pollak.com](https://www.it-pollak.com/programme/womoffice.html)

| | WomText | WomCalc |
|---|---|---|
| Ersetzt | Word | Excel |
| Dateien | .docx, .rtf, .txt | .xlsx, .xlsm, .csv |
| Besonderes | Brief-Assistent DIN 5008 (Fensterkuvert), Rechtschreibprüfung | Formeln auf Deutsch (`=SUMME(A1:A3;2,5)`), Ausfüllkästchen, Σ-Summe |

Beide sind **eine** exe (`WomOffice.exe`); das Setup legt sie als `WomText.exe` und `WomCalc.exe` ab,
der Dateiname entscheidet über die Oberfläche (alternativ `/text` bzw. `/calc`).

## Funktionen (bewusst nur das, was man im Alltag braucht)
**WomText:** Neu, Brief, Öffnen/Zuletzt, Speichern (docx/rtf/txt), Drucken, Als PDF · Rückgängig · Absatzarten (Titel, Überschrift 1–3) ·
Schriftart/-größe, fett/kursiv/unterstrichen, Farbe, Textmarker · Ausrichtung · Aufzählung/Nummerierung, Einzug, Zeilenabstand ·
Bild, Tabelle (Raster-Auswahl, Zeilen/Spalten per Rechtsklick), Seitenumbruch (Strg+Enter), Datum · Suchen & Ersetzen · Wörter/Zeichen.

**WomCalc:** Neu, Öffnen/Zuletzt, Speichern (xlsx/csv), Drucken/PDF (quer bei breiten Tabellen) · Rückgängig (40 Schritte) ·
Kopieren/Einfügen (auch von/nach Excel) · Schrift, Farben, Ausrichtung, Umbruch, Zellen verbinden, Rahmen ·
Zahlenformate (Euro, Prozent, Datum …), Nachkommastellen · Σ Summe, Funktionsliste mit Hilfe (85 Funktionen) ·
Sortieren, Zeilen/Spalten einfügen/löschen, Spaltenbreite ziehen/anpassen · mehrere Blätter · Suchen · Summe/Mittelwert der Auswahl.

## Installation

1. Unter **[Releases](../../releases/latest)** das passende Setup herunterladen:
   - `WomOffice-Setup-x64.exe` – normale PCs (Intel/AMD)
   - `WomOffice-Setup-arm64.exe` – ARM-Geräte (Snapdragon, Parallels auf dem Mac)
2. Setup starten und den Anweisungen folgen. Erscheint „Der Computer wurde durch Windows geschützt“, auf **Weitere Informationen → Trotzdem ausführen** klicken (das Programm ist noch nicht digital signiert).
3. Fertig – **WomText** und **WomCalc** stehen im Startmenü (und auf Wunsch auf dem Desktop). Auf Wunsch öffnen sich .docx-, .rtf-, .xlsx- und .csv-Dateien per Doppelklick damit.

Das Setup installiert ohne Administratorrechte nur für den angemeldeten Benutzer nach `%LOCALAPPDATA%\Programs\WomOffice` und trägt WomOffice unter *Einstellungen → Apps* ein. Es ist keine .NET-Installation nötig.

**Aktualisieren:** Einfach das Setup der neuen Version starten – Einstellungen und zuletzt geöffnete Dateien bleiben erhalten.

**Stille Installation (für IT-Betreuer):** `WomOffice-Setup-x64.exe /quiet` installiert ohne Fenster; `/nodesktop` lässt die Desktop-Verknüpfungen weg, `/noassoc` meldet keine Dateitypen an. `Deinstallieren.exe /quiet` entfernt WomOffice ohne Rückfrage, `/removedata` löscht zusätzlich die Einstellungen.

**Deinstallieren:** *Einstellungen → Apps → WomOffice → Deinstallieren* (oder `Deinstallieren.exe` im Programmordner). Ihre Dokumente werden dabei nie gelöscht.

Eine bebilderte Anleitung (`Anleitung.pdf`) liegt jedem Release bei.

## Wo liegen die Daten?

- **Ihre Dokumente** speichern Sie selbst, wo Sie möchten – WomOffice legt keine Kopien an und sendet nichts ins Internet.
- **Einstellungen** und die Liste zuletzt geöffneter Dateien: `%APPDATA%\WomOffice`.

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

## Lizenz

© Christian Pollak – alle Rechte vorbehalten (siehe [LICENSE](LICENSE)). Der Quellcode ist zur Ansicht veröffentlicht; Weitergabe und Weiterverwendung nur mit Erlaubnis.

Verwendete Bibliotheken: [ClosedXML](https://github.com/ClosedXML/ClosedXML) und [Open XML SDK](https://github.com/dotnet/Open-XML-SDK) (beide MIT-Lizenz).

## Automatische Updates

WomOffice sucht beim Start höchstens einmal am Tag nach einer neuen Version (von Hand: Knopf „Zuletzt geöffnet“ → „Nach Updates suchen“).
Die Datei `https://www.it-pollak.com/updates/womoffice/version.json` ist mit `~/.wom-update/privat.pem` signiert,
und das Programm akzeptiert nur Updates mit gültiger Signatur und passender SHA-256-Prüfsumme. Nach der Bestätigung durch den Benutzer startet
`WomOffice-Setup-<Version>-<arch>.exe /update /pid <PID> /start <Programm.exe>`. Das Setup wartet, bis alle Fenster geschlossen sind
(beendet nichts ohne Rückfrage), installiert still und startet das Programm neu.

Neue Version verteilen: `<Version>` in `src/WomOffice.csproj` erhöhen, dann `DOTNET=… ./veroeffentlichen.sh "Was ist neu"` ausführen
(baut, signiert, lädt per SFTP zu Strato hoch; `--probe` = nur vorbereiten). Den privaten Schlüssel unbedingt sichern.
