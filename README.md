# WomOffice – WomText & WomCalc

Zwei schlanke Windows-Programme für Windows 10/11 im Design von Christian Pollak: **WomText** ersetzt Word, **WomCalc** ersetzt Excel –
mit genau den Funktionen, die man im Alltag braucht.

**[⬇ Neueste Version herunterladen](../../releases/latest)** · aktuell **1.2.2** · Website: [it-pollak.com](https://www.it-pollak.com/programme/womoffice.html)

## Neu in Version 1.2.2

- **WomCalc:** Mehrfaches Speichern in derselben Sitzung, Speichern einer gerade geöffneten CSV als .xlsx und Rückgängig nach dem Speichern funktionieren jetzt zuverlässig
- **WomCalc:** Aus einer .xlsm als .xlsx gespeicherte Tabellen lassen sich in Excel öffnen
- **WomCalc:** Postleitzahlen, Telefon-, Konto- und Artikelnummern in CSV-Dateien bleiben unverändert (z. B. 01067, 3E8)
- **WomText:** Text in Smarttags (ältere Word-Dokumente) und verschobener Text aus der Änderungsverfolgung geht nicht mehr verloren

## Neu in Version 1.2.1

- Excel-Bibliothek ClosedXML auf 0.105.1 aktualisiert. An der Bedienung ändert sich nichts

## Neu in Version 1.2.0

- Läuft jetzt auf **.NET 10** (Langzeit-Support bis November 2028). Der Support für .NET 8 endete im November 2026
- Kommt automatisch per Update, an der Bedienung ändert sich nichts

## Neu in Version 1.1.0

- **Automatische Updates:** WomText und WomCalc suchen beim Start (höchstens einmal am Tag) nach einer neuen Version und installieren sie nach Rückfrage. Von Hand: Knopf **„Zuletzt geöffnet“ → „Nach Updates suchen“**
- Vor dem Update werden Sie gebeten, offene Dokumente zu speichern – es wird nichts ohne Rückfrage geschlossen
- Updates sind digital signiert und werden vor der Installation geprüft. Verknüpfungen und Dateizuordnungen bleiben erhalten
- Wer 1.0.0 hat, installiert 1.1.0 einmal von Hand. Danach kommen alle Versionen automatisch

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

1. Das passende Setup herunterladen (unter **[Releases](../../releases/latest)** oder direkt von der Website):
   - `WomOffice-Setup-x64.exe` – normale PCs (Intel/AMD) · [neueste Version](https://www.it-pollak.com/updates/neueste.php?p=womoffice)
   - `WomOffice-Setup-arm64.exe` – ARM-Geräte (Snapdragon, Parallels auf dem Mac) · [neueste Version](https://www.it-pollak.com/updates/neueste.php?p=womoffice&a=arm64)
2. Setup starten und den Anweisungen folgen. Erscheint „Der Computer wurde durch Windows geschützt“, auf **Weitere Informationen → Trotzdem ausführen** klicken (das Programm ist noch nicht digital signiert).
3. Fertig – **WomText** und **WomCalc** stehen im Startmenü (und auf Wunsch auf dem Desktop). Auf Wunsch öffnen sich .docx-, .rtf-, .xlsx- und .csv-Dateien per Doppelklick damit.

Das Setup installiert ohne Administratorrechte nur für den angemeldeten Benutzer nach `%LOCALAPPDATA%\Programs\WomOffice` und trägt WomOffice unter *Einstellungen → Apps* ein. Es ist keine .NET-Installation nötig.

**Aktualisieren:** geschieht ab Version 1.1.0 automatisch. Beim Start wird höchstens einmal am Tag nach einer neuen Version gesucht; gibt es eine, fragt WomText bzw. WomCalc nach, lädt sie herunter, installiert sie und startet neu. Von Hand: Knopf **„Zuletzt geöffnet“ → „Nach Updates suchen“** – dort lässt sich die automatische Suche auch abschalten. Einstellungen, zuletzt geöffnete Dateien, Verknüpfungen und Dateizuordnungen bleiben erhalten. Alternativ einfach das Setup der neuen Version starten.

**Stille Installation (für IT-Betreuer):** `WomOffice-Setup-x64.exe /quiet` installiert ohne Fenster; `/nodesktop` lässt die Desktop-Verknüpfungen weg, `/noassoc` meldet keine Dateitypen an. `Deinstallieren.exe /quiet` entfernt WomOffice ohne Rückfrage, `/removedata` löscht zusätzlich die Einstellungen.

**Deinstallieren:** *Einstellungen → Apps → WomOffice → Deinstallieren* (oder `Deinstallieren.exe` im Programmordner). Ihre Dokumente werden dabei nie gelöscht.

Eine bebilderte Anleitung (`Anleitung.pdf`) liegt jedem Release bei.

## Wo liegen die Daten?

- **Ihre Dokumente** speichern Sie selbst, wo Sie möchten – WomOffice legt keine Kopien an und schickt sie nirgendwohin.
- **Einstellungen** und die Liste zuletzt geöffneter Dateien: `%APPDATA%\WomOffice`, die Update-Einstellung in `update.json` im selben Ordner.
- **Update-Prüfung:** Die einzige Internetverbindung ist der Abruf von `https://www.it-pollak.com/updates/womoffice/version.json` (höchstens einmal am Tag) und gegebenenfalls des neuen Setups. Dabei werden keine Angaben zu Ihnen, Ihrem PC oder Ihren Dokumenten mitgeschickt – der Server sieht nur, wie bei jedem Webseiten-Abruf, die IP-Adresse.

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
Setup: `WomOffice-Setup.exe [/quiet] [/nodesktop] [/noassoc] [/update …]`, Deinstallation `Deinstallieren.exe [/quiet] [/removedata]`.
Ohne Administratorrechte nach `%LOCALAPPDATA%\Programs\WomOffice`; Dateitypen werden für den Benutzer (HKCU) angemeldet.

## Neue Version veröffentlichen (automatische Updates)
1. `<Version>` in `src/WomOffice.csproj` erhöhen.
2. `DOTNET=/pfad/zu/dotnet ./veroeffentlichen.sh "Was ist neu"` – baut, signiert `version.json` mit `~/.wom-update/privat.pem`
   und lädt Setups und `version.json` per SFTP nach `it-pollak.com/updates/womoffice/` (`--probe` = nur vorbereiten).
3. Release auf GitHub anlegen (Setups + Anleitung.pdf).

Ablauf beim Benutzer (`src/Common/Aktualisierung.cs`): Signatur prüfen (ECDSA P-256, öffentlicher Schlüssel im Code) → neuere Version?
→ Rückfrage → passendes Setup (x64/arm64) laden → SHA-256 prüfen → `WomOffice-Setup-<Version>-<arch>.exe /update /pid <PID> /start <WomText|WomCalc>.exe`.
Das Setup wartet, bis alle WomText-/WomCalc-Fenster geschlossen sind (beendet nichts ohne Rückfrage), installiert still und startet das Programm neu.

## Selbsttest (Entwicklung)
`test/Selbsttest.cmd` in Windows doppelklicken – prüft docx/xlsx lesen+schreiben, Brief, Formeln und Druckaufbau ohne Oberfläche
(`WomOffice.exe /selbsttest <Ordner>`), Ergebnis in `test/ergebnis/selbsttest.txt`. Dateien in `test/ergebnis/proben/` werden mitgeprüft.

## Lizenz

© Christian Pollak – alle Rechte vorbehalten (siehe [LICENSE](LICENSE)). Der Quellcode ist zur Ansicht veröffentlicht; Weitergabe und Weiterverwendung nur mit Erlaubnis.

Verwendete Bibliotheken: [ClosedXML](https://github.com/ClosedXML/ClosedXML) und [Open XML SDK](https://github.com/dotnet/Open-XML-SDK) (beide MIT-Lizenz).

