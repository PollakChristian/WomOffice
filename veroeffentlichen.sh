#!/usr/bin/env bash
# Neue WomOffice-Version an alle Kunden verteilen (automatisches Update).
#
#   1. Versionsnummer in src/WomOffice.csproj erhöhen (z. B. <Version>1.1.0</Version>)
#   2. DOTNET=/pfad/zu/dotnet ./veroeffentlichen.sh "Was ist neu (erscheint beim Kunden im Update-Dialog)"
#
# Das Skript baut beide Setups (build.sh), legt sie mit Versionsnummer im Namen in dist/update/ ab,
# schreibt version.json (Version, Datum, Hinweise, SHA-256 je Setup), signiert sie mit dem privaten
# Schlüssel ~/.wom-update/privat.pem und lädt alles per SFTP nach  <Homepage-Zielordner>/updates/womoffice/
# (Zugangsdaten aus ../Homepage/daten/upload.json, das Strato-Kennwort tippst du selbst ein).
# Die Programme beim Kunden finden die neue Version beim nächsten Start.
#
# Optionen:  --ohne-bauen   vorhandene dist/WomOffice-Setup-*.exe verwenden (müssen zur Version passen!)
#            --probe        alles vorbereiten und prüfen, aber nichts hochladen
#
# WICHTIG: ~/.wom-update/privat.pem sicher aufbewahren (z. B. im Passwort-Manager oder auf einem USB-Stick).
# Geht er verloren, akzeptieren die installierten Programme keine Updates mehr – dann müssten alle Kunden
# einmal von Hand ein neues Setup installieren. Gerät er in fremde Hände, könnte jemand gefälschte Updates signieren.
set -euo pipefail
cd "$(dirname "$0")"

HINWEISE=""; BAUEN=1; PROBE=0
for a in "$@"; do
  case "$a" in
    --ohne-bauen) BAUEN=0 ;;
    --probe) PROBE=1 ;;
    -*) echo "Unbekannte Option: $a" >&2; exit 2 ;;
    *) HINWEISE="$a" ;;
  esac
done

SCHLUESSEL="$HOME/.wom-update/privat.pem"
KONFIG="../Homepage/daten/upload.json"
VERSION="$(sed -n 's:.*<Version>\(.*\)</Version>.*:\1:p' src/WomOffice.csproj | head -1)"
[ -f "$SCHLUESSEL" ] || { echo "Privater Schlüssel fehlt: $SCHLUESSEL" >&2; exit 1; }
[ -f "$KONFIG" ] || { echo "Zugangsdaten fehlen: $KONFIG" >&2; exit 1; }
if [ -z "$HINWEISE" ]; then
  echo "Bitte kurz angeben, was neu ist, z. B.:  ./veroeffentlichen.sh \"Mahnungen per E-Mail, Fehler beim Lager behoben\"" >&2
  exit 2
fi
echo "== WomOffice $VERSION veröffentlichen"

# 1) Bauen
if [ "$BAUEN" = 1 ]; then ./build.sh; fi
for ARCH in x64 arm64; do
  [ -f "dist/WomOffice-Setup-$ARCH.exe" ] || { echo "dist/WomOffice-Setup-$ARCH.exe fehlt – erst bauen." >&2; exit 1; }
done

# 2) Update-Ordner mit versionierten Dateinamen
UPD="dist/update"
rm -rf "$UPD"; mkdir -p "$UPD"
for ARCH in x64 arm64; do cp "dist/WomOffice-Setup-$ARCH.exe" "$UPD/WomOffice-Setup-$VERSION-$ARCH.exe"; done

# 3) version.json schreiben
python3 - "$UPD" "$VERSION" "$HINWEISE" <<'PY'
import hashlib, json, os, sys, datetime
upd, version, hinweise = sys.argv[1:4]
dateien = {}
for arch in ("x64", "arm64"):
    name = f"WomOffice-Setup-{version}-{arch}.exe"
    pfad = os.path.join(upd, name)
    dateien[arch] = {"name": name, "sha256": hashlib.sha256(open(pfad, "rb").read()).hexdigest(), "groesse": os.path.getsize(pfad)}
info = {"version": version, "datum": datetime.date.today().isoformat(), "hinweise": hinweise, "dateien": dateien}
open(os.path.join(upd, "version.json"), "w", encoding="utf-8").write(json.dumps(info, ensure_ascii=False, indent=2) + "\n")
PY

# 4) Signieren und sofort gegenprüfen
openssl dgst -sha256 -sign "$SCHLUESSEL" "$UPD/version.json" | base64 | tr -d '\n' > "$UPD/version.json.sig"
openssl ec -in "$SCHLUESSEL" -pubout -out "$UPD/.pub.pem" 2>/dev/null
base64 -d < "$UPD/version.json.sig" > "$UPD/.sig.der" 2>/dev/null || base64 -D < "$UPD/version.json.sig" > "$UPD/.sig.der"
openssl dgst -sha256 -verify "$UPD/.pub.pem" -signature "$UPD/.sig.der" "$UPD/version.json" >/dev/null \
  || { echo "Signatur-Prüfung fehlgeschlagen!" >&2; exit 1; }
rm -f "$UPD/.pub.pem" "$UPD/.sig.der"
echo "== Signiert:"; cat "$UPD/version.json"

if [ "$PROBE" = 1 ]; then echo "== Probe: nichts hochgeladen. Dateien liegen in $UPD/"; exit 0; fi

# 5) Hochladen (Setups zuerst, version.json zuletzt – so sehen Kunden die neue Version erst, wenn alles da ist)
read -r HOST BENUTZER ZIEL < <(python3 -c '
import json,sys; k=json.load(open(sys.argv[1]))
print(k["host"], k["benutzer"], (k.get("zielordner","/").strip("/") or "."))' "$KONFIG")
REMOTE="$ZIEL/updates/womoffice"
[ "$ZIEL" = "." ] && REMOTE="updates/womoffice"
echo
echo "== Hochladen nach $BENUTZER@$HOST:$REMOTE"
echo "Wenn nach dem Kennwort gefragt wird: Strato-Kennwort eintippen (bleibt unsichtbar) und Enter."
sftp -o StrictHostKeyChecking=accept-new -o ConnectTimeout=20 "$BENUTZER@$HOST" <<EOF
-mkdir $ZIEL
-mkdir $ZIEL/updates
-mkdir $REMOTE
put $UPD/WomOffice-Setup-$VERSION-x64.exe $REMOTE/WomOffice-Setup-$VERSION-x64.exe
put $UPD/WomOffice-Setup-$VERSION-arm64.exe $REMOTE/WomOffice-Setup-$VERSION-arm64.exe
put $UPD/version.json.sig $REMOTE/version.json.sig
put $UPD/version.json $REMOTE/version.json
bye
EOF
echo
echo "== Fertig. Prüfen: https://www.it-pollak.com/updates/womoffice/version.json"
echo "   Alte Setups liegen weiter auf dem Server und können bei Bedarf gelöscht werden."
