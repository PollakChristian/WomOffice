#!/usr/bin/env bash
# Baut alles für die Weitergabe (funktioniert auf macOS, Linux und Windows/Git-Bash):
#   dist/WomOffice-Setup-x64.exe    Installationsprogramm für normale Intel/AMD-PCs
#   dist/WomOffice-Setup-arm64.exe  Installationsprogramm für ARM-PCs (Snapdragon, Parallels auf Apple Silicon)
#   dist/Anleitung.html / .pdf      bebilderte Anleitung (PDF nur, wenn Edge oder Chrome vorhanden ist)
#   dist/WomOffice-Paket.zip        alles zusammen
# Benötigt das .NET 10 SDK. Eigener Pfad zu dotnet:  DOTNET=/pfad/zu/dotnet ./build.sh
# Nur eine Architektur:  ARCHS=arm64 ./build.sh
set -euo pipefail
cd "$(dirname "$0")"
DOTNET="${DOTNET:-dotnet}"
ARCHS="${ARCHS:-x64 arm64}"
export DOTNET_CLI_TELEMETRY_OPTOUT=1
WORK="$PWD/obj/pack"
# Versionsnummer steht nur in src/WomOffice.csproj – das Setup übernimmt sie (wichtig für die Update-Prüfung)
VERSION="$(sed -n 's:.*<Version>\(.*\)</Version>.*:\1:p' src/WomOffice.csproj | head -1)"

rm -rf dist "$WORK"
mkdir -p dist "$WORK"

# 1) Anleitung: Bilder als Base64 einbetten -> eine einzige, offline lesbare Datei
perl -MMIME::Base64 -pe '
  BEGIN {
    sub b64 { local $/; open my $f, "<:raw", $_[0] or die "$_[0]"; encode_base64(<$f>, "") }
    $L = b64("src/Assets/logo-shield.png"); $F = b64("src/Assets/logo-full.jpg");
    $T = b64("src/Assets/text-256.png");    $B = b64("src/Assets/tabelle-256.png");
  }
  s{\.\./src/Assets/logo-shield\.png}{data:image/png;base64,$L}g;
  s{\.\./src/Assets/logo-full\.jpg}{data:image/jpeg;base64,$F}g;
  s{\.\./src/Assets/text-256\.png}{data:image/png;base64,$T}g;
  s{\.\./src/Assets/tabelle-256\.png}{data:image/png;base64,$B}g;
' installer/Anleitung.src.html > dist/Anleitung.html

for B in "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge" \
         "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome" \
         "/c/Program Files (x86)/Microsoft/Edge/Application/msedge.exe"; do
  if [ -x "$B" ]; then
    "$B" --headless=new --disable-gpu --no-pdf-header-footer \
         --print-to-pdf="$PWD/dist/Anleitung.pdf" "file://$PWD/dist/Anleitung.html" >/dev/null 2>&1 || true
    break
  fi
done

# 2) Deinstallationsprogramm (.NET Framework 4.8, für alle Architekturen gleich)
"$DOTNET" build setup/WomOffice.Setup.csproj -c Release -p:SetupMode=Uninstall -p:Version="$VERSION" \
  -p:IntermediateOutputPath="$WORK/obj-uninstall/" -o "$WORK/uninstall" -v quiet -nologo

# 3) Pro Architektur: Programm veröffentlichen und ins Setup einbetten
for ARCH in $ARCHS; do
  PAYLOAD="$WORK/payload-$ARCH"
  "$DOTNET" publish src/WomOffice.csproj -c Release -r "win-$ARCH" -o "$PAYLOAD" -p:DebugType=none -v quiet -nologo
  rm -f "$PAYLOAD"/*.xml "$PAYLOAD"/*.pdb
  cp "$WORK/uninstall/Deinstallieren.exe" dist/Anleitung.html src/Assets/text.ico src/Assets/tabelle.ico "$PAYLOAD/"

  "$DOTNET" build setup/WomOffice.Setup.csproj -c Release -p:SetupMode=Install -p:Version="$VERSION" -p:PayloadDir="$PAYLOAD" \
    -p:IntermediateOutputPath="$WORK/obj-setup-$ARCH/" -o "$WORK/setup-$ARCH" -v quiet -nologo
  cp "$WORK/setup-$ARCH/WomOffice-Setup.exe" "dist/WomOffice-Setup-$ARCH.exe"
  echo "Fertig: dist/WomOffice-Setup-$ARCH.exe"
done

(cd dist && zip -qr WomOffice-Paket.zip WomOffice-Setup-*.exe Anleitung.*)
ls -lh dist
