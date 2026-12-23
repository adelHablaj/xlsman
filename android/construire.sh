#!/usr/bin/env bash
# Construit l'APK avec les seuls outils du SDK Android (sans Gradle).
# Usage : construire.sh <sortie.apk> <numéro de version> [--debug-mode]
# Signature : variables CLE (fichier .p12), CLE_ALIAS, CLE_MOT_DE_PASSE
set -euo pipefail
sortie=$(realpath -m "$1"); version=$2; mode=${3:-}
cd "$(dirname "$0")/.."
bt=$(ls -d "$ANDROID_HOME"/build-tools/*[0-9] | sort -V | tail -1)
plateforme=$(ls -d "$ANDROID_HOME"/platforms/android-* | grep -E 'android-[0-9]+$' | sort -V | tail -1)/android.jar
t=$(mktemp -d); trap 'rm -rf "$t"' EXIT

mkdir -p "$t/assets/vendor" "$t/classes"
cp index.html app.js template.js outils.js styles.css "$t/assets/"
cp vendor/*.js "$t/assets/vendor/"
cp -r icons "$t/assets/"
cp manifest.webmanifest "$t/assets/"
cp -r android/res "$t/res"
mkdir -p "$t/res/drawable-nodpi"
cp icons/icon-512.png "$t/res/drawable-nodpi/icone.png"

"$bt/aapt2" compile --dir "$t/res" -o "$t/res.zip"
"$bt/aapt2" link $mode -o "$t/base.apk" -I "$plateforme" --manifest android/AndroidManifest.xml -A "$t/assets" \
  --min-sdk-version 26 --target-sdk-version 34 --version-code "$version" --version-name "1.$version" "$t/res.zip"
javac -encoding UTF-8 --release 8 -Xlint:-options -classpath "$plateforme" -d "$t/classes" android/src/ma/xlsman/*.java
find "$t/classes" -name '*.class' -print0 | xargs -0 "$bt/d8" --release --min-api 26 --lib "$plateforme" --output "$t"
(cd "$t" && zip -qj base.apk classes.dex)
"$bt/zipalign" -f -p 4 "$t/base.apk" "$t/aligne.apk"
"$bt/apksigner" sign --ks "$CLE" --ks-type PKCS12 --ks-key-alias "$CLE_ALIAS" --ks-pass env:CLE_MOT_DE_PASSE \
  --out "$sortie" "$t/aligne.apk"
"$bt/apksigner" verify --print-certs "$sortie"
"$bt/aapt2" dump badging "$sortie" | grep -E "^package|dkVersion|permission|launchable"
