#!/bin/bash
# Compila "Convertir a XLSX" (Android 8+) sin Gradle: solo necesita el JDK y el Android SDK.
#   KEYSTORE=/ruta/llave.keystore KEY_ALIAS=alias ./build.sh
# La contraseña la pide apksigner (o ponla en KS_PASS para no escribirla).
set -euo pipefail
cd "$(dirname "$0")"
SDK=${ANDROID_HOME:-$HOME/tools/android-sdk}
JDK=${JAVA_HOME:-$HOME/tools/jdk}
export PATH="$JDK/bin:$PATH"
BT=$(ls -d "$SDK"/build-tools/* | sort -V | tail -1)
JAR=$(ls "$SDK"/platforms/*/android.jar | sort -V | tail -1)
KEYSTORE=${KEYSTORE:-$HOME/bluenet-tv/app/bluenet.keystore}
KEY_ALIAS=${KEY_ALIAS:-bluenet}
rm -rf build && mkdir -p build/classes build/dex
"$BT/aapt2" link -I "$JAR" --manifest AndroidManifest.xml -o build/base.apk
javac --release 8 -nowarn -classpath "$JAR" -d build/classes $(find src -name '*.java')
"$BT/d8" --release --min-api 26 --lib "$JAR" --output build/dex $(find build/classes -name '*.class')
(cd build/dex && zip -q ../base.apk classes.dex)
"$BT/zipalign" -f 4 build/base.apk build/alineado.apk
PASS=()
if [ -n "${KS_PASS:-}" ]; then PASS=(--ks-pass env:KS_PASS --key-pass env:KS_PASS); fi
"$BT/apksigner" sign --ks "$KEYSTORE" --ks-key-alias "$KEY_ALIAS" "${PASS[@]}" \
  --out Convertir-XLSX.apk build/alineado.apk
rm -f Convertir-XLSX.apk.idsig
echo "Listo: $(pwd)/Convertir-XLSX.apk"
