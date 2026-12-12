#!/usr/bin/env bash
# macOS uygulamasını Developer ID ile imzalar, Apple'ın noter onayına (notarization) gönderir ve onayı pakete ekler.
# Böylece internetten indirilen uygulama "bilinmeyen geliştirici / zararlı yazılım" uyarısı vermeden açılır.
#
# Kullanım:
#   tools/macos_imzala.sh imzala  <Uygulama.app>          imzalar (hardened runtime + entitlements)
#   tools/macos_imzala.sh noter   <Uygulama.app|.dmg|.zip> noter onayına gönderir, onaylanınca ekler (staple)
#   tools/macos_imzala.sh dmg     <Uygulama.app> <çıktı.dmg> [birim adı]   imzalı DMG üretir
#   tools/macos_imzala.sh zip     <Uygulama.app> <çıktı.zip>              dağıtım zip'i üretir
#   tools/macos_imzala.sh hepsi   <Uygulama.app>          imzala + noter (en sık kullanılan)
#   tools/macos_imzala.sh surum   <etiket> [--yukle]      GitHub'daki sürümün Mac dosyalarını (zip/dmg) indirir, imzalar,
#                                                         noter onayından geçirir; --yukle ile sürümdeki dosyaların yerine koyar
#
# Sürüm akışı: GitHub Actions uygulamayı imzasız derleyip sürüme ekler; ardından BU MAC'TE (sertifika Anahtar
# Zinciri'nde, noter girişi "AKY-noter" profilinde) proje klasöründe:  tools/macos_imzala.sh surum v1.2.3 --yukle
#
# Ayarlar (ortam değişkenleri):
#   SIGN_ID            İmza kimliği. Varsayılan: "Developer ID Application" (anahtar zincirinde tek olan kullanılır)
#   ENTITLEMENTS       Entitlements dosyası. Varsayılan: bu betiğin yanındaki macos.entitlements
#   NOTARY_PROFILE     Noter girişi profili. Varsayılan: "AKY-noter" (bkz. xcrun notarytool store-credentials)
set -euo pipefail

BETIK_KLASORU="$(cd "$(dirname "$0")" && pwd)"
SIGN_ID="${SIGN_ID:-Developer ID Application}"
ENTITLEMENTS="${ENTITLEMENTS:-$BETIK_KLASORU/macos.entitlements}"

hata() { echo "HATA: $*" >&2; exit 1; }

noter_giris() {
  NOTER_GIRIS=(--keychain-profile "${NOTARY_PROFILE:-AKY-noter}")
}

imzala() {
  local app="${1%/}"
  [ -d "$app" ] || hata "Uygulama bulunamadı: $app"
  [ -f "$ENTITLEMENTS" ] || hata "Entitlements dosyası yok: $ENTITLEMENTS"
  echo "İmza kimliği: $SIGN_ID"

  # İçteki her Mach-O dosyası (kitaplıklar, .so, yardımcı programlar) en derinden başlayarak tek tek imzalanır.
  # --deep kullanılmaz: Apple önermiyor ve hardened runtime'ı iç dosyalara düzgün uygulamıyor.
  local sayi=0
  while IFS= read -r f; do
    if file -b "$f" | grep -q 'Mach-O'; then
      codesign --force --timestamp --options runtime --sign "$SIGN_ID" "$f" >/dev/null
      sayi=$((sayi + 1))
    fi
  done < <(find "$app/Contents" -type f ! -path "*/_CodeSignature/*" | awk -F/ '{print NF "\t" $0}' | sort -rn | cut -f2-)
  echo "$sayi iç dosya imzalandı"

  # Paket içindeki .framework klasörleri (ör. Python.framework)
  while IFS= read -r fw; do
    codesign --force --timestamp --options runtime --sign "$SIGN_ID" "$fw"
  done < <(find "$app/Contents" -type d -name "*.framework" | awk -F/ '{print NF "\t" $0}' | sort -rn | cut -f2-)

  # Son olarak uygulamanın kendisi, entitlements ile
  codesign --force --timestamp --options runtime --entitlements "$ENTITLEMENTS" --sign "$SIGN_ID" "$app"
  codesign --verify --deep --strict "$app"
  echo "İmzalandı: $app"
}

noter() {
  local hedef="${1%/}" gonderilen sonuc durum kimlik gecici=""
  [ -e "$hedef" ] || hata "Bulunamadı: $hedef"
  noter_giris
  if [ -d "$hedef" ]; then
    gecici="$(mktemp -d)"
    gonderilen="$gecici/$(basename "$hedef" .app).zip"
    ditto -c -k --keepParent "$hedef" "$gonderilen"
  else
    gonderilen="$hedef"
  fi

  echo "Apple'ın noter onayına gönderiliyor (genelde 1-10 dakika): $(basename "$hedef")"
  sonuc="$(xcrun notarytool submit "$gonderilen" "${NOTER_GIRIS[@]}" --wait --output-format json)"
  [ -n "$gecici" ] && rm -rf "$gecici"
  durum="$(printf '%s' "$sonuc" | python3 -c 'import json,sys; print(json.load(sys.stdin).get("status",""))')"
  kimlik="$(printf '%s' "$sonuc" | python3 -c 'import json,sys; print(json.load(sys.stdin).get("id",""))')"
  if [ "$durum" != "Accepted" ]; then
    echo "Noter onayı reddedildi ($durum). Apple'ın gerekçesi:" >&2
    xcrun notarytool log "$kimlik" "${NOTER_GIRIS[@]}" >&2 || true
    exit 1
  fi
  echo "Noter onayı alındı ($kimlik)"

  # Zip'e onay eklenemez; zip içindeki uygulamanın onayı Apple'dan çevrim içi doğrulanır.
  case "$hedef" in
    *.zip) ;;
    *) xcrun stapler staple "$hedef" && xcrun stapler validate "$hedef" ;;
  esac
  if [ -d "$hedef" ]; then
    spctl --assess --type execute --verbose=2 "$hedef"
  fi
}

dmg() {
  local app="${1%/}" cikti="$2" ad="${3:-$(basename "${1%/}" .app)}"
  rm -f "$cikti"
  hdiutil create -volname "$ad" -srcfolder "$app" -ov -format UDZO "$cikti"
  codesign --force --timestamp --sign "$SIGN_ID" "$cikti"
  echo "DMG hazır: $cikti"
}

zip_yap() {
  rm -f "$2"
  ditto -c -k --keepParent "${1%/}" "$2"
  echo "Zip hazır: $2"
}

surum() {
  local etiket="${1:?Sürüm etiketi gerekli, ör. v2.2.0}" yukle="${2:-}" is dosya ad k app mnt src
  is="$(mktemp -d)"
  echo "Sürüm $etiket indiriliyor..."
  gh release download "$etiket" --pattern '*macOS*' --dir "$is/indirilen"
  mkdir -p "$is/imzali"
  for dosya in "$is"/indirilen/*; do
    ad="$(basename "$dosya")"; k="$is/acilan/${ad%.*}"; mkdir -p "$k"
    echo; echo "=== $ad"
    case "$ad" in
      *.zip) ditto -x -k "$dosya" "$k" ;;
      *.dmg)
        mnt="$(mktemp -d)"
        hdiutil attach -nobrowse -readonly -mountpoint "$mnt" "$dosya" >/dev/null
        src="$(find "$mnt" -maxdepth 1 -name '*.app' | head -1)"
        ditto "$src" "$k/$(basename "$src")"
        hdiutil detach "$mnt" >/dev/null ;;
      *) echo "Atlandı (zip/dmg değil)"; continue ;;
    esac
    app="$(find "$k" -maxdepth 1 -name '*.app' | head -1)"
    [ -n "$app" ] || hata "$ad içinde .app bulunamadı"
    imzala "$app"
    noter "$app"
    case "$ad" in
      *.zip) zip_yap "$app" "$is/imzali/$ad" ;;
      *.dmg) dmg "$app" "$is/imzali/$ad" "$(basename "$app" .app)"; noter "$is/imzali/$ad" ;;
    esac
  done
  echo; echo "İmzalı dosyalar: $is/imzali"
  if [ "$yukle" = "--yukle" ]; then
    gh release upload "$etiket" "$is"/imzali/* --clobber
    echo "Sürümdeki dosyaların yerine imzalıları yüklendi: $etiket"
  else
    echo "Sürüme YÜKLENMEDİ. Yüklemek için komutu --yukle ile tekrar çalıştırın."
  fi
}

komut="${1:-}"; shift || true
case "$komut" in
  imzala) imzala "$@" ;;
  noter)  noter "$@" ;;
  dmg)    dmg "$@" ;;
  zip)    zip_yap "$@" ;;
  hepsi)  imzala "$1"; noter "$1" ;;
  surum)  surum "$@" ;;
  *) sed -n '2,20p' "$0"; exit 1 ;;
esac
