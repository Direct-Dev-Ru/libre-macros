#!/usr/bin/env bash
set -euo pipefail

usage() {
    cat <<'EOF'
Создать локальный самоподписанный сертификат для подписи макросов (требуется OpenSSL).

Использование:
  create_signing_cert.sh [каталог_вывода] [срок_в_днях]

По умолчанию:
  каталог: ~/.local/share/sign-macros
  срок:    365 дней

Создаёт macro-signing-key.pem, macro-signing-cert.pem и
macro-signing-cert.p12. Закрытые файлы не перезаписываются.
EOF
}

if [[ "${1:-}" == "-h" || "${1:-}" == "--help" ]]; then
    usage
    exit 0
fi
if (( $# > 2 )); then
    usage >&2
    exit 2
fi

OUT_DIR="${1:-${HOME}/.local/share/sign-macros}"
DAYS="${2:-365}"

if [[ ! "$DAYS" =~ ^[0-9]+$ ]] || (( DAYS < 1 || DAYS > 3650 )); then
    printf 'Ошибка: срок должен быть целым числом от 1 до 3650 дней.\n' >&2
    exit 2
fi
if ! command -v openssl >/dev/null 2>&1; then
    printf 'Ошибка: OpenSSL не найден в PATH.\n' >&2
    exit 1
fi

mkdir -p -- "$OUT_DIR"
OUT_DIR="$(cd -- "$OUT_DIR" && pwd -P)"
KEY_OUT="$OUT_DIR/macro-signing-key.pem"
CERT_OUT="$OUT_DIR/macro-signing-cert.pem"
P12_OUT="$OUT_DIR/macro-signing-cert.p12"

for path in "$KEY_OUT" "$CERT_OUT" "$P12_OUT"; do
    if [[ -e "$path" || -L "$path" ]]; then
        printf 'Ошибка: файл уже существует, ничего не перезаписано: %s\n' "$path" >&2
        exit 1
    fi
done

umask 077
TMP_DIR="$(mktemp -d "$OUT_DIR/.signing-cert.XXXXXXXX")"
cleanup() {
    rm -rf -- "$TMP_DIR"
}
trap cleanup EXIT HUP INT TERM

cat > "$TMP_DIR/openssl.cnf" <<'EOF'
[req]
prompt = yes
distinguished_name = distinguished_name
x509_extensions = code_signing
default_md = sha256

[distinguished_name]
C = Country Name (2 letter code)
C_default = RU
O = Organization Name
O_default = Local self-signed macro signer
CN = Common Name
CN_default = Local Macro Signing Certificate

[code_signing]
basicConstraints = critical,CA:FALSE
keyUsage = critical,digitalSignature
extendedKeyUsage = critical,codeSigning
subjectKeyIdentifier = hash
authorityKeyIdentifier = keyid,issuer
EOF

printf 'Создание зашифрованного закрытого ключа RSA-3072. Задайте сильную парольную фразу.\n'
openssl genpkey \
    -algorithm RSA \
    -pkeyopt rsa_keygen_bits:3072 \
    -aes-256-cbc \
    -out "$TMP_DIR/macro-signing-key.pem"

printf '\nСоздание самоподписанного сертификата Code Signing.\n'
openssl req \
    -new -x509 \
    -key "$TMP_DIR/macro-signing-key.pem" \
    -sha256 \
    -days "$DAYS" \
    -config "$TMP_DIR/openssl.cnf" \
    -out "$TMP_DIR/macro-signing-cert.pem"

printf '\nЭкспорт в PKCS#12. Задайте отдельный пароль для .p12.\n'
openssl pkcs12 \
    -export \
    -name 'Local Macro Signing Certificate' \
    -inkey "$TMP_DIR/macro-signing-key.pem" \
    -in "$TMP_DIR/macro-signing-cert.pem" \
    -out "$TMP_DIR/macro-signing-cert.p12"

chmod 600 "$TMP_DIR/macro-signing-key.pem" "$TMP_DIR/macro-signing-cert.p12"
chmod 644 "$TMP_DIR/macro-signing-cert.pem"

mv -- "$TMP_DIR/macro-signing-key.pem" "$KEY_OUT"
mv -- "$TMP_DIR/macro-signing-cert.pem" "$CERT_OUT"
mv -- "$TMP_DIR/macro-signing-cert.p12" "$P12_OUT"
chmod 600 "$KEY_OUT" "$P12_OUT"
chmod 644 "$CERT_OUT"

printf '\nСертификат создан. Проверьте отпечаток SHA-256 и сохраните его отдельно:\n'
openssl x509 -in "$CERT_OUT" -noout -fingerprint -sha256 -subject -dates -ext extendedKeyUsage
printf '\nПубличный сертификат: %s\nЗакрытый ключ:        %s\nPKCS#12 для импорта:   %s\n' \
    "$CERT_OUT" "$KEY_OUT" "$P12_OUT"
printf 'Никому не передавайте закрытый ключ и файл .p12.\n'
