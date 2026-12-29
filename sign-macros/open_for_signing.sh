#!/usr/bin/env bash
set -euo pipefail

usage() {
    cat <<'EOF'
Открыть ODF-документ со встроенными макросами для ручного подписания в GUI.
Команда не добавляет подпись автоматически.

Использование:
  open_for_signing.sh файл.ods
  OFFICE_BIN=/путь/к/alteroffice open_for_signing.sh файл.ods

Поддерживаются .ods, .odt, .odp, .ots, .ott и .otp.
EOF
}

if [[ "${1:-}" == "-h" || "${1:-}" == "--help" ]]; then
    usage
    exit 0
fi
if (( $# != 1 )); then
    usage >&2
    exit 2
fi

FILE="$1"
if [[ ! -f "$FILE" ]]; then
    printf 'Ошибка: файл не найден: %s\n' "$FILE" >&2
    exit 1
fi

case "${FILE##*.}" in
    ods|ODS|odt|ODT|odp|ODP|ots|OTS|ott|OTT|otp|OTP) ;;
    *)
        printf 'Ошибка: ожидается ODF-файл (.ods/.odt/.odp/.ots/.ott/.otp), получен: %s\n' "$FILE" >&2
        printf 'Отдельные .py подписывать этим способом нельзя.\n' >&2
        exit 2
        ;;
esac

if [[ "$FILE" = /* ]]; then
    TARGET="$FILE"
else
    TARGET="$PWD/$FILE"
fi

if [[ -n "${OFFICE_BIN:-}" ]]; then
    OFFICE="$OFFICE_BIN"
else
    OFFICE=''
    for candidate in aoffice alteroffice libreoffice soffice; do
        if command -v "$candidate" >/dev/null 2>&1; then
            OFFICE="$candidate"
            break
        fi
    done
fi

if [[ -z "$OFFICE" ]]; then
    printf 'Ошибка: офисное приложение не найдено. Задайте OFFICE_BIN=/путь/к/команде.\n' >&2
    exit 1
fi

printf 'Открываю %s в %s. Выполните подписание в интерфейсе приложения; автоматически файл не подписывается.\n' \
    "$TARGET" "$OFFICE"
exec "$OFFICE" "$TARGET"
