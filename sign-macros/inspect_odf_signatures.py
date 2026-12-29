#!/usr/bin/env python3
"""Inspect ODF signature entries and embedded macro paths (does not verify signatures)."""

import argparse
import sys
import zipfile
from pathlib import Path


def inspect(path: Path) -> int:
    try:
        with zipfile.ZipFile(path) as archive:
            names = archive.namelist()
    except (OSError, zipfile.BadZipFile) as exc:
        print(f"Ошибка: не удалось прочитать ZIP/ODF-файл: {exc}", file=sys.stderr)
        return 2

    lower_names = {name.lower(): name for name in names}
    macro_signature = lower_names.get("meta-inf/macrosignatures.xml")
    document_signature = lower_names.get("meta-inf/documentsignatures.xml")
    macro_paths = sorted(
        name
        for name in names
        if name.lower().startswith(("scripts/", "basic/")) and not name.endswith("/")
    )

    print(f"Файл: {path}")
    print(f"Подпись scripting-контента: {'есть (' + macro_signature + ')' if macro_signature else 'нет'}")
    print(f"Подпись содержимого документа: {'есть (' + document_signature + ')' if document_signature else 'нет'}")
    print(f"Файлов в Scripts/ или Basic/: {len(macro_paths)}")
    for name in macro_paths[:20]:
        print(f"  {name}")
    if len(macro_paths) > 20:
        print(f"  … и ещё {len(macro_paths) - 20}")
    print("Важно: наличие XML-файла подписи не доказывает её криптографическую действительность или доверие AlterOffice.")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("file", type=Path, help="ODF-файл (.ods, .odt, .odp и т. п.)")
    args = parser.parse_args()
    if not args.file.is_file():
        print(f"Ошибка: файл не найден: {args.file}", file=sys.stderr)
        return 2
    return inspect(args.file)


if __name__ == "__main__":
    raise SystemExit(main())
