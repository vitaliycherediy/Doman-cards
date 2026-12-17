#!/usr/bin/env python3
"""Собирает data.js и папку images/ из Excel-таблицы и архива с картинками.

Запуск из любой папки:
    python tools/build_data.py "Картки Домана.xlsx" "Картки Домана - усі категорії.zip"

Нужны пакеты: openpyxl и Pillow (pip install openpyxl pillow).

Таблица: один лист, первая колонка «№», дальше по паре колонок на категорию
(украинское название, английское название). Архив: папка на категорию,
файлы «NN слово.png». Картинка связана со словом через категорию и номер.
"""
import io
import json
import sys
import unicodedata
import zipfile
from pathlib import Path

import openpyxl
from PIL import Image

ROOT = Path(__file__).resolve().parent.parent

# Украинское название категории в таблице -> (латинская папка, номер карточки для обложки)
CATEGORIES = {
    "Одяг": ("clothes", 1),
    "Взуття": ("footwear", 4),
    "Побутова техніка": ("appliances", 2),
    "Посуд": ("dishes", 3),
    "Кімнати": ("rooms", 4),
    "Дерева": ("trees", 12),
    "Кущі": ("shrubs", 7),
    "Квіти": ("flowers", 4),
    "Птахи": ("birds", 10),
    "Професії": ("jobs", 5),
    "Емоції": ("emotions", 1),
    "Водойми": ("water", 7),
    "Планети": ("planets", 6),
    "Дієслова": ("verbs", 6),
    "Країни (прапори)": ("countries", 1),
    "Погода": ("weather", 7),
    "Транспорт": ("transport", 8),
    "Частини тіла": ("body", 10),
    "У місті": ("city", 5),
    "Геометричні фігури": ("shapes", 5),
    "Знаки": ("punctuation", 5),
}


def zip_name(info):
    """Имя файла в архиве: архивы с Windows пишут кириллицу в cp866."""
    name = info.filename
    if not info.flag_bits & 0x800:
        raw = name.encode("cp437")
        for enc in ("utf-8", "cp866"):
            try:
                name = raw.decode(enc)
                break
            except UnicodeDecodeError:
                pass
    return unicodedata.normalize("NFC", name)


def clean(value):
    return unicodedata.normalize("NFC", str(value)).strip()


def main(xlsx_path, zip_path):
    sheet = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True).worksheets[0]
    rows = [r for r in sheet.iter_rows(values_only=True) if any(c is not None for c in r)]
    header = [clean(c) if c is not None else "" for c in rows[0]]

    archive = zipfile.ZipFile(zip_path)
    pictures = {}
    for info in archive.infolist():
        parts = zip_name(info).split("/")
        if info.is_dir() or len(parts) != 2 or not parts[1].lower().endswith(".png"):
            continue
        number = parts[1].split(" ", 1)[0]
        if number.isdigit():
            pictures[(parts[0], int(number))] = info

    categories = []
    pairs = [c for c in range(1, len(header) - 1, 2) if header[c] in CATEGORIES]
    for index, col in enumerate(pairs):
        uk_name, en_name = header[col], header[col + 1]
        slug, cover_number = CATEGORIES[uk_name]
        cards = []
        for row in rows[1:]:
            number = row[0]
            if not isinstance(number, int) or not row[col]:
                continue
            info = pictures.get((uk_name, number))
            if info is None:
                sys.exit(f"Нет картинки для «{uk_name}» №{number} ({row[col]})")
            rel = f"images/{slug}/{number:02d}.png"
            target = ROOT / rel
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(archive.read(info))
            cards.append({"uk": clean(row[col]), "en": clean(row[col + 1]), "img": rel})

        cover = f"images/{slug}/cover.webp"
        with Image.open(io.BytesIO(archive.read(pictures[(uk_name, cover_number)]))) as im:
            im = im.convert("RGB")
            im.thumbnail((256, 256))
            im.save(ROOT / cover, "WEBP", quality=86)

        categories.append({
            "id": slug,
            "uk": uk_name,
            "en": en_name,
            "hue": round((index * 137.508 + 20) % 360),  # свой цвет у каждой категории
            "cover": cover,
            "cards": cards,
        })

    missing = sorted(set(CATEGORIES) - {c["uk"] for c in categories})
    if missing:
        sys.exit("В таблице нет категорий: " + ", ".join(missing))

    out = ["// Собрано tools/build_data.py из Excel-таблицы. Руками не править: пересоберите.",
           "window.DOMAN_DATA = {categories: ["]
    for cat in categories:
        head = {k: v for k, v in cat.items() if k != "cards"}
        out.append("  " + json.dumps(head, ensure_ascii=False)[:-1] + ', "cards": [')
        out.extend("    " + json.dumps(card, ensure_ascii=False) + "," for card in cat["cards"])
        out.append("  ]},")
    out.append("]};")
    (ROOT / "data.js").write_text("\n".join(out) + "\n", encoding="utf-8")

    total = sum(len(c["cards"]) for c in categories)
    print(f"Готово: {len(categories)} категорий, {total} карточек.")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])
