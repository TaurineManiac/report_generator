"""Вспомогательная нормализация входа для /ingest-report.

Сканирует input/, копирует изображения в intermediate/assets/ под
осмысленными именами и печатает инвентарь + превью табличных данных,
чтобы агент мог составить content.json, не выдумывая числа.

Использование:
    py -3 ingest.py
"""
from __future__ import annotations

import json
import re
import shutil
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
INPUT = ROOT / "input"
ASSETS = ROOT / "intermediate" / "assets"

IMG_EXT = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".svg", ".emf", ".wmf"}
DATA_EXT = {".xlsx", ".xls", ".csv", ".json"}


def _slug(name: str) -> str:
    s = re.sub(r"[^\w]+", "_", name.lower()).strip("_")
    return s or "file"


def copy_images():
    ASSETS.mkdir(parents=True, exist_ok=True)
    copied = []
    src_dir = INPUT / "03_images"
    if not src_dir.is_dir():
        return copied
    for i, f in enumerate(sorted(src_dir.iterdir()), 1):
        if f.suffix.lower() in IMG_EXT:
            dst = ASSETS / f"fig_{i}_{_slug(f.stem)}{f.suffix.lower()}"
            shutil.copy2(f, dst)
            copied.append({"from": str(f), "to": f"assets/{dst.name}"})
    return copied


def preview_data():
    previews = []
    data_dir = INPUT / "02_data"
    if not data_dir.is_dir():
        return previews
    for f in sorted(data_dir.iterdir()):
        ext = f.suffix.lower()
        try:
            if ext in (".xlsx", ".xls"):
                import pandas as pd
                df = pd.read_excel(f, nrows=10)
                previews.append({"file": f.name, "columns": list(df.columns),
                                 "head": df.head(10).to_dict("records")})
            elif ext == ".csv":
                import pandas as pd
                df = pd.read_csv(f, nrows=10)
                previews.append({"file": f.name, "columns": list(df.columns),
                                 "head": df.head(10).to_dict("records")})
            elif ext == ".json":
                previews.append({"file": f.name,
                                 "json": json.loads(f.read_text(encoding="utf-8"))})
        except Exception as e:
            previews.append({"file": f.name, "error": str(e)})
    return previews


def inventory():
    inv = {}
    for sub in sorted(INPUT.iterdir()):
        if sub.is_dir():
            inv[sub.name] = sorted(p.name for p in sub.iterdir() if p.is_file())
    tz = INPUT / "tz.md"
    inv["tz.md"] = "есть" if tz.is_file() else "НЕТ — напишите ТЗ"
    return inv


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    if not INPUT.is_dir():
        print("Папка input/ не найдена — создайте структуру проекта.")
        return 1
    report = {
        "inventory": inventory(),
        "images_copied": copy_images(),
        "data_preview": preview_data(),
    }
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
