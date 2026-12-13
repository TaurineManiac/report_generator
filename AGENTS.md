# AGENTS.md — instructions for AI agents / инструкции для ИИ-агентов

This repository is an academic report generator (.docx) compliant with
STP BGUIR 01-2024. / Этот репозиторий — генератор академических отчётов
(.docx) по СТП БГУИР 01-2024.

## English

### Pipeline

```
input/ → intermediate/content.json → generate.py → output/report.docx
```

Your job as an agent: build `intermediate/content.json` per
`templates/content-schema.json` from the `input/` materials and
(usually) run the generation. Document formatting is NEVER done by
hand — only via `generate.py`.

### Steps

1. Read `input/tz.md` — topic, requirements, student data.
2. Inspect `input/01_source/` (code), `input/02_data/` (xlsx/csv/json —
   the source of all numbers), `input/04_text/` (drafts),
   `input/05_sources/` (references).
3. Run `python ingest.py` — it copies images from `input/03_images/`
   into `intermediate/assets/` and prints an inventory + data preview.
4. Write `intermediate/content.json` strictly per
   `templates/content-schema.json` (example: `intermediate/content.json.example`).
5. Run `python generate.py --input intermediate/content.json --output output/report.docx`
   (add `--no-word` on machines without MS Word / non-Windows).
6. Report the output path and any data gaps to the user.

### Hard rules

- NEVER invent numbers or facts. Numeric data comes only from
  `input/02_data/`. Missing data — leave null / skip and tell the user.
- Formatting requirements and common pitfalls: `.devin/rules/stp-bguir.md`;
  the full standard: `stp/STP_BGUIR_01-2024.md`. Read them before
  filling the JSON.
- `figures[].path` and appendix file paths are relative to the
  content.json directory (i.e. `assets/fig_1.png`).
- For IDEF0 diagrams, do not draw them manually: adapt
  `templates/idef0_spec.example.json`, validate with
  `python scripts/idef0_export.py --spec <spec.json> --validate-only`, then
  export PNG/SVG with `--out-dir`. Use diagram PNGs as ordinary figures;
  `--poster` output is a separate A4 graphical sheet.
- After content.json edits — regenerate; never edit the .docx manually.
- The report content is Russian-language; `doc_type` enum values
  (ДП, ДР, КП, курсовая, лабораторная, реферат) are in Russian.

## Русский

### Конвейер

```
input/ → intermediate/content.json → generate.py → output/report.docx
```

Твоя задача как агента — собрать `intermediate/content.json` по схеме
`templates/content-schema.json` из материалов `input/` и (обычно) запустить
генерацию. Форматирование документа НЕ делается вручную — только через
`generate.py`.

### Алгоритм

1. Прочитай `input/tz.md` — тема, требования, данные студента.
2. Изучи `input/01_source/` (код), `input/02_data/` (xlsx/csv/json — источник
   всех чисел), `input/04_text/` (черновики), `input/05_sources/` (литература).
3. Запусти `python ingest.py` — он скопирует картинки из `input/03_images/`
   в `intermediate/assets/` и выведет инвентарь + превью данных.
4. Сформируй `intermediate/content.json` строго по `templates/content-schema.json`
   (пример — `intermediate/content.json.example`).
5. Запусти `python generate.py --input intermediate/content.json --output output/report.docx`
   (на машине без MS Word / не на Windows добавь `--no-word`).
6. Сообщи пользователю путь к готовому файлу и любые пробелы в данных.

### Жёсткие правила

- НЕ выдумывай числа и факты. Числовые данные — только из `input/02_data/`.
  Чего-то не хватает — оставь null / пропусти и скажи пользователю.
- Требования к оформлению и типичные ошибки — `.devin/rules/stp-bguir.md`,
  полный стандарт — `stp/STP_BGUIR_01-2024.md`. Читай их перед заполнением JSON.
- Пути к рисункам (`figures[].path`) и файлам приложений — относительно
  каталога, где лежит content.json (т.е. `assets/fig_1.png`).
- IDEF0-диаграммы не рисуются вручную: адаптируй
  `templates/idef0_spec.example.json`, проверь
  `python scripts/idef0_export.py --spec <spec.json> --validate-only`, затем
  выгрузи PNG/SVG через `--out-dir`. PNG диаграмм вставляются как обычные
  рисунки; результат `--poster` — отдельный графический лист А4.
- После правок content.json — перегенерируй документ, не правь .docx руками.
