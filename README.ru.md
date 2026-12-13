**[English](README.md)** | **Русский**

# report-generator

Генератор академических отчётов (.docx) по СТП БГУИР 01-2024:
курсовые, лабораторные, дипломные проекты, рефераты.

Скрипт **не требует нейросети**: он валидирует готовый `content.json`
и собирает из него документ. ИИ-агент нужен только чтобы заполнить
этот JSON по вашим материалам — но его можно заполнить и вручную
(схема — `templates/content-schema.json`).

```
input/ → (агент или руками) → intermediate/content.json → generate.py → output/report.docx
```

## Требования

- Python 3.11+
- `pip install -r requirements.txt`
- Windows + MS Word — только для авторазрыва таблиц и обновления
  содержания (постобработка через `scripts/word_postprocess.vbs`).
  Без Word или на Linux/macOS запускайте с флагом `--no-word`.

## Быстрый старт

```bash
pip install -r requirements.txt

# проверка на готовом примере
python generate.py --input intermediate/content.json.example --output output/example.docx --no-word
```

## Как пользоваться

### 1. Положить сырьё в `input/`

| Папка | Что класть |
|---|---|
| `input/` | `tz.md` — задание (тема, требования, что сделано), см. пример |
| `input/01_source/` | код проекта — любые языки, для описания реализации |
| `input/02_data/` | `xlsx`, `csv`, `json` — результаты экспериментов, таблицы |
| `input/03_images/` | скриншоты, схемы, графики (png, jpg, svg...) |
| `input/04_text/` | черновики, заметки для текста записки |
| `input/05_sources/` | pdf/тексты источников для списка литературы |

### 2. Собрать `intermediate/content.json`

Подробный гайд по работе с ИИ-агентами (локальный агент vs браузерный
чат, что прикреплять, готовый промпт) — `docs/AGENT_GUIDE.ru.md`.
Локальные агенты подхватывают инструкции из `AGENTS.md` автоматически.

Три способа — на выбор:

**a) В Devin / совместимом агенте.** Скиллы из `.devin/skills/`
подхватываются автоматически: вызовите `/ingest-report` — агент
прочитает `input/`, прогонит `ingest.py` (инвентарь + копия картинок
в `intermediate/assets/`) и сформирует `content.json` по схеме.

**b) Любой другой ИИ-агент.** Файл `.devin/skills/ingest-report/SKILL.md` —
это обычный промпт: покажите агенту его, `templates/content-schema.json`,
`stp/STP_BGUIR_01-2024.md` и ваши материалы из `input/` — и попросите
вернуть `content.json`. Правила оформления из `.devin/rules/stp-bguir.md`
тоже стоит передать.

**c) Вручную.** `intermediate/content.json` — обычный JSON по схеме
`templates/content-schema.json`, полный пример — `content.json.example`:

- `meta` — тема, автор, группа, специальность, год, тип работы
  (`doc_type`: ДП, ДР, КП, курсовая, лабораторная, реферат),
  опционально `department` и `supervisor` (подставляются в шаблоны `{{...}}`);
- `abstract`, `sections[].subsections[]` — абзацы (`paragraphs`),
  `formulas` (LaTeX), `tables`, `figures` (`path` относительно
  каталога content.json);
- `sources` — список `[{id, text}]` по ГОСТ 7.1-2003;
- `appendices` — `{letter, type, title, content}`; `content` — текст
  или путь к `.txt`/`.md` файлу.

Вспомогательный запуск (инвентарь `input/` + копия картинок):

```bash
python ingest.py
```

### 3. Сгенерировать документ

```bash
python generate.py --input intermediate/content.json --output output/report.docx
# без MS Word / не на Windows:
python generate.py --input intermediate/content.json --output output/report.docx --no-word
```

Или скилл `/build-report` — запустит генерацию и проверит результат.

### 4. Проверить документ

Скилл `/check-stp` — нормоконтроль готового `.docx` по чек-листу СТП.

## IDEF0-диаграммы

Дополнительный инструмент для функциональных моделей IDEF0 (основной
конвейер `generate.py` он не меняет):

- `tools/idef0_generator.html` — интерактивный редактор диаграмм в браузере;
  на вкладке «Спецификация» JSON открывается, правится и скачивается обратно;
- `templates/idef0_spec.example.json` — готовый пример спецификации, который
  удобно скопировать и заменить под свою предметную область;
  `templates/idef0-spec-schema.json` — JSON Schema для редакторов с
  автодополнением;
- `scripts/idef0_export.py` — проверка спецификации и экспорт SVG/PNG,
  листа А4 и таблиц ICOM через headless Chrome/Edge. Нестандартный путь
  к браузеру задаётся опцией `--chrome` или переменной `IDEF0_CHROME`.

Типовой запуск:

```bash
python scripts/idef0_export.py --spec intermediate/idef0_spec.json --validate-only
python scripts/idef0_export.py --spec intermediate/idef0_spec.json --out-dir intermediate/assets/idef0 --poster
```

PNG диаграмм вставляются в отчёт как обычные рисунки через `figures` в
`content.json` (например, `assets/idef0/idef0_A0.png`). Файлы
`*_poster.svg/png` — отдельный графический лист А4 с рамкой и основной
надписью, а не рисунок пояснительной записки. Таблицы стрелок лежат в
`*_icom.json`; для вставки в `content.json` им нужно добавить номер и
название таблицы. Размеры и имена всех выгруженных файлов собраны в
`*_manifest.json`; в PNG прописывается плотность 300 dpi (изменяется `--dpi`).

Экспортёр проверяет дубли кодов, неизвестные блоки, допустимость ветвлений
и согласованность внешних стрелок декомпозиции с интерфейсом родительского
блока. Ошибки валидации нельзя игнорировать: при них модель противоречит
IDEF0 или диаграмма не построится. Ограничение редактора: внутренняя стрелка
имеет один источник и один приёмник; ветвления поддерживаются для внешних
входов/управлений/механизмов, слияния — для внешних выходов. На плотных
диаграммах подписи можно сдвигать полями `ldx`/`ldy`, ограничивать шириной
`lw`, менять сторону `lside` и опускать `lbelow`.

Полезные опции: `--diagrams A-0,A0` — не все диаграммы, `--no-png` — только
SVG, `--codes` — ICOM-коды в подписях стрелок, `--font "Times New Roman"` —
другой шрифт, `--scale 3` — более плотный PNG. В Devin тот же сценарий
выполняет скилл `/idef0-export`.

## Шаблоны

- `templates/title_page.docx` — титульный лист; текстовые токены
  `{{title}}`, `{{author}}`, `{{group}}`, `{{speciality}}`, `{{year}}`,
  `{{doc_type}}`, `{{department}}`, `{{supervisor}}` заменяются из `meta`.
  Замените заглушку на официальный бланк кафедры, сохранив токены.
- `templates/title_page_kp.docx`, `title_page_kr.docx` — титулы для
  КП/курсовой и ДП/ДР (используются, если лежат рядом).
- `templates/task_page.docx` — задание на проектирование (форма —
  приложение Б СТП). Или укажите свой бланк в `meta.task_page`.

## Номера страниц в содержании

Содержание собирается с полями `PAGEREF`. При открытии документа
Word предложит обновить поля (либо F9 / Ctrl+A → F9) — номера страниц
подставятся автоматически. На Windows постобработка делает это сама.

## Новые типы отчётов

1. Добавьте значение в `doc_type` (`enum` в `content-schema.json` и
   `Literal` в `generate.py` — класс `Meta`).
2. При необходимости замените титульный шаблон.
3. Структура разделов задаётся данными `content.json`, скрипт не меняется.

## Стандарты

- СТП БГУИР 01-2024 — `stp/STP_BGUIR_01-2024.md` (основной источник требований);
- ГОСТ 7.9-95 — реферат;
- ГОСТ 7.1-2003 — список источников.
