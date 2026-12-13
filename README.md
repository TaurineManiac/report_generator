**English** | **[Русский](README.ru.md)**

# report-generator

Academic report generator (.docx) compliant with STP BGUIR 01-2024
(Belarusian State University of Informatics and Radioelectronics):
term papers, lab reports, graduation theses, abstracts.

The script **does not require an LLM**: it validates a ready-made
`content.json` and builds the document from it. An AI agent is only
needed to fill that JSON from your source materials — but you can
also write it by hand (schema: `templates/content-schema.json`).

```
input/ → (agent or manually) → intermediate/content.json → generate.py → output/report.docx
```

## Requirements

- Python 3.11+
- `pip install -r requirements.txt`
- Windows + MS Word — only for automatic table splitting and TOC
  field updates (post-processing via `scripts/word_postprocess.vbs`).
  Without Word or on Linux/macOS, run with `--no-word`.

## Quick start

```bash
pip install -r requirements.txt

# smoke test on the bundled example
python generate.py --input intermediate/content.json.example --output output/example.docx --no-word
```

## Usage

### 1. Put source materials into `input/`

| Folder | What to put |
|---|---|
| `input/` | `tz.md` — assignment (topic, requirements, what was done), see the example |
| `input/01_source/` | project source code — any languages, used to describe the implementation |
| `input/02_data/` | `xlsx`, `csv`, `json` — experiment results, tables |
| `input/03_images/` | screenshots, diagrams, charts (png, jpg, svg...) |
| `input/04_text/` | drafts, notes for the report text |
| `input/05_sources/` | pdf/texts of references for the bibliography |

### 2. Build `intermediate/content.json`

A detailed guide on working with AI agents (local agent vs browser
chat, what to attach, a ready-made prompt) — `docs/AGENT_GUIDE.md`.
Local agents pick up the instructions from `AGENTS.md` automatically.

Three options:

**a) In Devin / a compatible agent.** Skills in `.devin/skills/` are
picked up automatically: run `/ingest-report` — the agent reads
`input/`, runs `ingest.py` (inventory + copies images into
`intermediate/assets/`) and produces `content.json` per the schema.

**b) Any other AI agent.** The file `.devin/skills/ingest-report/SKILL.md`
is a plain prompt: show the agent that file, `templates/content-schema.json`,
`stp/STP_BGUIR_01-2024.md` and your `input/` materials — then ask for
`content.json`. Passing along the formatting rules from
`.devin/rules/stp-bguir.md` is also a good idea.

**c) Manually.** `intermediate/content.json` is a plain JSON following
`templates/content-schema.json`; a complete example is
`content.json.example`:

- `meta` — title, author, group, speciality, year, work type
  (`doc_type`: ДП, ДР, КП, курсовая, лабораторная, реферат),
  optional `department` and `supervisor` (substituted into `{{...}}`
  template tokens);
- `abstract`, `sections[].subsections[]` — paragraphs (`paragraphs`),
  `formulas` (LaTeX), `tables`, `figures` (`path` relative to the
  content.json directory);
- `sources` — list of `[{id, text}]` per GOST 7.1-2003;
- `appendices` — `{letter, type, title, content}`; `content` is text
  or a path to a `.txt`/`.md` file.

Helper run (inventory of `input/` + image copying):

```bash
python ingest.py
```

### 3. Generate the document

```bash
python generate.py --input intermediate/content.json --output output/report.docx
# without MS Word / not on Windows:
python generate.py --input intermediate/content.json --output output/report.docx --no-word
```

Or the `/build-report` skill — it runs the generation and checks the result.

### 4. Check the document

The `/check-stp` skill — compliance review of the finished `.docx`
against the STP checklist.

## IDEF0 diagrams

An optional toolchain for IDEF0 functional models (it does not change the
main `generate.py` pipeline):

- `tools/idef0_generator.html` — an interactive browser editor; the
  "Спецификация" tab opens, edits and downloads the JSON specification;
- `templates/idef0_spec.example.json` — a complete example specification
  that can be copied and adapted to your domain;
  `templates/idef0-spec-schema.json` — a JSON Schema for editors with
  completion support;
- `scripts/idef0_export.py` — specification validation plus SVG/PNG, A4
  sheet and ICOM table export through headless Chrome/Edge. A non-standard
  browser location can be passed with `--chrome` or `IDEF0_CHROME`.

Typical run:

```bash
python scripts/idef0_export.py --spec intermediate/idef0_spec.json --validate-only
python scripts/idef0_export.py --spec intermediate/idef0_spec.json --out-dir intermediate/assets/idef0 --poster
```

The diagram PNGs are inserted into the report as ordinary figures through
`figures` in `content.json` (for example, `assets/idef0/idef0_A0.png`).
The `*_poster.svg/png` files are a separate A4 graphical sheet with a frame
and title block, not a regular report figure. Arrow tables are written to
`*_icom.json`; add a table number and title before putting them into
`content.json`. `*_manifest.json` contains the names and dimensions of all
exported files; PNG files receive 300 dpi metadata (configurable with `--dpi`).

The exporter checks duplicate codes, unknown blocks, branching rules and
whether the external arrows of a decomposition match the interface of the
parent box. Do not ignore validation errors: they mean the model violates
IDEF0 or cannot be rendered. Editor limitation: an internal arrow has one
source and one target; branching is supported for external inputs, controls
and mechanisms, while merging is supported for external outputs. On dense
diagrams, labels can be adjusted with `ldx`/`ldy`, width-limited with `lw`,
moved to another side with `lside` or lowered with `lbelow`.

Useful options: `--diagrams A-0,A0` — export only selected diagrams,
`--no-png` — SVG only, `--codes` — show ICOM codes in arrow labels,
`--font "Times New Roman"` — use another font, `--scale 3` — denser PNG
output. In Devin, the same workflow is available as the `/idef0-export` skill.

## Templates

- `templates/title_page.docx` — title page; text tokens
  `{{title}}`, `{{author}}`, `{{group}}`, `{{speciality}}`, `{{year}}`,
  `{{doc_type}}`, `{{department}}`, `{{supervisor}}` are replaced from `meta`.
  Replace the placeholder with your department's official form while
  keeping the tokens.
- `templates/title_page_kp.docx`, `title_page_kr.docx` — title pages
  for term papers and graduation theses (used if present).
- `templates/task_page.docx` — assignment sheet (STP Annex B form).
  Or point to your own form via `meta.task_page`.

## Page numbers in the TOC

The TOC is built with `PAGEREF` fields. When opening the document,
Word offers to update fields (or F9 / Ctrl+A → F9) and page numbers
are filled in automatically. On Windows the post-processing step does
this for you.

## Adding new report types

1. Add a value to `doc_type` (`enum` in `content-schema.json` and
   `Literal` in `generate.py` — the `Meta` class).
2. Replace the title-page template if needed.
3. Section structure is driven by `content.json` data; the script
   itself does not change.

## Standards

- STP BGUIR 01-2024 — `stp/STP_BGUIR_01-2024.md` (primary requirements source);
- GOST 7.9-95 — abstract;
- GOST 7.1-2003 — bibliography.

> Note: the report content itself is Russian-language (the standard is
> a Belarusian university one). The `doc_type` enum values and the
> `input/tz.md` example are in Russian on purpose.
