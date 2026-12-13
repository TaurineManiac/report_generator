**English** | **[Русский](AGENT_GUIDE.ru.md)**

# Working with AI agents: two scenarios

`content.json` is the only thing you need AI for — `generate.py` does
everything else on its own. There are two ways to fill the JSON: a local
agent that can see the project files, or a browser chat where files are
attached manually.

---

## Scenario A: local agent (sees your disk)

Devin Desktop, Claude Code, Windsurf, Cursor, Codex, etc.

You **don't need to attach anything** — the agent reads the repo itself.

1. Clone the repository and open the project folder in your agent.
2. Fill `input/`: `tz.md` (required), code into `01_source/`, data into
   `02_data/`, screenshots into `03_images/`, drafts into `04_text/`,
   references into `05_sources/`.
3. Tell the agent: "build the report per AGENTS.md". What happens next
   depends on the agent:
   - **Devin** — ready-made skills: `/ingest-report` builds
     `content.json`, `/build-report` generates and checks the document,
     `/check-stp` runs the compliance review, `/idef0-export` builds
     IDEF0 diagrams from a JSON specification.
   - **Other agents** — `AGENTS.md` in the root is picked up
     automatically by most of them; if not, say "read AGENTS.md and
     .devin/rules/stp-bguir.md, then proceed".
4. The agent runs `ingest.py` itself, writes
   `intermediate/content.json` and calls `generate.py`. You just open
   `output/report.docx` and update TOC fields (F9).

## Scenario B: browser chat (no disk access)

ChatGPT, Claude.ai, Gemini, DeepSeek, etc. — the agent only works with
what is attached to the message.

### What to attach

Minimum:
- `templates/content-schema.json` — the schema to follow;
- `input/tz.md` — your filled-in assignment.

As needed:
- `stp/STP_BGUIR_01-2024.md` and `.devin/rules/stp-bguir.md` —
  formatting rules (if attachments are limited, schema + tz.md is
  enough for structure; rules can be pasted as text);
- files from `input/02_data/` — without them the agent will invent numbers;
- key sources from `input/01_source/` — for the implementation section;
- the output of `python ingest.py` — a JSON inventory you can paste
  as text (images aren't needed in chat — the JSON only stores paths).

### Ready-made request (copy into the chat)

```
You are an expert at preparing data for BSUIR academic reports.
Attached: the content.json schema and my assignment (tz.md), plus
my work materials. Produce a content.json strictly following the schema.

Rules:
- Do not invent numbers — use only the attached data; leave null for
  missing values.
- Formulas in LaTeX. Figure paths as "assets/fig_N_name.png" —
  I'll place the files myself.
- In-text citations: at most ONE source per bracket pair: [1], not [1, 2].
- No off-keyboard special characters (arrows, em dashes, single-glyph
  ellipses). Hyphens, «guillemets», № are fine.
- Return ONLY valid JSON, no commentary.
```

### Afterwards

1. Save the JSON as `intermediate/content.json`.
2. Copy the images: `python ingest.py` (or manually from
   `input/03_images/` into `intermediate/assets/` — filenames must
   match `figures[].path` in the JSON).
3. Generate:
   ```bash
   python generate.py --input intermediate/content.json --output output/report.docx --no-word
   ```
4. Open the document, update TOC fields (Ctrl+A, F9), run a
   compliance check.

## Common problems

- **The agent invented numbers** — the data wasn't attached. Attach
  files from `input/02_data/` or remove the invented bits from the JSON.
- **"content.json failed validation"** — the script prints which fields
  are invalid; feed the traceback back to the agent or fix it per the schema.
- **Off-keyboard character warning** — replace arrows/dashes in the
  JSON text with plain characters.
- **Missing image in the document** — `figures[].path` must be relative
  to the content.json directory and the file must actually exist in
  `intermediate/assets/`.
