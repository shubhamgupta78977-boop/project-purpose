# VBA Code Generator

An accurate generator for **VBA (Visual Basic for Applications)** macros. It
combines two paths so the output is always usable:

1. **Natural language → VBA** — describe what you want in plain English and
   Claude writes the macro (requires an Anthropic API key).
2. **Validated templates** — a library of deterministic, guaranteed-valid
   macros for common Office tasks. These need no API key and are used as the
   fallback whenever the AI path is unavailable.

**Every** piece of generated code — from either path — is run through a built-in
VBA syntax validator before it reaches you, so you get compilable output.

---

## Features

- **Web UI + Python backend** — a single-page frontend served by a Flask API.
- **Two generation modes** in one interface: "Describe it" (natural language)
  and "Templates" (parameterised, always-valid snippets).
- **Structural VBA validator** — catches unbalanced `Sub`/`If`/`For`/`With`/
  `Select Case`/`Do` blocks, stray terminators, unterminated strings, and
  line-continuation errors. Advises on missing `Option Explicit`.
- **Template library** for Excel, Word, and generic Office tasks (loop a range,
  find last row, delete blank rows, remove duplicates, AutoFilter, sort, copy a
  sheet, export to PDF, open a workbook, UDFs, error-handling scaffolds, message
  boxes, Word find & replace).
- **Safe parameter handling** — identifiers are sanitised and string values are
  escaped for VBA, so user input can never produce broken code.
- **Graceful degradation** — with no API key, the app runs in template mode and
  matches your description to the closest validated template.
- **Copy** to clipboard or **download** as a `.bas` module.

---

## Project layout

```
backend/
  app.py             Flask app + REST API, serves the frontend
  vba_validator.py   Structural VBA syntax validator
  vba_templates.py   Deterministic template library (13 templates)
  llm.py             Claude (Anthropic) natural-language → VBA integration
frontend/
  index.html         Single-page UI
  style.css
  app.js
tests/
  test_vba.py        Validator + template tests (18 tests, no API key needed)
requirements.txt
```

---

## Quick start

```bash
# 1. Install dependencies
pip install -r requirements.txt

# 2. (Optional) enable natural-language generation
export ANTHROPIC_API_KEY="sk-ant-..."

# 3. Run
python backend/app.py

# 4. Open http://localhost:5000
```

Without `ANTHROPIC_API_KEY` the app still runs — it operates in **template
mode** and the "Describe it" tab falls back to the closest matching template.

---

## API

| Method & path                     | Purpose                                             |
| --------------------------------- | --------------------------------------------------- |
| `GET  /api/health`                | Status + whether AI mode is available               |
| `GET  /api/templates`             | List the template catalog and their parameters      |
| `POST /api/generate/template`     | Render a template — body `{key, params}`            |
| `POST /api/generate`              | Natural language → VBA — body `{description, application}` (falls back to templates) |
| `POST /api/validate`              | Validate VBA source — body `{code}`                 |

Every generate/validate response includes a `validation` object:

```json
{ "ok": true, "issues": [ { "line": 1, "severity": "warning", "message": "..." } ] }
```

Example:

```bash
curl -s localhost:5000/api/generate/template -X POST \
  -H 'Content-Type: application/json' \
  -d '{"key":"delete_blank_rows","params":{"sub_name":"CleanUp","sheet":"Data","column":"B"}}'
```

---

## How "accurate" is guaranteed

- **Templates** are hand-written valid VBA; parameters are sanitised
  (identifiers) and escaped (strings) before substitution, and a test asserts
  every template renders code the validator accepts.
- **AI output** is constrained with a strict system prompt (Option Explicit,
  explicit typing, fully-qualified references, no invented object members) and
  returned via **structured output** so it always parses. It is then validated
  the same way as templates; the UI surfaces any errors or advisories.

---

## Running the tests

```bash
python tests/test_vba.py       # built-in runner, no dependencies
# or, with pytest:
pip install pytest && python -m pytest tests/
```

The suite covers the validator (valid code, nested blocks, single-line `If`,
modifiers, `Select Case`/`Do`, and each failure mode) and asserts every template
produces valid VBA.

---

## Model

Natural-language generation uses Anthropic's `claude-opus-4-8` with adaptive
thinking and structured outputs. To change the model, edit `MODEL` in
`backend/llm.py`.
