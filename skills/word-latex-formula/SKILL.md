---
name: word-latex-formula
description: Convert manually typed formulas in Word documents (.doc, .docx, .wps) into editable rendered Word equations while preserving layout through local Word/LibreOffice conversion and direct OOXML edits.
---

# Word Formula Conversion

Use this skill when a user needs Word academic manuscripts converted from manually typed linear formulas into editable Word equations.

## Workflow

1. Keep the source document unchanged.
2. For `.doc` or `.wps`, convert to `.docx` with `python3 -m latex_convert.cli`.
3. Prefer Microsoft Word conversion when available. On macOS, copy files through Word's sandbox container so Word does not request direct access to user folders. On Windows, use the Word COM backend (`DispatchEx`, hidden window, alerts off, `SaveAs2`). On Linux, Word automation is unavailable, so use LibreOffice.
4. For important manuscripts, prefer the staged pipeline: `scan` candidates, review/decide, then `apply` decisions.
5. Before scanning candidates, merge adjacent simple text runs only when their run properties are byte-identical.
6. Modify formulas at the OOXML layer only. Do not rebuild the whole document with `python-docx`; that risks changing pagination, styles, headers, fields, and tables.
7. Leave bibliography protection enabled by default so DOI, URL, volume, issue, and page-range text is not converted as math.
8. Treat all-caps feature-code lists such as `RET_1, MAR_5` and English prose/title candidates as review by default, not automatic conversion.
9. Verify the result by inspecting the JSON report and confirming `m:oMath` nodes exist in `word/document.xml`.

## Command

```bash
python3 -m latex_convert.cli convert input.doc -o output.docx --report output_report.json
```

The same core can be called by a local terminal, Codex, or another Agent. Keep
the source path, output path, optional report path, `--engine`, and `--mode` as
the primary parameters.

Use this fallback when Word permissions are not already granted:

```bash
python3 -m latex_convert.cli input.doc -o output.docx --engine libreoffice --report output_report.json
```

## Staged Review Pipeline

Use this for long academic manuscripts:

```bash
python3 -m latex_convert.cli scan input.doc \
  --out candidates.json \
  --review-doc candidates.docx \
  --placeholder-docx placeholders.docx

python3 -m latex_convert.cli decide candidates.json -o decisions.json --provider rule

python3 -m latex_convert.cli apply input.doc \
  --decisions decisions.json \
  -o output.docx \
  --report apply_report.json
```

AI review is optional and requires an OpenAI-compatible API key/base URL/model:

```bash
python3 -m latex_convert.cli decide candidates.json \
  -o ai_decisions.json \
  --provider ai \
  --api-key "$OPENAI_API_KEY" \
  --base-url "https://api.openai.com/v1" \
  --model "gpt-4.1-mini"
```

When `.env` exists in the project root, the CLI reads it automatically. It accepts
`OPENAI_API_KEY/API_KEY`, `OPENAI_BASE_URL/BASE_URL`, and `OPENAI_MODEL/MODEL`.
AI review prints per-candidate progress by default; use `--no-ai-progress` for
quiet runs. Keep the default `--ai-batch-size 10` and `--ai-max-workers 5` unless the user's API limit
explicitly allows higher concurrency. The default `--ai-timeout 60` and
`--ai-retries 1` treat a 60-second non-response as one failure and retry once.
If an AI batch still fails, the default `--ai-failure-fallback rule` uses the
local rule decision and continues. Use `--ai-failure-fallback keep` or `review`
when failed candidates must be preserved as original text.

## Quick Web UI

For local interactive review, start the quick Web UI without changing the CLI
workflow:

```bash
python scripts/start_web.py
```

Then open `http://127.0.0.1:5173`. The Web UI is intentionally single-session:
upload one document, review candidates, generate, download. Browser refresh
keeps the current session; clicking `新任务/清空` or uploading a new document
over an existing one asks for confirmation and removes current/historical task
files.

Decision actions are `convert`, `keep`, or `review`. `review` is treated as keep during apply unless edited to `convert`.

Only disable bibliography protection if the user confirms the document contains formulas after the bibliography:

```bash
python3 -m latex_convert.cli input.doc -o output.docx --no-skip-bibliography
```

## Quality Checks

- Confirm the output file opens in Word.
- Confirm formulas are editable Word equations, not images.
- Check the report's `formulas_converted` count.
- Check the report's `paragraphs_skipped` count for bibliography-heavy manuscripts.
- Spot-check examples containing `/`, `_`, `^`, `∑`, Greek letters, and inequality symbols.
- If the document has heavy formatting, render or visually compare the output before delivery.
