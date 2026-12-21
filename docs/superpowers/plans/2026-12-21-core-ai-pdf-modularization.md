# Core AI/PDF Modularization Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Split `core/ai_engine.py` and `core/pdf_exporter.py` into focused packages while preserving 100% backward-compatible imports.

**Architecture:** Create `core/ai/` and `core/pdf/` packages with focused modules, then turn the original monolithic modules into thin compatibility facades that re-export the existing public API. Keep behavior unchanged; rely on existing tests plus smoke run as verification.

**Tech Stack:** Python 3, existing project modules (`reportlab`, `Pillow`, Flet app codebase), `unittest`.

**Spec:** User request in chat (modularize `core/ai_engine.py` and `core/pdf_exporter.py` with exact target package/module layout and compatibility requirement).

## Global Constraints

- Do not use parallel subagents or git worktrees.
- Keep 100% compatibility for existing imports (`from core import ai_engine, pdf_exporter`, `from core.ai_engine import ...`, `from core.pdf_exporter import ...`, and `core.ai_engine.*` / `core.pdf_exporter.*` usage).
- Minimal, behavior-preserving refactor only; no feature changes.
- Reuse existing project dependencies/patterns.

## Review Focus

- `from core.ai_engine import AIEngineError, generate, export_filename, ...` still resolves after split.
- `core.pdf_exporter.export_pdf` and `from core.pdf_exporter import export_pdf` still work.
- Circular imports between new `core.ai.*` modules are avoided.
- New packages are importable on Windows/Python (include `__init__.py`).

---

### Task 1: Create AI package modules and move logic

**Files:**
- Create: `core/ai/__init__.py`
- Create: `core/ai/prompts.py`
- Create: `core/ai/providers.py`
- Create: `core/ai/local_generator.py`
- Modify: `core/ai_engine.py`
- Test: `tests/test_core.py`

- [ ] **Step 1: Write the failing test**

Add/adjust no new test (existing tests already cover the public API). Record baseline by running targeted import/use tests after refactor.

- [ ] **Step 2: Create `core/ai/prompts.py`**

Move prompt/tone/focus constants and prompt/schema builders:
- `PROVIDERS`, `TONE_LABELS`, `TONE_DESCRIPTIONS`, `FOCUS_LABELS`, `FOCUS_DESCRIPTIONS`, `DEFAULT_MODELS`, `API_KEY_URLS`, `TONE_INSTRUCTIONS`
- `_JSON_SCHEMA_EXAMPLE`, `_focus_instruction`, `_build_prompts`
- `default_model`, `template_kind_from_path`

- [ ] **Step 3: Create `core/ai/local_generator.py`**

Move offline generation and blank document/sheet logic:
- helper formatters (`_capitalize`, `_today_es`, `_next_months`, `_by_tone`, `_all`, `_fmt`, `_cover_subtitle`, `_split_sentences`, `_default_title`)
- blueprints/section builders and local document builders
- `build_default_sheets`, `blank_sheet`, `_manual_document`, `create_blank_document`

- [ ] **Step 4: Create `core/ai/providers.py`**

Move provider/LLM handling and parsing/normalization:
- `AIEngineError`
- `_friendly_error`, `_call_gemini`, `_call_openai`, `_call_groq`, `_call_provider`
- `_parse_json`, `_resolve_col`, `_sheet_from_llm`, `_document_from_raw`

- [ ] **Step 5: Replace `core/ai_engine.py` with compatibility facade**

Keep public API/functions in `core/ai_engine.py` by importing from `core.ai.*` and re-exporting:
- constants and `AIEngineError`
- `default_model`, `template_kind_from_path`, `build_default_sheets`, `blank_sheet`, `create_blank_document`
- `generate`, `apply_anti_ia`, `export_filename`, `palette_name_for`

`generate()` remains in `core/ai_engine.py` (or delegated) but must preserve signature and behavior.

- [ ] **Step 6: Run targeted tests**

Run: `uv run python -m unittest tests.test_core.CoreTests.test_manual_document_has_cover_and_closing tests.test_core.CoreTests.test_tones_and_lengths tests.test_core.CoreTests.test_excel_model -v`
Expected: PASS

- [ ] **Step 7: Commit**

```bash
git add core/ai_engine.py core/ai/__init__.py core/ai/prompts.py core/ai/providers.py core/ai/local_generator.py
git commit -m "refactor: split ai engine into package modules"
```

### Task 2: Create PDF package modules and move logic

**Files:**
- Create: `core/pdf/__init__.py`
- Create: `core/pdf/styles.py`
- Create: `core/pdf/report_builder.py`
- Create: `core/pdf/slides_builder.py`
- Modify: `core/pdf_exporter.py`
- Test: `tests/test_core.py`

- [ ] **Step 1: Write the failing test**

No new test; existing PDF export tests cover behavior.

- [ ] **Step 2: Create `core/pdf/styles.py`**

Move shared style/helpers/constants used by both renderers:
- text sanitization (`_REPLACEMENTS`, `_safe`, `safe_short`)
- color/font helpers (`_c`, `_fonts`, `_markup`)
- layout helpers (`_apply_min_widths`, `_looks_numeric`, image helpers, line wrapping helpers)
- shared page constants/helpers as needed.

- [ ] **Step 3: Create `core/pdf/slides_builder.py`**

Move 16:9 slide rendering functions and `_export_slides_pdf`.

- [ ] **Step 4: Create `core/pdf/report_builder.py`**

Move A4 report rendering functions and `_export_report_pdf`.

- [ ] **Step 5: Replace `core/pdf_exporter.py` with compatibility facade**

Keep `export_pdf` (same signature) and re-export `safe_short` and any symbols imported externally if needed. Delegate to `slides_builder` / `report_builder`.

- [ ] **Step 6: Run targeted tests**

Run: `uv run python -m unittest tests.test_core.ExportTests.test_builders_export_files tests.test_core.ExportTests.test_edge_case_exports -v`
Expected: PASS

- [ ] **Step 7: Commit**

```bash
git add core/pdf_exporter.py core/pdf/__init__.py core/pdf/styles.py core/pdf/report_builder.py core/pdf/slides_builder.py
git commit -m "refactor: split pdf exporter into package modules"
```

### Task 3: Full verification

**Files:**
- Modify: none (verification only)

- [ ] **Step 1: Run full test suite**

Run: `uv run python -m unittest discover -s tests -v`
Expected: PASS (all tests)

- [ ] **Step 2: Run smoke test**

Run: `uv run python main.py --smoke`
Expected: exit 0, smoke output indicates success

- [ ] **Step 3: Confirm compatibility imports manually**

Run: `uv run python -c "from core import ai_engine, pdf_exporter; from core.ai_engine import generate, AIEngineError, export_filename; from core.pdf_exporter import export_pdf; print('ok')"`
Expected: prints `ok`

- [ ] **Step 4: Commit verification-only notes (if any files changed)**

No code changes expected; no commit.
