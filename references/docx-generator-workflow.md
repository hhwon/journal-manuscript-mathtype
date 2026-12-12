# DOCX generator and regression checks

Run commands from the skill root. Example file names, object counts and indexes must be replaced by those of the actual document. Preserve the source and use a separate output. Check existing dependencies before installing anything.

## Generated equations must be genuine-equivalent (required for the generator backend)

docx-equation 0.3.3 alone writes MathType objects that Windows Word cannot edit and whose fonts, spacing and previews
differ from MathType's. `build_paper.py` therefore always applies the following modules; any other pipeline that calls
docx-equation must do the same, in this order. Evidence for every rule: [mathtype-facts.md](mathtype-facts.md).

1. `latex_mathml.to_mathml` — LaTeX -> MathML (non-BMP letters -> mathvariant, `\;` fix, double brackets as fences).
2. `mtef_profile.configure(greek=..., matrix_align=...)` before saving — patches the MTEF writer: MathType profile
   (Times New Roman letters/numbers, Symbol style in the **Symbol** font — never Times, or MathType cannot draw tall
   brackets and integrals when it redraws), factory spacing table, Symbol font positions, fnSPACE spaces, genuine
   template layouts (null LINE without END, scripts, big operators, fences, accents), matrix alignment.
3. `preview_math.install()` before saving — MathType-like PNG previews (scripts 58 %, MathType fractions, operator
   spacing, Symbol-shaped integrals and operators, bar accents) and measured baselines.
4. After saving: `repair_equation_layout.repair`, `patch_equation_bookmarks.patch`, `equation_layout.fix_layout`
   (`w:position` = −depth as MathType does, number tab inside the margin, display alignment), `ole_fix.fix_docx`
   (MathType CLSID, **valid compound-file directory tree** — without it no equation can be edited — single shapetype,
   no `w:updateFields`).
5. `mathtype_gate.py out.docx` must pass: MTEF of every object parses (`mtef_check.py`), every directory tree is valid
   (`cfb_treecheck.py`), no `updateFields`, no Symbol-style character without its Symbol position.

**House-style defaults** (configurable; the defaults of this skill): Times New Roman for every letter including Greek, bold always upright,
matrix contents left-aligned, display equations left-aligned at the 0.85 cm body indent with the number right-aligned
by a tab. MathType's own defaults instead: `--greek symbol --matrix-align center --display-align center`.

**MathType preference file:** `--profile settings.eqp` takes all styles (fonts, bold/italic), sizes and the 30 spacing
values from a MathType .eqp file ("MathType INI v1"; `examples/mathtype-factory.eqp` shows the format). They go into
the EQN_PREFS of every equation and drive the preview geometry; keys missing from the file keep factory values and are
reported. If the user supplies an .eqp, use it; otherwise use the defaults.

Requirements of the generator path (not optional): Playwright with its Chromium, genuine Times New Roman, TeX Gyre
Termes Math (`fonts-texgyre-math` or TeX Live) and URW Standard Symbols PS (`fonts-urw-base35`); `doctor.py` and
`python scripts/preview_math.py` check them.

Never judge baselines or MTEF from LibreOffice: it ignores `w:position` on OLE objects and draws only the preview.
To compare a preview with MathType, ask the user to re-save one equation in MathType and send a screenshot of both.

## Native DOCX construction (optional generator backend)

Use a structured JSON manuscript (`examples/demo_paper.json`) with paragraphs, inline/display MathType equations, images, tables, caption and equation IDs, and `REF` cross-references. Run the standard scripts from the unpacked skill root:

```bash
python3 -m venv .venv
. .venv/bin/activate
python -m pip install -r requirements-generator.txt
python -m playwright install chromium        # REQUIRED: equation previews are rendered by preview_math.py
python scripts/doctor.py --strict
python scripts/preview_math.py               # fonts (Times New Roman, TeX Gyre Termes Math, URW Standard Symbols PS) + browser
python scripts/lint_manuscript.py examples/demo_paper.json
python scripts/build_paper.py examples/demo_paper.json -o manuscript.docx --write-equation-manifest
python scripts/validate_docx.py manuscript.docx --expected 3 --require-mathtype
python scripts/mathtype_gate.py manuscript.docx
python scripts/audit_format.py manuscript.docx  # built-in template only
```

**Important:** Only optional `requirements-generator.txt` installs `docx-equation` directly from a specific GitHub commit with API `0.3.3`, not from the older PyPI wheel `0.3.0`. This backend is externally licensed under AGPL-3.0-only; review license implications before commercial distribution.

- Make all displayed formula IDs stable, e.g. `eq:weak-form`. Use paragraph `{"ref":"eq:weak-form"}` segments to insert **Word REF fields** with cached text `Eq. (n)`. Figure and table captions use `SEQ` fields. Field update: Word Ctrl+A, F9.
- Display equations: left-aligned at the 0.85 cm indent (default) or centred, with right-aligned `(n)` labels on a tab inside the margin. The backend replaces display paragraphs, so the layout repair, bookmark patch and `equation_layout` run after embedding.
- Built-in template defaults: center figures without first-line indent; plain `Figure n.` caption (not bold, justified, 12 pt) under them; plain `Table n.` caption above each table; three-line tables (rules at top, under the header, at the bottom; `"style": "grid"` keeps all borders). Add legible captions and meaningful alt text. Tables have repeatable header rows and no fixed row heights.
- Keep original figure assets unaltered except safe scaling and necessary SVG -> PNG conversion; never generate invented scientific curves.
- Built-in template only: Letter, 2.54 cm margins, TNR 12 pt, 1.5 lines, justified, 0.85 cm first line, **0 pt before and after** (no blank space between paragraphs). Section headings use Word's built-in **Heading 1 / Heading 2** styles (outline levels 1/2, so they appear in the Navigation Pane and a table of contents), restyled to the manuscript format. Headings, figures, captions, equations and table cells have **no first-line indent**; a sentence continued after a display equation ("where ...") starts at the margin. Authors carry superscript affiliation marks (`["Name", "1*"]`), references are numbered `[n]` with a hanging indent, the footer shows the page number only. See [format-profile.md](format-profile.md).

## Backend regression and release checks

Use only checks for the selected operation and backend. The regression commands below apply when qualifying a generator or changing code, not to an inventory or a local prose edit.

1. Run `python scripts/test_skill.py` for offline logic tests; on supplied real manuscripts run `python scripts/test_ole_editor.py --source old.docx --donor other.docx` and `python scripts/test_native_writer.py --source old.docx`. Use `python scripts/doctor.py --strict` only when generating NEW equations through the optional external backend.
2. Run `python scripts/smoke_math.py -o math-regression.docx` on a Linux host with dependencies; review its tensor, fraction, matrix, integration, Greek and index cases. Run the OLE audit on that output. The regression corpus is **not scientific data**.
3. Require all MathType conversions **and surgical edits** to succeed and satisfy the OLE structure checker. Check OLE CFB streams named `Equation Native`, MathType ProgID, `word/embeddings/*.bin`, working relationships, SEQ/REF bookmark targets and no leftover placeholders. Keep failed outputs separate from release files and preserve the original.
4. Render the DOCX to PNGs with a reliable DOCX renderer, inspect every page at full size, and iterate to fix overlaps, broken breaks, strange fonts, clipped formulas, plots, tables or footers. `--layout-preview` is a non-production, placeholder-only mode used when native MathType dependencies are unavailable.
5. **Do not certify Windows editability from Linux alone.** Follow [windows-acceptance.md](windows-acceptance.md): double-click diverse formulas in Word+MathType 7, edit, save, close, reopen, and update Word fields. Report Word compatibility as `unverified` until genuinely tested.
6. For submission work, identify conflicts between the target journal and the requested reference layout.

## Limits and change control

- Respect the requested editing scope. Keep test fixtures out of research results. Check citations, cross-references and placeholder text.
- Keep formula LaTeX/MathML source with IDs for reproducibility. If an unsupported macro or equation construct fails, report it explicitly rather than substituting a picture.
- The independent **DOCX/OLE object-level edit module is implemented and integration-tested**, including legacy Equation.3/MTEF v3 and MTEF v5. Subset MTEF-v5 authoring and local replacement are implemented and structurally tested; a full spec-complete MTEF AST and cross-version edits remain unimplemented. EquationLab is used only as a documented reference for MathType's layout rules (read, not run, not bundled).
- Windows status of the generator path (2026-10): objects open and edit after the directory-tree repair (Times-Greek profile); MathType's own redraw of integrals and brackets with the Symbol style, left-aligned matrices (h_just 0) and the Symbol-Greek factory profile are not yet confirmed in Windows. Do not claim native arbitrary LaTeX formula modifications or Windows MathType activation are complete until independently tested.
- Use the final `quality-gates.md` checklist before declaring a paper submission-ready. A successful ZIP/OOXML inspection is not a substitute for scientific review or Microsoft Word/MathType verification.
