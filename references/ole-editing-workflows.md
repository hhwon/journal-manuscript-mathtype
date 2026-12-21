# Existing objects and native MTEF authoring

Run commands from the skill root. Example file names, object counts and indexes must be replaced by those of the actual document. Preserve the source and use a separate output. Check existing dependencies before installing anything.

## Surgically edit existing MathType equations (preferred self-owned path)

```bash
python -m pip install -r requirements.txt
python scripts/ole_editor.py list original.docx --out inventory.json
python scripts/ole_editor.py extract original.docx --index 12 --out-dir extracted-12
python scripts/ole_editor.py replace original.docx --index 12 \
    --donor math-donor.docx --donor-index 4 -o revised.docx
python scripts/validate_docx.py revised.docx --expected 249 \
    --require-mathtype --allow-legacy-equation3
```

An index is the location of the OLE object in `document.xml`, not necessarily a displayed equation number. Verify its `paragraph` and `context` before editing. `replace` updates the selected OLE CFB and corresponding preview; it copies the donor formula's width, height and baseline, preserves existing paragraph/numbering, isolates shared relationships, and verifies every unrelated formula and preview byte. Never replace an `Equation.3` (MTEF v3) using `Equation.DSMT4` without an explicit compatible conversion process.

**Status distinction:** `replace` uses an existing OLE donor. `replace-latex` below uses a newly synthesized MTEF-v5 record tree but covers only an explicit subset. Neither pathway proves MathType 7 activation without a Windows test.

## Self-owned MTEF v5 authoring and surgical LaTeX rewrite (experimental)

Use `scripts/mtef_subset.py`, `scripts/ole_cfb_writer.py` and `scripts/native_preview.py`. A **genuine MTEF v5 Equation.DSMT4 source DOCX is required as a *style and OLE-metadata seed***. The mathematical formula records are synthesized without MathType, Word, docx-equation or EquationLab; the style/CompObj wrapper is deliberately retained from the source. Do not claim a fully seed-free OLE generator or complete LaTeX parser.

Supported: Latin and common Greek variables, digits, basic operators, simple subscripts/superscripts, fractions, square roots, and native semantic font roles for `\sin`, `\cos`, `\tan`, `\exp`, `\log`, `\ln`, `\lim`, `\mathrm{...}`, `\mathbf{...}`, `\mathit{...}`, `\text{...}` and `\operatorname{...}` (Latin letters only for styled groups). The native subset distinguishes `\phi` and `\varphi`, and `\theta` and `\vartheta`. It rejects `\epsilon` and `\boldsymbol`. See [editable symbols](math-font-semantics.md#editable-symbols). Refuse unsupported macros (e.g. integrals, matrices, alignment or advanced embellishments). Use the external adapter only with separate user approval and licensing review, **never silently**.

```bash
python -m pip install -r requirements-native-test.txt
# Create a reproducible Word test containing 9 real OLE parts:
python scripts/build_native_ole_test.py --source source-with-mathtype.docx \
    -o native-ole-test.docx
# Replace one existing MathType v5 formula from a supported LaTeX subset:
python scripts/ole_editor.py replace-latex original.docx --index 14 \
    --latex '\sigma_{ij}=C_{ijkl}\varepsilon_{kl}' -o revised.docx
python scripts/validate_docx.py revised.docx --expected 249 \
    --require-mathtype --allow-legacy-equation3
python scripts/test_native_writer.py --source source-with-mathtype.docx
```

For direct font-role regression (15 MathType OLE parts, including 13 self-generated expressions, one single-CHAR patch and one original control), run `python scripts/build_font_role_test.py --source source-with-mathtype.docx -o font-test.docx` and `python scripts/test_font_semantics.py --source source-with-mathtype.docx`. See [math-font-semantics.md](math-font-semantics.md).

**Font fidelity (required):** Editable MathType typography is controlled by MTEF `FONT_DEF` and `EQN_PREFS`, not Word's normal text style or the fallback PNG. Run `python scripts/mtef_font_audit.py source-with-mathtype.docx --indexes 1` to inspect the donor's variable, Greek, operator and number styles and full point size. Require genuine locally installed Times New Roman in `native_preview.py` by default; do not silently substitute Tinos or STIX. A missing TNR family or style face must raise an error. See [true-times-new-roman.md](true-times-new-roman.md) for font preflight and limitations. `MATHTYPE_PREVIEW_FONT` optionally selects an already-installed font; do not bundle font files. Match the designated reference or equation profile. For the default 12 pt Times New Roman variable/number and Symbol Greek/operator profile, check the donor’s MTEF preamble against those settings. Test the unedited Word preview separately from the MathType editor view; never claim changing the preview fixes the editable formula's internal font. Native generator checks the original MTEF `EQN_PREFS` and the actual `CHAR` typeface roles separately. Linux verification is structural, not proof of identical Windows glyph metrics or spacing. See [Windows acceptance](windows-acceptance.md).

`replace-latex` does not edit the original in place. It regenerates `Equation Native` with an updated MTEF record sequence and header length, rebuilds the compound file with new MiniFAT/FAT allocation, generates a PNG fallback preview, and updates only the target OLE and required Word relationships. The module audits *all* other OLE binaries/previews for byte-identical preservation. Source `Equation.3`/MTEF v3 is **not supported by the native writer**. A template script `build_native_ole_test.py` produces seven generated examples, one 1-symbol binary patch, one untouched original donor. Windows Word/MathType testing is still required; see [windows-acceptance.md](windows-acceptance.md).


## Experimental MathType-font and numbered-equation verification (v4)

When a user reports "MathType font is wrong" or "equation number is not native", do **not** treat a Times-like Word preview or ordinary `SEQ Equation` as success. Read [font-diagnostic-v4.md](font-diagnostic-v4.md) and [native-numbering.md](native-numbering.md). The existing Word generation backend's default `SEQ`/`REF` equation labels are **Word-only** and do not meet the user's MathType-native numbering requirement. Do not market these fallback labels as MathType 7 numbering.

Run `scripts/build_font_comparison_test.py` to create 4 matched semantic-vs-explicit font pairs. Each even-numbered formula carries 5 self-owned MTEF 5 `FONT_STYLE_DEF` records and signed negative typefaces. This route uses genuine donor Times New Roman and Symbol `FONT_DEF` entries, but whether it looks correct inside MathType **must be validated on Windows**.

When MathType-native numbering is requested for a generated manuscript, run `scripts/mathtype_native_numbering.py out.docx` after `ole_fix` (or call `convert(path)` from the builder). It rewrites the `(SEQ Eq)` and fixed `(A.1)` labels as MathType's `MACROBUTTON MTPlaceRef`/`SEQ MTEqn` number fields (lettered labels through `SEQ MTChap \c \* Alphabetic`), the `REF` citations as `GOTOBUTTON`/`REF ZEqnNum…`, adds the hidden `MTEditEquationSection2` section breaks and the `MTDisplayEquation`/`MTEquationSection` styles, keeps every OLE part byte for byte, and checks the counts (`--check`). The field layout is the one MathType writes (see native-numbering.md).

Run `scripts/mathtype_numbering.py` with `--mode exact` to transplant the actual `MACROBUTTON MTPlaceRef` and nested `SEQ MTEqn` fields from a reference Word document whose numbers MathType inserted, and import `MTDisplayEquation` style. This is an experimental native-field transplant, not a proven alternative to MathType's Insert Right-numbered Equation ribbon action; use `test_font_numbering_v4.py` to verify ZIP and XML structure. In particular, using plain `(1)` text or generic `SEQ Equation` is not sufficient for genuine MathType numbering.

```bash
python scripts/build_font_comparison_test.py \
  --source manuscript-with-mathtype.docx -o font-numbering-v4.docx
python scripts/test_font_numbering_v4.py font-numbering-v4.docx \
  --reference manuscript-with-mathtype.docx
```

LibreOffice may show literal `MERGEFORMAT` artifacts for MathType macro fields. Do not claim layout QA passes for numbering based on LibreOffice. Validate the numbers, actual font, native Add-in Insert Reference workflow, and save/reopen behaviour in Windows Word with MathType 7. If a user requests a submission-ready document and this acceptance fails, do not deliver the experimental numbering as finished; use MathType's real Windows add-in to regenerate numbering or explicitly disclose this limitation.
