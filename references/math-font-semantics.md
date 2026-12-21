# MathType 7 native MTEF font semantics (self-owned backend)

## Purpose

Distinguish **native MathType font styles inside Equation Native/MTEF** from
Word's external fallback PNG. A Times-like screenshot is NOT proof of an
editable Times New Roman formula.

## Example: settings read from a reference manuscript

- MTEF version: 5; original application key DSMT7, editor target Equation.DSMT4.
- Full formula font size: 12 pt.
- `Text`, `Function`, `Number`: Times New Roman, plain.
- `Variable`: Times New Roman, italic.
- `L.C. Greek`: Symbol, italic.
- `U.C. Greek`, `Symbol`: Symbol, plain.
- `Vector`: Times New Roman, bold and upright.
- `MT Extra`: used for specialized symbols, not a general Latin font.

This is the manuscript's actual style configuration, not a universal MathType
policy for every document. Existing papers may have different styles and sizes.

## Native implementation

MTEF v5 `CHAR` records use a signed *typeface* integer biased by +128:

| Mathematical role | MTEF typeface | Stored byte | Test IDs |
|---|---:|---:|---|
| Text upright | 1 | 0x81 | A7 |
| Function upright | 2 | 0x82 | A5, A6, A12 |
| Variable italic | 3 | 0x83 | A1, A3 |
| Lowercase Greek | 4 | 0x84 | A2 |
| Uppercase Greek | 5 | 0x85 | A8 |
| Symbol | 6 | 0x86 | A1-A13 |
| Vector bold upright | 7 | 0x87 | A7, A13 |
| Number upright | 8 | 0x88 | A4, A10 |

Variable letters are not forced to explicit font definitions; they reference
MathType's semantic style via typeface. `FONT_DEF` and `EQN_PREFS` define those
styles in the original style seed. Named functions use the MTEF `FUNC_START`
option where applicable. The self-owned parser checks CHAR options, MTCode,
typeface, Greek Symbol font position and style profile consistency.

## Supported LaTeX subset for semantic font style

The core adds `\sin`, `\cos`, `\tan`, `\exp`, `\log`, `\ln`, `\lim`,
`\mathrm{LATIN}`, `\text{LATIN}`, `\operatorname{LATIN}`,
`\mathit{LATIN}`, `\mathbf{LATIN}` with a strict grammar. These are not
unrestricted text or font renderers. Whitespace inside styled spans is rejected;
`\epsilon` and `\varphi` are rejected because mapping them to the
same glyph as another command would be a mathematical notation error.
Bold Greek, advanced accents, matrices, integrals and complex alignment
are not yet supported.

## Use

```bash
python scripts/test_font_semantics.py --source real-mathtype.docx
python scripts/build_font_role_test.py --source real-mathtype.docx -o font-test.docx
python scripts/validate_docx.py font-test.docx --expected 15 --require-mathtype
```

For Linux previews: real Times New Roman is used if already installed; otherwise
Tinos (or STIX) is an approximation. Set `MATHTYPE_PREVIEW_FONT` only to an
installed font, and never bundle proprietary font files. Preview typography
and native MTEF typography remain separate.

Windows editing is the required final gate. Compare A5/A7/A8/A12 with C1,
then edit each and save/reopen in MathType 7. Record *inside MathType* styles
independently from the Word PNG previews. A font profile audit may pass on Linux
even when Windows substitutes a missing font or displays a template differently.

## References

- WIRIS, MTEF v5: https://docs.wiris.com/en_US/mathtype-mtef-v5-mathtype-40-and-later
- WIRIS, MathType 7 tutorials: https://docs.wiris.com/en_US/using-mathtype-7/main-tutorials


## Experimental v4 direct-font override

See [font-diagnostic-v4.md](font-diagnostic-v4.md). The standalone
`scripts/mtef_explicit.py` selects explicit `FONT_STYLE_DEF` records and negative
CHAR typeface values rather than semantic MathType style identifiers. This is
not the production default until a Windows comparison proves that the original
MathType fonts display correctly and that editing/saving does not change them.
Do not assume that success at reading FONT_DEF proves correct visual glyphs.

## Editable symbols

When an equation looks correct until Word opens MathType or runs Format Equations,
keep the original file. On a copy compare the source, Word preview, editable
character records and the saved result after an edit. Include short inline
expressions, captions, tables and both sides of tracked replacements.

    python scripts/mtef_compat.py input.docx > before.json
    python scripts/ole_editor.py list input.docx --out inventory.json
    python scripts/mtef_compat.py output.docx > after.json

Match the 1-based object index and paragraph to the inventory and source.
Replacements can move indexes. The report covers supported main-document OLE
objects. It resolves style preferences and explicit font definitions at first
use. Internal spacing and stretching typefaces are outside this test. Unknown
slots, 16-bit positions and variant glyphs requiring a target font check can
produce warnings. A missing or inconsistent known Symbol byte blocks the
generated-file gate. A finding on a pre-existing object calls for inspection.
It does not prove a visible defect or authorize a global rewrite.

| LaTeX | MTCode | Symbol byte |
|---|---|---|
| `\phi` | ϕ U+03D5 | 66 |
| `\varphi` | φ U+03C6 | 6A |
| `\theta` | θ U+03B8 | 71 |
| `\vartheta` | ϑ U+03D1 | 4A |
| `\varepsilon` | ε U+03B5 | 65 |
| `\zeta`, `\eta` | ζ U+03B6, η U+03B7 | 7A, 68 |

Bytes in this table are hexadecimal. JSON positions are decimal. Greek in
Times New Roman keeps its MTCode without a Symbol byte. Check lowercase and
uppercase styles separately. Preserve vector weight, scalar italics, accents
and scripts. Do not globally replace variants, turn a circle operator into a
degree sign, or substitute a Latin lookalike. The native subset rejects
`\epsilon` because a distinct form is not assured by its preview and Symbol
slot. Use an approved donor for unsupported expressions.

For a new expression written from a style donor, the native subset omits
the donor's old TeX Input Language record and rejects unknown preamble
extensions. For unchanged objects keep all bytes. A binary change inside
an OLE stream has no Word text revision of its own. For reversible edits
retain both complete objects and verify acceptance and rejection.

Run `python scripts/test_mtef_compat.py` for synthetic fixtures. For a real
Symbol-style donor run `python scripts/test_font_semantics.py --source sample.docx`
and `python scripts/test_native_writer.py --source sample.docx`. Finish with
[Windows acceptance](windows-acceptance.md) on representative inline,
display and table expressions, including pairs of variants side by side.

To make a Windows test sheet with six editable cases and a checklist, use
a disposable output path and a supported genuine style donor. Keep the file
local because it inherits OLE metadata from the donor.

    python scripts/build_native_ole_test.py --symbols --source sample.docx -o symbols.docx
    python scripts/mtef_compat.py symbols.docx
