# Preview font setup

Run commands from the skill root. Example file names, object counts and indexes must be replaced by those of the actual document. Preserve the source and use a separate output. Check existing dependencies before installing anything.

## Install real Times New Roman on the Linux host

**Before production preview rendering**, install the licensed original font family
in the current Linux host (not merely in the DOCX metadata). Run
`python -m pip install -r requirements-native-test.txt` and choose one of:

```bash
# Debian/Ubuntu with the appropriate repository enabled and Internet access:
bash scripts/install_tnr.sh --apt
# Or install four licensed local font faces on a server without Internet:
bash scripts/install_tnr.sh --from-dir /path/to/licensed-fonts
```

The APT route uses the Microsoft Core Fonts installer and leaves any license
agreement to the user; it does not auto-accept. On Debian 13 it requires the
**contrib** component; Ubuntu requires **multiverse**. The local route verifies
the font's *internal family name and style flags* before installing. Then run:

```bash
python scripts/check_tnr.py --strict --summary
python scripts/native_preview.py --check
python scripts/test_tnr_font_policy.py
```

A report of Tinos from `fc-match 'Times New Roman'` is an alias, **not a real
font installation**. The Skill's checks explicitly reject such a substitution.
Never copy proprietary font files into the Skill ZIP or deliver them as assets.
For complete requirements, sources and network troubleshooting, see
[true-times-new-roman.md](true-times-new-roman.md).

## Strict preview rendering (native equations)

For Linux authoring of a Word `.docx` with real MathType OLE formulas, run
`python scripts/native_preview.py --check` before generating preview images.
If Times New Roman Regular/Italic/Bold/Bold Italic is unavailable, **fail** and
explain installation. Do not claim Tinos is Times New Roman. The user may
explicitly set `MATHTYPE_PREVIEW_FONT=Tinos` for visual-only regression tests,
never for publication-ready fidelity. STIX may still supply symbols missing
from genuine TNR; exact MathType equation layout and MathType-native numbering
require separate validation. See [true-times-new-roman.md](true-times-new-roman.md).
