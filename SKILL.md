---
name: journal-manuscript-mathtype
description: "Inspect, preserve, edit or generate Word DOCX manuscripts containing native MathType OLE equations. Check MTEF, previews, equation numbering, cross-references and template fidelity. Use for Word reviewer responses (逐条回复), tracked revisions (修订稿), red-marked and clean manuscripts, or final checks of quoted text, equations and tables against the revised manuscript."
---

# MathType in scientific Word documents

Preserve the source file, scientific meaning and requested editing scope. Use the
user’s manuscript or designated template as the baseline. The bundled
`assets/manuscript-template.docx` and [format profile](references/format-profile.md)
are defaults for new manuscripts without another template. Use the current
journal rules when preparing for submission and report conflicts with the
requested draft. Scientific writing, translation and hypothesis development
do not require this toolchain on their own.

## Choose the operation

- **Reviewer responses and manuscript revisions.** For 返修、逐条回复、修订模式、标红稿 or clean copies, first read [the revision and response workflow](references/reviewer-revisions.md). Keep the submission baseline separate from the latest author edits, including deletions. In a numbered manuscript, give new displays the same native numbering and carry the manuscript numbers into the response, even in reverse order. Use the [editable response template](assets/Response_to_Reviewer_template.docx) when no project template takes precedence. Use the [document checks](references/reviewer-revisions.md#交付检查) for the requested set, then verify page and section pointers in the final layout. Apply the object-specific steps below as needed.

- **Inspect or preserve an existing document.** Read [the OLE editor guide](references/custom-ole-editor.md).
  Use `scripts/ole_editor.py list` or `extract` and identify the object by paragraph
  and context. Its index can differ from its equation number. For a single-run
  prose correction, `scripts/safe_text_patch.py` preserves other package parts.
- **Edit a formula.** Follow [editing and native authoring](references/ole-editing-workflows.md).
  Use compatible donor objects or the supported MTEF v5 subset with a genuine
  seed. Keep legacy Equation.3 / MTEF v3 separate. Reject unsupported constructs
  and report the gap. Never silently substitute an image, OMML or another glyph.
- **Generate a new DOCX.** Use the [input schema](references/input-schema.md)
  and [generator workflow](references/docx-generator-workflow.md), including
  the selected backend’s dependencies, licensing, repair sequence and structural
  gates. Keep formula source and stable IDs. Use external adapters only with
  explicit authorization and license review. For implementation work see
  [Linux details](references/mathtype-linux.md), [API](references/api_reference.md),
  [backend design](references/backend-design.md) and [format findings](references/mathtype-facts.md).
- **Diagnose fonts or numbering.** Compare the editable object, preview and Word
  rendering separately. See [font roles](references/math-font-semantics.md),
  [font diagnostics](references/font-diagnostic-v4.md), [native numbering](references/native-numbering.md)
  and [field workflows](references/ole-editing-workflows.md). Ordinary Word SEQ/REF
  fields cannot establish MathType-native numbering. For production previews
  check [licensed fonts](references/true-times-new-roman.md) and use
  [setup instructions](references/preview-font-setup.md) when needed.
- **Prose edits.** Use the requested language, scope and project writing conventions.
  The [English style profile](references/language-profile.md) is optional.

## Symbols that change after opening or updating

For MTEF 5 formulas, run `python scripts/mtef_compat.py draft.docx` on the
input and on each deliverable, including tracked copies. Compare the affected
object, character code, font and position with the formula source. The report
uses Word object order, including inline formulas and table cells. Exit 2
flags errors or no objects. Exit 0 can still include warnings that need review.
A preview can survive an incorrect editable character. Follow the
[symbol checks](references/math-font-semantics.md#editable-symbols) before
changing a variant or font. Keep edits to existing papers within scope.

## Check the actual baseline

Run from the skill root. With a supplied reference use

```bash
python scripts/audit_format.py draft.docx --reference original.docx
```

The comparison uses the reference’s MS Body or Normal paragraph style. Set
`--body-style "Custom Name"` for another shared style, or to disambiguate.
Without `--reference` the script tests the built-in Letter, 2.54 cm, Times New
Roman 12 pt profile. A missing MS Body in another template calls for checking
the baseline. `--json report.json` saves the findings. Exit 0 covers the
reported geometry and font checks only. Exit 2 flags differences, insufficient
input or an error. Inspect the report. The script cannot certify typography,
theme resolution, all document parts or rendered layout.

For changed objects, verify OLE/CFB, MTEF, previews, relationships, numbering
and reference targets as applicable. Verify preservation of unrelated content
and inspect affected pages at final size. Apply [release checks](references/quality-gates.md)
for the chosen path. Linux checks cannot establish Windows editability. Report
it as unverified until [Word and MathType acceptance](references/windows-acceptance.md)
has actually been completed.
