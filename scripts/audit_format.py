#!/usr/bin/env python3
"""Audit DOCX page geometry and body fonts against a reference or the built-in profile."""
from __future__ import annotations

import argparse
import json
from pathlib import Path
from zipfile import BadZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.exceptions import PackageNotFoundError
from docx.oxml.ns import qn
from lxml.etree import XMLSyntaxError


def geometry(section):
    def cm(values):
        return [round(x.cm, 2) if x is not None else None for x in values]
    return {
        'paper_cm': cm((section.page_width, section.page_height)),
        'margins_cm': cm((section.left_margin, section.right_margin,
                          section.top_margin, section.bottom_margin)),
    }


def font_settings(rpr):
    """Return declarations, keeping theme names distinct from literal font names."""
    values = {}
    if rpr is not None:
        fonts = rpr.find(qn('w:rFonts'))
        if fonts is not None:
            for script in ('ascii', 'hAnsi', 'eastAsia'):
                theme = fonts.get(qn('w:' + script + 'Theme'))
                name = fonts.get(qn('w:' + script))
                if theme or name:
                    values[script] = 'theme:' + theme if theme else name
        size = rpr.find(qn('w:sz'))
        if size is not None:
            values['font_size_pt'] = int(size.get(qn('w:val'))) / 2
    return values


def inherited(style):
    values = {}
    seen = set()
    while style is not None:
        if style.style_id in seen:
            raise ValueError(f'Cyclic style inheritance at {style.name}')
        seen.add(style.style_id)
        values = {**font_settings(style.element.find(qn('w:rPr'))), **values}
        base = style.base_style
        if base is None and style.element.find(qn('w:basedOn')) is not None:
            raise ValueError(f'Unresolved base style for {style.name}')
        style = base
    return values


def paragraphs(doc):
    """Use the declared paragraph ID so a broken style cannot fall back to Normal."""
    default = doc.styles.default(WD_STYLE_TYPE.PARAGRAPH)
    for p in doc.paragraphs:
        if p.text.strip():
            yield p, p._p.style or (default.style_id if default is not None else None)


def reference_body(doc):
    used = {style_id for _, style_id in paragraphs(doc)}
    for name in ('MS Body', 'Normal'):
        if name in doc.styles and (not used or doc.styles[name].style_id in used):
            return name
    raise ValueError('Cannot select a reference body style. Specify --body-style NAME.')


def extract(path, body_style='MS Body'):
    doc = Document(path)
    sections = [geometry(sec) for sec in doc.sections]
    if not sections:
        raise ValueError(f'No page section in {path}')
    result = {**sections[0], 'sections': sections, 'styles': {}, 'body_style': body_style}
    for name in dict.fromkeys(('MS Title', 'MS Body', 'Normal', 'Heading 1', 'Heading 2',
                               'MS Figure Caption', 'MS Table Caption', 'MS Table Cell',
                               'MS References', body_style)):
        if name not in doc.styles or doc.styles[name].type != WD_STYLE_TYPE.PARAGRAPH:
            result['styles'][name] = {'error': 'missing paragraph style'}
            continue
        st = doc.styles[name]
        fmt = st.paragraph_format
        result['styles'][name] = {
            'font': st.font.name,
            'font_size_pt': round(st.font.size.pt, 2) if st.font.size else None,
            'bold': st.font.bold, 'italic': st.font.italic,
            'line_spacing': fmt.line_spacing, 'align': str(fmt.alignment),
            'first_indent_cm': round(fmt.first_line_indent.cm, 2) if fmt.first_line_indent else 0,
        }
    if 'error' in result['styles'][body_style]:
        return result
    st = doc.styles[body_style]
    defaults = doc.styles.element.find('/'.join(qn('w:' + tag)
                                               for tag in ('docDefaults', 'rPrDefault', 'rPr')))
    body = {**font_settings(defaults), **inherited(st)}
    samples = []
    count = total = 0
    char_styles = {}
    for p, style_id in paragraphs(doc):
        total += 1
        if style_id != st.style_id:
            continue
        count += 1
        for run in p.runs:
            if not run.text.strip():
                continue
            key = run._r.style
            if key not in char_styles:
                char = run.style
                # python-docx falls back to the default character style for dangling IDs.
                if key is not None and (char is None or char.style_id != key):
                    raise ValueError(f'{path}: unresolved character style {key!r} in {body_style!r}')
                char_styles[key] = inherited(char)
            sample = {**body, **char_styles[key], **font_settings(run._r.rPr)}
            if sample not in samples:
                samples.append(sample)
    result.update(body_font=body, body_paragraphs=count, text_paragraphs=total,
                  body_text_fonts=samples)
    return result


def compare(result, reference):
    issues = []
    style = result['body_style']
    expected = reference['sections'] if reference else [
        {'paper_cm': [21.59, 27.94], 'margins_cm': [2.54] * 4}]
    actual = result['sections']
    if len(expected) > 1 and len(actual) != len(expected):
        issues.append(f'Section count differs: expected {len(expected)}, found {len(actual)}')
    for i, section in enumerate(actual):
        if len(expected) > 1 and i >= len(expected):
            break
        target = expected[0 if len(expected) == 1 else i]
        for key, values in section.items():
            if None in values or None in target[key]:
                issues.append(f'Section {i+1}: missing {key} in document or reference')
            elif values != target[key]:
                issues.append(f'Section {i+1}: {key} differs: expected {target[key]}, found {values}')
    result['text_comparison'] = 'not performed'
    for label, data in (('Document', result), ('Reference', reference)):
        if data is None:
            continue
        if 'body_font' not in data:
            issues.append(f'{label}: missing paragraph style {style!r}. '
                          'Check --reference and --body-style.')
        elif data['text_paragraphs'] and not data['body_paragraphs']:
            issues.append(f'{label}: {style!r} is defined but unused in text paragraphs. '
                          'Check --body-style.')
        elif data['body_paragraphs'] and not data['body_text_fonts']:
            issues.append(f'{label}: no comparable top-level text runs in {style!r}')
    if 'body_font' not in result or (reference and 'body_font' not in reference):
        return issues
    if not reference:
        for key, value in (('ascii', 'Times New Roman'), ('font_size_pt', 12)):
            if result['body_font'].get(key) != value:
                issues.append(f'Built-in profile requires {key}={value} in style {style!r}')
        return issues
    if reference['body_paragraphs'] and not result['text_paragraphs']:
        issues.append(f'Document: no comparable text paragraphs in style {style!r}')
    if reference['body_font'] != result['body_font']:
        issues.append(f'Inherited font or size declarations differ for {style!r}')
    if result['body_text_fonts'] and (reference['body_text_fonts'] or not reference['text_paragraphs']):
        # An empty template can define a body style but has no actual text samples.
        result['text_comparison'] = ('text against reference text' if reference['body_text_fonts']
                                     else 'text against template style only')
        expected_fonts = reference['body_text_fonts'] or [reference['body_font']]
        if any(font not in expected_fonts for font in result['body_text_fonts']):
            issues.append(f'{style!r} text uses font or size combinations absent from the reference')
    return issues


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('docx', type=Path)
    ap.add_argument('--reference', type=Path, help='DOCX with the intended styles and geometry')
    ap.add_argument('--body-style', help='Same paragraph style in both files. Default: MS Body '
                    'for built-in checks or MS Body / Normal as used by the reference.')
    ap.add_argument('--json', type=Path)
    args = ap.parse_args()
    try:
        if args.json and args.json.exists() and any(
                p and args.json.samefile(p) for p in (args.docx, args.reference)):
            ap.error('--json must not overwrite an input DOCX')
        style = args.body_style or (reference_body(Document(args.reference))
                                    if args.reference else 'MS Body')
        result = extract(args.docx, style)
        ref = extract(args.reference, style) if args.reference else None
        result['baseline'] = str(args.reference) if ref else 'built-in Letter / 2.54 cm / Times New Roman 12 pt'
        if ref:
            result['reference'] = ref
        result['scope'] = ('Paper and margins to 0.01 cm, selected paragraph style font/size. '
                           'Reference mode compares font/size patterns in top-level text runs. '
                           'Theme IDs are symbolic. No layout, glyph or OLE verification.')
        result['warnings'] = compare(result, ref)
        output = json.dumps(result, ensure_ascii=False, indent=2)
        if args.json:
            args.json.write_text(output + '\n', encoding='utf-8')
        print(output)
        return 2 if result['warnings'] else 0
    except (OSError, PackageNotFoundError, BadZipFile, XMLSyntaxError,
            ValueError, KeyError, TypeError) as exc:
        ap.error(str(exc))


if __name__ == '__main__':
    raise SystemExit(main())
