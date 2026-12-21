"""Read-only check of editable MathType 5 character records, independent of previews."""
import argparse
import json
from collections import Counter
from zipfile import ZipFile

from mtef_check import Bad, CHAR_ENC8, parse
from struct import error as StructError
from mtef_font_audit import read_font_profile
from mtef_positions import GREEK_POS, SYMBOL_POS, MTCODE
from ole_editor import FormulaDocument
from ole_native import CompoundFile

POSITIONS = {**SYMBOL_POS, **GREEK_POS}
POSITIONS.update({chr(v): SYMBOL_POS[k] for k, v in MTCODE.items() if k in SYMBOL_POS})


def audit(mtef):
    _, reader = parse(mtef)
    profile = read_font_profile(mtef)
    explicit = profile['explicit_font_styles']
    fonts = profile['fonts']
    definitions = iter(reader.body_fonts)
    event = next(definitions, None)
    styles = profile['styles']
    result = dict(errors=[], warnings=[], greek=Counter(), characters=len(reader.characters))
    for i, (tf, mt, pos, opt) in enumerate(reader.characters, 1):
        # MathType can define a new explicit font immediately before first use.
        while event and event[0] < i:
            _, tag, key, value = event
            if tag == 17:
                fonts.append(dict(name=value, encoding_index=key))
            else:
                font = fonts[key-1]['name'] if 0 < key <= len(fonts) else None
                explicit.append(dict(font=font, font_id=key))
            event = next(definitions, None)
        face = tf - 128
        if face > 12:  # fnEXPAND, fnSPACE and other internal typefaces
            continue
        table = explicit if face < 0 else styles
        style = table[abs(face)-1] if 0 < abs(face) <= len(table) else {}
        font = style.get('font')
        ch = chr(mt) if mt is not None else ''
        expected = POSITIONS.get(ch)
        if ch in GREEK_POS:
            result['greek'][ch] += 1

        def flag(reason, severity='errors'):
            result[severity].append(dict(char_index=i, char=ch, code=f'U+{mt:04X}' if ch else None,
                                         typeface=face, font=font, position=pos, expected=expected,
                                         reason=reason))

        if not font:
            flag('unresolved_style')
        elif face == 6 and font != 'Symbol':
            flag('symbol_style_font')
        elif font == 'Symbol':
            if pos is None:
                flag('missing_position')
            elif expected is None or not opt & CHAR_ENC8:
                flag('unverified_position', 'warnings')
            elif pos != expected:
                flag('wrong_position')
        elif ch in GREEK_POS:
            if pos is not None:
                flag('symbol_position_on_non_symbol_font')
            elif ch in 'ϕϑϵϱϖ':
                flag('check_variant_in_target_font', 'warnings')
        if face in (4, 5) and ch in GREEK_POS and (face == 5) != ch.isupper():
            flag('greek_case_style')
        if ch in 'ϵϱ' and font == 'Symbol':
            flag('shared_symbol_slot', 'warnings')
        if ch in '〈〉' and face == 6:
            flag('cjk_angle_code', 'warnings')
    return result


def inspect(path):
    doc = FormulaDocument(path)
    report = dict(objects=len(doc.formulas), parsed=0, characters=0, greek=Counter(),
                  errors=[], warnings=[], windows_editing_verified=False)
    with ZipFile(path) as z:
        for f in doc.formulas:
            loc = dict(index=f.index, paragraph=f.paragraph, part=f.object_part)
            try:
                native = CompoundFile(z.read(f.object_part)).read('Equation Native')
                start = int.from_bytes(native[:2], 'little')
                size = int.from_bytes(native[8:12], 'little')
                if start < 12 or not size or start + size > len(native):
                    raise ValueError('Invalid Equation Native bounds')
                findings = audit(native[start:start+size])
            except (Bad, ValueError, IndexError, RuntimeError, StructError) as e:
                report['errors'].append(dict(**loc, reason=str(e)))
                continue
            report['parsed'] += 1
            report['characters'] += findings['characters']
            report['greek'].update(findings['greek'])
            for level in ('errors', 'warnings'):
                report[level].extend({**loc, **entry} for entry in findings[level])
    if not report['objects']:
        report['errors'].append(dict(reason='no_equations'))
    report['pass'] = not report['errors']
    return report


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('docx')
    args = parser.parse_args()
    report = inspect(args.docx)
    print(json.dumps(report, indent=2, ensure_ascii=False))
    raise SystemExit(0 if report['pass'] else 2)
