"""Offline character-level fixtures. No manuscript or external writer required."""
import unittest
from mtef_check import parse
from mtef_compat import audit
from mtef_font_audit import read_font_profile
from mtef_subset import make_mtef, validate_subset_mtef, glyph_record, GREEK
from mtef_explicit import make_mtef_explicit


def sample(body, extra=b'', greek=2):
    # Synthetic prefs. An opaque encoding name deliberately shifts the body
    # beyond the old byte window. The sizes list has one 12 pt entry.
    head = b'\x05\x01\x00\x07\x00DSMT7\0\x01'
    fonts = b'\x11\x05Times New Roman\0\x11\x03Symbol\0'
    enc = b'\x13' + b'x' * 325 + b'\0'
    prefs = bytes([18,0,1,0x21,0x2f,0,8,1,0,1,0,1,2,greek,2,2,0,2,0,1,1,1,0])
    return head + extra + enc + fonts + prefs + b'\x0a\x01\0' + body + b'\0\0'


class Compatibility(unittest.TestCase):
    def test_variants_and_inline_scripts(self):
        seed = sample(glyph_record('x'))
        tex = r'\phi+\varphi+\theta+\vartheta+\varepsilon+\zeta+\eta'
        for inline in (False, True):
            m = make_mtef(tex, seed, inline)
            validate_subset_mtef(m)
            self.assertEqual(m[11], int(inline))
            actual = [(mt, pos) for tf,mt,pos,_ in parse(m)[1].characters if tf==132]
            self.assertEqual(actual, [(0x3D5,102),(0x3C6,106),(0x3B8,113),
                                      (0x3D1,74),(0x3B5,101),(0x3B6,122),(0x3B7,104)])
            self.assertFalse(audit(make_mtef_explicit(tex,seed,inline))['errors'])
        for name in GREEK:
            self.assertFalse(audit(make_mtef(chr(92)+name,seed))['errors'])
        validate_subset_mtef(make_mtef(r"\sqrt{\theta^{2}}",seed))
        validate_subset_mtef(make_mtef(r'\theta_{c}+\varepsilon_{\mathrm{mach}}',seed))
        with self.assertRaises(ValueError):
            make_mtef(r'\epsilon',seed)

    def test_wrong_or_missing_slot_even_when_structurally_valid(self):
        for body,reason in [(b'\x02\x04\x84\xc6\x03f','wrong_position'),
                            (b'\x02\0\x86/\0','missing_position')]:
            self.assertEqual(audit(sample(body))['errors'][0]['reason'],reason)
        self.assertFalse(audit(sample(b'\x02\0\x84\xb8\x03',greek=1))['errors'])
        self.assertEqual(audit(sample(glyph_record('θ'),greek=1))['errors'][0]['reason'],
                         'symbol_position_on_non_symbol_font')

    def test_mixed_greek_fonts(self):
        seed = sample(glyph_record('x'), greek=1)
        m = make_mtef(r'\frac{\theta_c}{\Theta}',seed)
        validate_subset_mtef(m)
        self.assertEqual([(t,pos) for t,_,pos,_ in parse(m)[1].characters if t in (132,133)],
                         [(132,None),(133,81)])
        self.assertFalse(audit(m)['errors'])

    def test_explicit_style_at_first_use(self):
        phi = b'\x02\x04\x7f\xd5\x03f'
        self.assertFalse(audit(sample(b'\x08\x02\x02'+phi))['errors'])
        self.assertEqual(audit(sample(phi+b'\x08\x02\x02'))['errors'][0]['reason'],
                         'unresolved_style')

    def test_input_metadata_only_removed_on_rewrite(self):
        old = b'TeX Input Language\0old\0'
        extra = bytes([102,len(old)])+old
        seed = sample(glyph_record('x'), extra)
        self.assertEqual(len(read_font_profile(seed)['extensions']),1)
        self.assertNotIn(old,make_mtef('y',seed))
        self.assertIn(old,seed)
        with self.assertRaises(ValueError):
            make_mtef('y',sample(glyph_record('x'),bytes([103,1,0])))
        with self.assertRaises(ValueError):
            read_font_profile(seed[:13]+b'\xff\xff\xff'+seed[14:])


if __name__ == '__main__':
    unittest.main()
