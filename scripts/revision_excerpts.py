"""Optional checks for the numbered-display and verbatim-excerpt modes of check_revision_set."""
import hashlib
import re
from collections import Counter
from zipfile import ZipFile

from ole_native import CompoundFile

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
O = '{urn:schemas-microsoft-com:office:office}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
CAPTION = re.compile(r'^(Table|Figure|Fig\.)\s+(\d+)\.\s')
LABEL = re.compile(r'\(\s*(\d+)\s*\)')


def normal(text):
    return ' '.join(text.split())


def instructions(p):
    return ''.join(e.text or '' for e in p.iter(W+'instrText'))


def is_equation(e):
    return e.tag == O+'OLEObject' and e.get('ProgID', '').startswith(('Equation.', 'MathType.'))


def visible(p):
    return normal(''.join(e.text or '' for e in p.iter(W+'t')))


def displays(body):
    # Look beyond named styles. Several MathType objects can form a single display.
    for i, p in enumerate(body, 1):
        if p.tag != W+'p' or not any(is_equation(e) for e in p.iter(O+'OLEObject')):
            continue
        text = visible(p).strip('.,;:，。；： ')
        code = instructions(p)
        style = p.find(W+'pPr/'+W+'pStyle')
        if (not text or LABEL.fullmatch(text) or 'MTPlaceRef' in code
                or (style is not None and style.get(W+'val') == 'MTDisplayEquation')):
            labels = LABEL.findall(code) or LABEL.findall(text)
            yield i, p, labels[0] if len(labels) == 1 else None


def closed_fields(p):
    """The supported MathType macros and their nested fields occupy one paragraph."""
    stack = []
    for token in p.iter(W+'fldChar'):
        kind = token.get(W+'fldCharType')
        if kind == 'begin':
            stack.append(False)
        elif kind == 'separate' and stack and not stack[-1]:
            stack[-1] = True
        elif kind == 'end' and stack:
            stack.pop()
        else:
            return False
    return not stack


def check_numbers(body, name, errors):
    numbers = {}
    starts = Counter(x.get(W+'id') for x in body.iter(W+'bookmarkStart'))
    ends = Counter(x.get(W+'id') for x in body.iter(W+'bookmarkEnd'))
    rows = list(displays(body))
    if not rows:
        errors.append(f'{name}: no standalone MathType displays found')
    for expected, (i, p, label) in enumerate(rows, 1):
        code = instructions(p)
        seq = code + ' ' + ' '.join(x.get(W+'instr', '') for x in p.iter(W+'fldSimple'))
        location = f'{name} body item {i}'
        if label != str(expected):
            errors.append(f'{location}: expected ({expected}), found {label or "no unique number"}')
        if not ('MTPlaceRef' in code and re.search(r'SEQ\s+MTEqn\s+\\h\b', seq)
                and re.search(r'SEQ\s+MTEqn\s+\\c\b', seq)):
            errors.append(f'{location}: check native MathType numbering fields')
        marks = [m for m in p.iter(W+'bookmarkStart') if m.get(W+'name','').startswith('ZEqnNum')]
        local_ends = {m.get(W+'id') for m in p.iter(W+'bookmarkEnd')}
        for mark in marks:
            key = mark.get(W+'name')
            bid = mark.get(W+'id')
            if (key in numbers or not bid or bid not in local_ends
                    or starts[bid] != 1 or ends[bid] != 1):
                errors.append(f'{location}: duplicate or incomplete equation bookmark {key}')
            numbers[key] = label
    # Some unreferenced numbers have no ZEqnNum bookmark. Check every explicit target.
    for i, p in enumerate(body, 1):
        if p.tag != W+'p':
            continue
        code = instructions(p)
        if ('MTPlaceRef' in code or 'GOTOBUTTON' in code) and not closed_fields(p):
            errors.append(f'{name} body item {i}: unbalanced MathType fields')
        for chunk in re.split(r'GOTOBUTTON\s+', code)[1:]:
            target = re.match(r'(ZEqnNum\d+)\b', chunk)
            if not target:
                continue
            key = target[1]
            cache = LABEL.search(chunk)
            ref = re.search(r'\bREF\s+(ZEqnNum\d+)\b', chunk)
            if not ref or ref[1] != key or not cache or cache[1] != numbers.get(key):
                errors.append(f'{name} body item {i}: check equation reference {key}')
    print(f'{name}: {len(rows)} standalone display candidates, {len(numbers)} MathType bookmarks.')


def signature(node, z, refs):
    """Keep the position of every editable equation, including ones between adjacent words."""
    chunks = []
    for el in node.iter():
        if el.tag == W+'t':
            chunks.append(el.text or '')
        elif el.tag in (W+'tab', W+'br') and not el.attrib:
            chunks.append(' ')
        elif is_equation(el):
            native = CompoundFile(z.read(refs[el.get(R+'id')])).read('Equation Native')
            chunks.append('⟦'+hashlib.sha256(native).hexdigest()+'⟧')
    return normal(''.join(chunks))


def read_excerpts(body, z, refs):
    text = [signature(p, z, refs) if p.tag == W+'p' else '' for p in body]
    equations = [(i, label, normal(LABEL.sub('', signature(p, z, refs)))) for i,p,label in displays(body)]
    # Match by the caption on the actual object, never by response order.
    captions = []
    for i, paragraph in enumerate(text):
        match = CAPTION.match(paragraph)
        if not match:
            continue
        table = match[1] == 'Table'
        j = i + (1 if table else -1)
        asset = None
        while 0 <= j < len(body):
            node = body[j]
            if table and node.tag == W+'tbl':
                asset = tuple(tuple(signature(cell, z, refs) for cell in row.findall(W+'tc'))
                              for row in node.findall(W+'tr'))
                break
            images = [el.get(R+'embed') for el in node.iter(A+'blip') if el.get(R+'embed')]
            if not table and images:
                asset = tuple(hashlib.sha256(z.read(refs[k])).digest() for k in images)
                break
            if text[j] or node.tag != W+'p' or images:
                break
            j += 1 if table else -1
        captions.append((match[0].strip(), paragraph, asset))
    return text, equations, captions


def compare_excerpts(clean, reply, errors):
    prose, equations, captions = clean
    text, rows, assets = reply
    quotes = [(i, s[1:-1]) for i,s in enumerate(text, 1) if s.startswith('“') and s.endswith('”')]
    for i, q in quotes:
        if q and not any(q in v for v in prose):
            errors.append(f'response body item {i}: check quoted text and embedded equations')
    for i, label, value in rows:
        if not any((label,value) == (n,v) for _,n,v in equations):
            errors.append(f'response body item {i}: display content or manuscript number differs')
    for name, caption, asset in assets:
        if asset is None or (name,caption,asset) not in captions:
            errors.append(f'response {name}: check caption and adjacent table cells or embedded figure')
    print(f'Compared {len(quotes)} quoted passages, {len(rows)} display rows and {len(assets)} numbered captions with assets.')


def inspect_set(args, parts, errors):
    collected = {}
    for key in ('clean','marked','tracked','responses'):
        path = getattr(args, key)
        if not path or (key == 'responses' and not args.check_excerpts):
            continue
        with ZipFile(path) as z:
            root, refs, _ = parts(z)
            body = root.find(W+'body')
            if args.numbered_displays and key != 'responses':
                check_numbers(body, key, errors)
            if args.check_excerpts and key in ('clean','responses'):
                collected[key] = read_excerpts(body, z, refs)
    if args.check_excerpts:
        compare_excerpts(collected['clean'], collected['responses'], errors)
