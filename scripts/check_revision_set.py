"""Read-only preflight for the team's Word revision set. Checks main-story text, not visual or scientific equivalence."""
import argparse, re, sys, zipfile, hashlib
from xml.etree import ElementTree as ET
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
O='{urn:schemas-microsoft-com:office:office}'
R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
def norm(s):return ' '.join(s.split())
def read(path,reject=False):
    with zipfile.ZipFile(path) as z:
        root=ET.fromstring(z.read('word/document.xml'))
        refs={e.get('Id'):e.get('Target') for e in ET.fromstring(z.read('word/_rels/document.xml.rels'))}
        edits=[e for e in root.iter() if e.tag in (W+'ins',W+'del')]
        for p in list(root.iter()):
            for e in list(p):
                if e.tag in ((W+'ins',W+'moveTo') if reject else (W+'del',W+'moveFrom')):p.remove(e)
        def text(e):
            return norm(''.join(u.text or '' for u in e.iter() if u.tag in (W+'t',W+'delText','{http://schemas.openxmlformats.org/officeDocument/2006/math}t')))
        paras=[v for p in root.iter(W+'p') if (v:=text(p))]
        objs=[hashlib.sha256(z.read('word/'+refs[e.get(R+'id')])).digest() for e in root.iter(O+'OLEObject')]
        tables=[tuple(tuple(text(c) for c in row.findall(W+'tc')) for row in t.findall(W+'tr')) for t in root.iter(W+'tbl')]
        if reject:tables=[t for t in tables if any(v for row in t for v in row)]
        return paras,objs,tables,len(edits)
def main():
    a=argparse.ArgumentParser(description=__doc__)
    a.add_argument('--clean',required=True)
    for s in ['baseline','tracked','marked','responses']:a.add_argument('--'+s)
    args=a.parse_args()
    if args.baseline and not args.tracked:a.error('--baseline requires --tracked')
    errors=[]
    def compare(x,y,label):
        for i,kind in enumerate(['paragraph text','OLE binary sequence','table text']):
            if x[i]!=y[i]:
                pos=next((j for j,(u,v) in enumerate(zip(x[i],y[i])) if u!=v),min(len(x[i]),len(y[i])))
                errors.append(f'{label}: {kind} differs from item {pos+1} ({len(x[i])} vs {len(y[i])})')
    c=read(args.clean)
    if c[3]:errors.append('clean contains change records')
    if args.marked:
        m=read(args.marked)
        if m[3]:errors.append('marked contains change records')
        compare(c,m,'clean vs marked')
    if args.tracked:
        t=read(args.tracked)
        if not t[3]:errors.append('no insertions or deletions in tracked')
        compare(c,t,'clean vs accept')
        if args.baseline:compare(read(args.baseline),read(args.tracked,True),'baseline vs reject')
    if args.responses:
        p,_,tabs,_=read(args.responses)
        comments=sum(bool(re.match(r'^Comment\s+\d+',v)) for v in p)
        answers=sum(v.startswith('Response:') for v in p)
        if not comments or comments!=answers:errors.append('check comment / response pairs')
        quotes=[s[1:-1] for s in p if s.startswith('“') and s.endswith('”')]
        for q in quotes:
            if q and not any(q in v for v in c[0]):errors.append('unmatched quotation '+q[:65])
        for s in p:
            if re.match(r'^(?:Table|Figure|Fig\.)\s+\d+\.\s',s) and not any(v.startswith(s) for v in c[0]):errors.append('check caption '+s[:65])
        other=[i+1 for i,t in enumerate(tabs) if t not in c[2]]
        print(f'{comments} comments, {answers} replies, {len(quotes)} full-paragraph quotations. Check unmatched tables (reply order, may be reply-only): {other}')
    print(f'Clean: {len(c[0])} text paragraphs, {len(c[1])} embedded objects, {len(c[2])} tables.')
    for msg in errors:print(msg,file=sys.stderr)
    return int(bool(errors))
if __name__=='__main__':sys.exit(main())
