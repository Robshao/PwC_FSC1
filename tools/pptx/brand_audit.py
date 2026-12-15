"""Check a .pptx against the PwC Taiwan rules in CLAUDE.md.
Usage: python3 -I tools/pptx/brand_audit.py DECK.pptx
Reports: font pairs, text colours, shape fills, white-text rule, italic, theme fonts and forbidden words.
"""
import sys, re, zipfile, collections
from pptx import Presentation

A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
ns = {'a': A, 'p': P}
BAD_FILL = {'000000': 'black', 'FE7C39': 'Orange 400', 'FFAA72': 'Orange 300'}
FORBIDDEN = re.compile(r'[|｜!！⚠①②③]|推論|假設|驗證|數據|初稿|待確認|VP\d|重點：')
OK_PAIRS = {('Arial', '微軟正黑體'), ('Georgia', 'SimSun')}

path = sys.argv[1]
prs = Presentation(path)
issues = collections.defaultdict(list); pairs = collections.Counter(); fills = collections.Counter()
for i, s in enumerate(prs.slides, 1):
    tree = s.shapes._spTree
    for sp in tree.iter('{%s}sp' % P):
        f = sp.find('p:spPr/a:solidFill/a:srgbClr', ns)
        f = f.get('val') if f is not None else None
        if f: fills[f] += 1
        if f in BAD_FILL: issues['background ' + BAD_FILL[f]].append(i)
    for r in tree.iter('{%s}r' % A):
        t = r.findtext('a:t', namespaces=ns) or ''
        if not t.strip(): continue
        rp = r.find('a:rPr', ns)
        lat = rp.find('a:latin', ns) if rp is not None else None
        ea = rp.find('a:ea', ns) if rp is not None else None
        pair = (lat.get('typeface') if lat is not None else 'inherit', ea.get('typeface') if ea is not None else 'inherit')
        pairs[pair] += 1
        if pair not in OK_PAIRS: issues['font pair %s+%s' % pair].append((i, t[:12]))
        if rp is not None and rp.get('i') == '1': issues['italic'].append((i, t[:12]))
        c = rp.find('a:solidFill/a:srgbClr', ns) if rp is not None else None
        col = c.get('val') if c is not None else 'inherit'
        if col not in ('000000', 'FFFFFF', 'inherit'): issues['text colour %s (allowed only for chart numbers)' % col].append((i, t[:12]))
        if col == 'FFFFFF' and int(rp.get('sz', '0')) <= 1800: issues['white text 18pt or smaller'].append((i, t[:12]))
        if FORBIDDEN.search(t): issues['forbidden word'].append((i, t[:20]))
z = zipfile.ZipFile(path)
for n in z.namelist():
    if re.match(r'ppt/theme/theme\d+\.xml$', n):
        x = z.read(n).decode('utf8')
        for tag, want in (('majorFont', 'SimSun'), ('minorFont', '微軟正黑體')):
            m = re.search(r'<a:%s>.*?<a:ea typeface="([^"]*)"' % tag, x, re.S)
            if not m or m.group(1) != want: issues['theme %s ea font should be %s' % (tag, want)].append(n)
print('font pairs:', dict(pairs)); print('fills:', dict(fills))
if not issues: print('PASS: no brand issues found')
for k, v in issues.items(): print('ISSUE', k, len(v), v[:8])
