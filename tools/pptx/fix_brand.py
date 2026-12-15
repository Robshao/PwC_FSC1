"""Post-process a deck so it meets PwC Taiwan font rules (CLAUDE.md rule 3 and 9).
1. Theme fonts: headings Georgia + SimSun, body Arial + 微軟正黑體 (including the Traditional Chinese script slot).
2. Every paragraph in slides gets an end-of-paragraph font, so newly typed text stays in the brand fonts.
Usage: python3 -I fix_brand.py IN.pptx OUT.pptx
"""
import sys, zipfile, re
from lxml import etree

A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
def q(t): return '{%s}%s' % (A, t)

def fix_theme(xml):
    root = etree.fromstring(xml)
    for tag, latin, ea in (('majorFont', 'Georgia', 'SimSun'), ('minorFont', 'Arial', '微軟正黑體')):
        for f in root.iter(q(tag)):
            for t, v in (('latin', latin), ('ea', ea)):
                e = f.find(q(t)); e.set('typeface', v)
                for a in ('panose', 'pitchFamily', 'charset'):
                    if a in e.attrib: del e.attrib[a]
            hant = [e for e in f.findall(q('font')) if e.get('script') == 'Hant']
            if hant: hant[0].set('typeface', ea)
            else:
                e = etree.SubElement(f, q('font')); e.set('script', 'Hant'); e.set('typeface', ea)
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)

def fix_slide(xml):
    root = etree.fromstring(xml)
    n = 0
    for sp in root.iter('{%s}sp' % P, '{%s}graphicFrame' % P):
        is_title = sp.find('.//{%s}ph' % P) is not None and sp.find('.//{%s}ph' % P).get('type') in ('title', 'ctrTitle')
        for p in sp.iter(q('p')):
            if p.find(q('endParaRPr')) is not None: continue
            r = p.find(q('r'))
            rp = r.find(q('rPr')) if r is not None else None
            latin = rp.find(q('latin')).get('typeface') if rp is not None and rp.find(q('latin')) is not None else ('Georgia' if is_title else 'Arial')
            ea = 'SimSun' if latin == 'Georgia' else '微軟正黑體'
            e = etree.SubElement(p, q('endParaRPr')); e.set('lang', 'zh-TW')
            if rp is not None and rp.get('sz'): e.set('sz', rp.get('sz'))
            e.set('dirty', '0')
            fill = etree.SubElement(e, q('solidFill')); etree.SubElement(fill, q('srgbClr')).set('val', '000000')
            etree.SubElement(e, q('latin')).set('typeface', latin)
            etree.SubElement(e, q('ea')).set('typeface', ea)
            etree.SubElement(e, q('cs')).set('typeface', latin)
            n += 1
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True), n

src, dst = sys.argv[1], sys.argv[2]
zin = zipfile.ZipFile(src); zout = zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED); total = 0
for item in zin.infolist():
    data = zin.read(item.filename)
    if re.match(r'ppt/theme/theme\d+\.xml$', item.filename): data = fix_theme(data)
    elif re.match(r'ppt/slides/slide\d+\.xml$', item.filename):
        data, n = fix_slide(data); total += n
    zout.writestr(item, data)
zout.close(); print('paragraph ends fixed:', total)
