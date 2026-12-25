"""Build the standalone MicasUI converter from the three supplied Office templates."""

from pathlib import Path
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED
from lxml import etree as E
import re, io, base64, posixpath
ROOT = Path(__file__).resolve().parent

def b64(data):
    return base64.b64encode(data).decode()

def tree(x):
    return E.fromstring(x)

def data(n):
    return E.tostring(n, encoding='utf-8', xml_declaration=True, standalone=True)

def rm(e):
    e.getparent().remove(e)

def tag(e):
    return E.QName(e).localname

def sanitize(xml):
    t = tree(xml)
    for x in t.iter():
        for k, v in list(x.attrib.items()):
            if re.search('(/Users/|[a-z]:\\\\|file:///|/home/)', v, re.I):
                del x.attrib[k]
    return data(t)

def packed(obj):
    f = io.BytesIO()
    with ZipFile(f, 'w', ZIP_DEFLATED, compresslevel=8) as z:
        for k, v in sorted(obj.items()):
            if k.endswith(('.rels', '.xml')):
                v = sanitize(v)
            # Fix ZIP metadata to match the tested v1.0 release across builds.
            info = ZipInfo(k, date_time=(2026, 12, 25, 20, 47, 16))
            info.create_system = 3
            z.writestr(info, v, compress_type=ZIP_DEFLATED, compresslevel=8)
    return b64(f.getvalue())

def pres(z):
    d = {}
    todo = ['ppt/slideMasters/slideMaster1.xml']
    while todo:
        path = todo.pop()
        if path in d:
            continue
        d[path] = z.read(path)
        a, b = posixpath.split(path)
        rels = a + '/_rels/' + b + '.rels'
        if rels in z.namelist():
            current = tree(z.read(rels))
            for r in list(current):
                assert r.get('TargetMode') != 'External'
                todo.append(posixpath.normpath(posixpath.join(a, r.get('Target'))))
            d[rels] = data(current)
    return d

def word(z):
    d = {k: z.read(k) for k in ['word/media/image11.png', 'word/media/image12.png', 'word/header5.xml', 'word/footer5.xml']}
    doc = tree(z.read('word/document.xml'))
    body = doc.find('{*}body')
    split = [i for i, node in enumerate(body) if node.find('.//{*}sectPr') is not None][1]
    for e in list(body)[split + 1:]:
        rm(e)
    for e in list(body.iter()):
        if tag(e) in ['bookmarkStart', 'bookmarkEnd', 'proofErr', 'lastRenderedPageBreak', 'rStyle', 'headerReference', 'footerReference', 'sizeRelH', 'sizeRelV']:
            rm(e)
    for tr in body.findall('.//{*}trHeight'):
        if tr.get('{' + doc.nsmap['w'] + '}val') == '4963':
            tr.set('{' + doc.nsmap['w'] + '}val', '4490')
    # Anchor the cover image to the page so a title stays on its colored background.
    for anchor in body.findall('.//{*}anchor'):
        anchor.set('layoutInCell', '0')
        for mode, offset in [('positionH', '-43000'), ('positionV', '1810000')]:
            po = anchor.find('{*}' + mode)
            po.set('relativeFrom', 'page')
            po.find('{*}posOffset').text = offset
    logo = body.find('.//{*}inline').getparent().getparent().getparent()
    logo.find('{*}pPr/{*}spacing').set('{' + doc.nsmap['w'] + '}before', '500')
    d['word/document.xml'] = data(doc)
    styles = tree(z.read('word/styles.xml'))
    ns = '{' + doc.nsmap['w'] + '}'
    for st in list(styles):
        sid = st.get(ns + 'styleId')
        if sid == '5':
            rm(st)
            continue
        if sid == '50':
            sid = '5'
            st.set(ns + 'styleId', '5')
        if sid not in ['aff', 'aff0', 'aff2', 'TableText', 'Text-1', 'Block', 'a6', 'a7', '1', '2', '3', '4', '5', '6', '7', '8', '9']:
            rm(st)
            continue
        for e in list(st.iter()):
            if tag(e) in ('link', 'basedOn', 'next', 'rsid', 'numPr', 'aliases'):
                rm(e)
        rp = st.find(ns + 'rPr')
        if rp is not None and rp.find(ns + 'sz') is None:
            size = E.Element(ns + 'sz', {ns + 'val': '18' if sid in ['aff2', 'TableText', 'Text-1'] else '21'})
            cs = rp.find(ns + 'szCs')
            if cs is not None:
                rp.insert(rp.index(cs), size)
            else:
                rp.append(size)
    d['word/styles.xml'] = data(styles)
    for path in list(d):
        if path.endswith('.xml'):
            rt = tree(d[path])
            for el in rt.iter():
                for a in list(el.attrib):
                    if E.QName(a).localname.startswith(('rsid', 'paraId', 'textId', 'editId', 'anchorId', 'Ignorable')):
                        del el.attrib[a]
            E.cleanup_namespaces(rt)
            d[path] = data(rt)
    return d

def excel(z):
    d = {k: z.read(k) for k in ['xl/media/image1.png', 'xl/drawings/drawing1.xml', 'xl/styles.xml']}
    sh = tree(z.read('xl/worksheets/sheet1.xml'))
    ns = '{' + sh.nsmap[None] + '}'
    st = tree(z.read('xl/sharedStrings.xml'))
    strings = [''.join((x.text or '' for x in item.iter(ns + 't'))) for item in st]
    for c in sh.iter(ns + 'c'):
        if c.get('t') == 's':
            v = c.find(ns + 'v')
            s = strings[int(v.text)]
            rm(v)
            c.set('t', 'inlineStr')
            E.SubElement(E.SubElement(c, ns + 'is'), ns + 't').text = s
        if c.get('r') in ['H13', 'I13']:
            for x in list(c):
                rm(x)
            c.attrib.pop('t', None)
    for e in list(sh.find(ns + 'cols')):
        rm(e)
    cols = sh.find(ns + 'cols')
    for i, width in enumerate(['13.5', '16.5', '13', '13', '15', '17', '14', '14', '15'], 1):
        E.SubElement(cols, ns + 'col', min=str(i), max=str(i), width=width, customWidth='1', style='2')
    for row in sh.iter(ns + 'row'):
        n = int(row.get('r'))
        if n in range(7, 11) or n in range(13, 32):
            row.set('ht', '22' if n != 13 else '26')
            row.set('customHeight', '1')
    for el in sh.findall('.//{*}dataValidation'):
        if el.get('sqref') != 'F8':
            rm(el)
        else:
            el.find(ns + 'formula1').text = '"Draft,Revision,Official"'
    sh.find(ns + 'dataValidations').set('count', '1')
    for el in sh.findall('.//{*}sheetProtection'):
        rm(el)
    sh.find('.//{*}sheetView').set('showGridLines', '0')
    sh.find('.//{*}selection').attrib.update({'activeCell': 'A14', 'sqref': 'A14'})
    p = E.Element(ns + 'sheetPr')
    E.SubElement(p, ns + 'pageSetUpPr', fitToPage='1')
    sh.insert(0, p)
    m = sh.find(ns + 'pageMargins')
    m.attrib.update({'left': '0.28', 'right': '0.28', 'top': '0.45', 'bottom': '0.45'})
    sh.insert(sh.index(m), E.Element(ns + 'printOptions', horizontalCentered='1'))
    setup = sh.find(ns + 'pageSetup')
    setup.attrib.clear()
    setup.attrib.update({'paperSize': '9', 'orientation': 'portrait', 'fitToHeight': '1', 'fitToWidth': '1'})
    d['xl/worksheets/sheet1.xml'] = data(sh)
    return d


def build():
    """Return a complete UTF-8 HTML document without accessing a network."""
    def source(name):
        return (ROOT / 'src' / name).read_text(encoding='utf-8')

    page = source('page.html')
    for ext, extract in [('pptx', pres), ('docx', word), ('xlsx', excel)]:
        with ZipFile(ROOT / 'templates' / ('Micas.' + ext)) as archive:
            pack = extract(archive)
        if ext == 'docx':
            page = page.replace('@@logo@@', b64(pack['word/media/image11.png']))
        page = page.replace('@@' + ext + '@@', packed(pack))

    for kind in ('ppt', 'doc', 'xls'):
        preview = ROOT / 'assets' / f'preview-{kind}.png'
        page = page.replace('@@' + kind + '@@', b64(preview.read_bytes()))

    modules = ('base.js', 'excel.js', 'word.js', 'slides.js', 'ui.js')
    scripts = '\n'.join(source(name) for name in modules)
    page = page.replace('@@css@@', source('style.css')).replace('@@script@@', scripts)
    if '@@' in page:
        raise ValueError('An HTML placeholder was not resolved')
    return page.encode('utf-8')


if __name__ == '__main__':
    output = ROOT / 'dist' / 'MicasUI.html'
    payload = build()
    output.parent.mkdir(exist_ok=True)
    output.write_bytes(payload)
    print(f'Built {output.name} ({len(payload):,} bytes)')
