"""Build small Zotero .docx files and EndNote XML exports for the tests."""
import json, os, zipfile, html

HERE = os.path.dirname(os.path.abspath(__file__))
CT = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      '<Default Extension="xml" ContentType="application/xml"/>'
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      '</Types>')
RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '</Relationships>')
NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"')


def zfield(items, instr_prefix='ADDIN ZOTERO_ITEM CSL_CITATION ', trailer='', display='[1]'):
    """items: list of (id, itemData, extra-dict)."""
    j = {'citationID': 'abc', 'properties': {'formattedCitation': display, 'plainCitation': display, 'noteIndex': 0},
         'citationItems': [dict({'id': i, 'uris': [d.pop('_uri')] if '_uri' in d else [], 'itemData': d}, **(e or {}))
                           for i, d, e in items],
         'schema': 'https://github.com/citation-style-language/schema/raw/master/csl-citation.json'}
    instr = instr_prefix + json.dumps(j, ensure_ascii=False) + trailer
    return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:instrText xml:space="preserve">%s</w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>%s</w:t></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>') % (html.escape(instr, quote=False), display)


def make_docx(path, body_runs_per_para, extra_body=''):
    paras = ''.join('<w:p><w:r><w:t xml:space="preserve">Text </w:t></w:r>%s</w:p>' % r for r in body_runs_per_para)
    doc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document %s><w:body>%s%s'
           '<w:sectPr/></w:body></w:document>') % (NS, paras, extra_body)
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', CT)
        z.writestr('_rels/.rels', RELS)
        z.writestr('word/document.xml', doc)


def en_record(rec, typ, title, authors=(), year='', journal='', doi='', urls=(), volume='', pages='',
              italic=None, editors=(), number=''):
    t = html.escape
    ttl = '<style face="normal" font="default" size="100%%">%s</style>' % t(title)
    if italic:
        ttl = ''.join('<style face="%s" font="default" size="100%%">%s</style>' % (f, t(s)) for f, s in italic)
    a = ''.join('<author><style face="normal" font="default" size="100%%">%s</style></author>' % t(x) for x in authors)
    e = ''.join('<author><style face="normal" font="default" size="100%%">%s</style></author>' % t(x) for x in editors)
    return ('<record><database name="My.enl" path="My.enl">My.enl</database>'
            '<source-app name="EndNote" version="22.2">EndNote</source-app><rec-number>%s</rec-number>'
            '<foreign-keys><key app="EN" db-id="abc123">%s</key></foreign-keys>'
            '<ref-type name="%s">17</ref-type><contributors><authors>%s</authors>%s</contributors>'
            '<titles><title>%s</title><secondary-title>%s</secondary-title></titles>'
            '<pages>%s</pages><volume>%s</volume><number>%s</number><dates><year>%s</year></dates>'
            '<electronic-resource-num>%s</electronic-resource-num>'
            '<urls><related-urls>%s</related-urls></urls></record>') % (
        rec, rec, typ, a, ('<secondary-authors>%s</secondary-authors>' % e) if e else '', ttl, t(journal),
        t(pages), t(volume), t(number), t(year), t(doi), ''.join('<url>%s</url>' % t(u) for u in urls))


def make_xml(path, records):
    with open(path, 'w', encoding='utf-8') as f:
        f.write('<?xml version="1.0" encoding="UTF-8" ?><xml><records>%s</records></xml>' % ''.join(records))


def mc_field(cid, items, shown):
    """A Mendeley Cite citation: a content control tagged MENDELEY_CITATION_v3_ + base64 JSON; items: (id, CSL)."""
    import base64
    obj = {'citationID': 'MENDELEY_CITATION_%s' % cid, 'properties': {'noteIndex': 0}, 'isEdited': False,
           'manualOverride': {'isManuallyOverridden': False, 'citeprocText': html.escape(shown, quote=False),
                              'manualOverrideText': ''},
           'citationItems': [{'id': i, 'itemData': dict(d, id=i), 'isTemporary': False} for i, d in items]}
    tag = 'MENDELEY_CITATION_v3_' + base64.b64encode(json.dumps(obj, separators=(',', ':')).encode()).decode()
    return ('<w:sdt><w:sdtPr><w:tag w:val="%s"/><w:id w:val="%d"/></w:sdtPr><w:sdtContent><w:r>'
            '<w:t xml:space="preserve">%s</w:t></w:r></w:sdtContent></w:sdt>') % (tag, 7000 + sum(map(ord, str(cid))) % 1000,
                                                                                html.escape(shown, quote=False))


def en_field(records, display):
    """An EndNote citation (ADDIN EN.CITE) of these EndNote XML records (ElementTree elements)."""
    from xml.etree import ElementTree as ET
    cites = []
    for rec in records:
        first = (rec.findtext('contributors/authors/author/style') or rec.findtext('contributors/authors/author')
                 or '').split(',')[0]
        year = rec.findtext('dates/year/style') or rec.findtext('dates/year') or ''
        cites.append('<Cite><Author>%s</Author><Year>%s</Year><RecNum>%s</RecNum><DisplayText>%s</DisplayText>%s'
                     '</Cite>' % (html.escape(first), html.escape(year), rec.findtext('rec-number'), display,
                                  ET.tostring(rec, encoding='unicode')))
    xml = '<EndNote>%s</EndNote>' % ''.join(cites)
    return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE %s'
            '</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>%s</w:t></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>') % (html.escape(xml, quote=False), display)


def citavi_field(n, refs, shown):
    """A Citavi citation as Citavi's Word add-in writes it: a content control around an ADDIN CitaviPlaceholder
    field whose code holds the placeholder (JSON, base64); refs: Citavi Reference objects (dicts)."""
    import base64
    entries = [{'$id': 'en%d_%d' % (n, k), '$type': 'SwissAcademic.Citavi.Citations.WordPlaceholderEntry, '
                'SwissAcademic.Citavi', 'Id': 'entry-%d-%d' % (n, k), 'ReferenceId': r.get('Id', ''), 'Reference': r,
                'RangeLength': 10, 'UseNumberingTypeOfParentDocument': False} for k, r in enumerate(refs)]
    tag = 'CitaviPlaceholder#%08d-aaaa-bbbb-cccc-dddddddddddd' % n
    obj = {'$id': 'ph%d' % n, '$type': 'SwissAcademic.Citavi.Citations.WordPlaceholder, SwissAcademic.Citavi',
           'Entries': entries, 'Tag': tag, 'Text': shown, 'WAIVersion': '6.14.0.0'}
    b64 = base64.b64encode(json.dumps(obj, ensure_ascii=False).encode('utf-8')).decode('ascii')
    return ('<w:sdt><w:sdtPr><w:alias w:val="To edit, see citavi.com/edit"/><w:tag w:val="%s"/><w:id w:val="%d"/>'
            '</w:sdtPr><w:sdtContent><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText '
            'xml:space="preserve">ADDIN CitaviPlaceholder{%s}</w:instrText></w:r><w:r><w:fldChar '
            'w:fldCharType="separate"/></w:r><w:r><w:t xml:space="preserve">%s</w:t></w:r><w:r><w:fldChar '
            'w:fldCharType="end"/></w:r></w:sdtContent></w:sdt>') % (tag, 100 + n, b64, html.escape(shown, quote=False))
