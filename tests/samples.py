"""The documents that run_convert.py and run_same.py convert, one with the citations of each manager, and norm(),
which reads a written file without what differs between any two runs."""
import os
import re
import sys
import zipfile
from xml.etree import ElementTree as ET
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _paths import WORK
from harness import make_docx, zfield, en_record, en_field, mc_field, citavi_field


def make(folder):
    """z.docx: Zotero, e.docx: EndNote, m.docx: Mendeley Cite, c.docx: Citavi."""
    ART = {'type': 'article-journal', 'title': 'Paper clips in <i>Example</i> drawers', 'author': [
        {'family': 'Rivera', 'given': 'Ana'}, {'family': 'van den Burg', 'given': 'Jan'}], 'container-title':
        'Journal of Test Studies', 'volume': '5', 'page': '10-20', 'issued': {'date-parts': [[2021]]},
        'DOI': '10.99999/zh.1'}
    BOOK = {'type': 'book', 'title': 'A short guide to paper sizes', 'author': [{'family': 'Lindqvist', 'given': 'Eva'}],
            'publisher': 'Test Press', 'publisher-place': 'Sampleton', 'edition': '2', 'issued': {'date-parts': [[2019]]}}
    WEB = {'type': 'webpage', 'title': 'Test sticker catalogue', 'author': [{'literal': 'Test Stationers'}],
           'URL': 'https://example.org/zh/stickers', 'issued': {'date-parts': [[2024]]},
           'accessed': {'date-parts': [[2026, 12, 1]]}}
    make_docx(os.path.join(folder, 'z.docx'), [
        zfield([(1, dict(ART), {'locator': '12', 'label': 'page', 'prefix': 'see'})], display='(see Rivera, 2021, p. 12)'),
        zfield([(2, dict(BOOK), None), (3, dict(WEB), {'suppress-author': True})], display='(Lindqvist, 2019; 2024)')])
    recs = [en_record(11, 'Journal Article', 'Paper clips in old drawers', ['Rivera, Ana'], '2021', 'Journal of Test Studies',
                      '10.99999/zh.1', volume='5', pages='10-20'),
            en_record(12, 'Book', 'A short guide to paper sizes', ['Lindqvist, Eva'], '2019')]
    els = [ET.fromstring(x) for x in recs]
    make_docx(os.path.join(folder, 'e.docx'), [en_field([els[0]], '(Rivera, 2021)'), en_field([els[1]], '(Lindqvist, 2019)')])
    make_docx(os.path.join(folder, 'm.docx'), [mc_field('a1', [('m1', dict(ART)), ('m2', dict(BOOK))],
                                                     '(Rivera & van den Burg, 2021; Lindqvist, 2019)')])
    CIT = {'$id': 'r1', '$type': 'SwissAcademic.Citavi.Reference, SwissAcademic.Citavi', 'Id': 'ref-1',
           'ReferenceType': 'Book', 'Title': 'A short guide to paper sizes', 'Year': '2019', 'Edition': '2',
           'Authors': [{'$id': 'p1', '$type': 'SwissAcademic.Citavi.Person, SwissAcademic.Citavi', 'LastName': 'Lindqvist',
                        'FirstName': 'Eva'}], 'Keywords': [{'$id': 'k1', 'Name': 'paper'}]}
    make_docx(os.path.join(folder, 'c.docx'), [citavi_field(1, [CIT], '(Lindqvist, 2019)')])


def norm(path):
    """A written file, without what differs between any two runs (ids, times)."""
    def text(s):
        s = re.sub(r'[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}', 'UUID', s)
        s = re.sub(r'(&quot;|")citationID(&quot;|")\s*:\s*(&quot;|")[A-Za-z0-9]+', 'citationID', s)
        s = re.sub(r'w:id w:val="-?\d+"|w:rsid\w*="[0-9A-F]+"', '', s)
        s = re.sub(r'MENDELEY_CITATION_v3_[A-Za-z0-9+/=]+', 'MCV3', s)
        return re.sub(r'\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d+)?Z?|(LAST_MODIFIED" value=")\d+', 'T', s)
    if path.endswith('.docx'):
        with zipfile.ZipFile(path) as z:
            return {n: text(z.read(n).decode('utf-8', 'replace')) for n in sorted(z.namelist())}
    with open(path, encoding='utf-8', errors='replace') as f:
        s = f.read()
    if path.endswith('.js'):                   # the tag script: its comment and its message are in Chinese
        s = re.sub(r'/\*.*?\*/|return .*?;\s*$', '', s, flags=re.S)
    return text(s)
