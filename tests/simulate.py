"""Imitate EndNote: import our XML (assign record numbers, a library ID), then export it."""
import sys
from xml.etree import ElementTree as ET

def endnote_export(import_path, out_path, first=100, dbid='testdbid0000000000000000000000000001', extra=None,
                   tweak=None):
    root = ET.parse(import_path).getroot()
    recs = list(root.iter('record'))
    out = ['<?xml version="1.0" encoding="UTF-8" ?><xml><records>']
    for i, r in enumerate(recs):
        n = first + i
        if tweak:
            tweak(i, r)
        body = ''.join(ET.tostring(ch, encoding='unicode') for ch in r if ch.tag not in ('source-app',))
        # EndNote's export starts with these elements
        head = ('<database name="My EndNote Library.enl" path="C:\\Users\\x\\My EndNote Library.enl">My EndNote Library.enl</database>'
                '<source-app name="EndNote" version="22.2">EndNote</source-app><rec-number>%d</rec-number>'
                '<foreign-keys><key app="EN" db-id="%s">%d</key></foreign-keys>' % (n, dbid, n))
        out.append('<record>' + head + body + '</record>')
    for e in extra or []:
        out.append(e)
    out.append('</records></xml>')
    open(out_path, 'w', encoding='utf-8').write(''.join(out))

if __name__ == '__main__':
    endnote_export(sys.argv[1], sys.argv[2])
