#!/usr/bin/python3
# -*- coding: utf-8 -*-
# SPDX-License-Identifier: MIT  (see LICENSE)
# 由 tools/zh/make_zh.py 生成，请不要直接修改本文件。
"""Citeranto - 在文献管理软件之间转换 Word（.docx）文件中的引文。

MIT 许可证（见 LICENSE）。用 AI 编程助手 Claude（Anthropic）编写。只使用 Python 3.8+ 的标准库。

用法（Windows 上用 py，macOS 和 Linux 上用 python3）：
  py citeranto_zh.py                                             打开窗口
  py citeranto_zh.py to-endnote  Draft.docx [EndNote导出.xml]    转成 EndNote
  py citeranto_zh.py to-zotero   Draft.docx                      转成 Zotero
  py citeranto_zh.py to-mendeley Draft.docx [Mendeley引文.docx]  转成 Mendeley
  py citeranto_zh.py to-word     Draft.docx                      转成 Word 自带引文
  py citeranto_zh.py compare     Draft.docx Draft_EndNote.docx   比较两个 Word 文件的参考文献表
  py citeranto_zh.py inspect     Draft.docx                      列出 Word 文件中的文献

原文件不会被改动。全部命令和选项见 COMMANDS.zh-CN.txt。
"""

import argparse
import base64
import datetime
import glob
import hashlib
import html
import io
import json
import locale
import os
import random
import re
import shlex
import string
import sys
import shutil
import sqlite3
import tempfile
import unicodedata
import urllib.parse
import uuid
import zipfile
from xml.etree import ElementTree as ET

VERSION = '0.17.4'
TOOL = 'citeranto'                                    # in commands, file names and markers
NAME = 'Citeranto'                                    # in sentences and titles
MARKER_RE = re.compile(r'\[[a-z]+:([0-9a-f]{12})\]')    # also of an import made under an earlier name


# ============================================================================ output

class Stop(Exception):
    """A problem the user has to fix. The message is shown as is."""

    def __init__(self, msg, code=1):
        Exception.__init__(self, msg)
        self.code = code


class Log:
    def __init__(self):
        self.lines = []

    def __call__(self, msg=''):
        print(msg)
        self.lines.append(msg)


log = Log()
AFTER_RUN = {}       # what the window says after a run: set by the commands, read by gui()


def plural(n, word, many=None):
    return '%d %s' % (n, word if n == 1 else (many or word + 's'))


def short(s, n=70):
    s = clean(s)
    return s if len(s) <= n else s[:n - 1] + '…'


# ============================================================================ text helpers

_WS = re.compile(r'\s+')
RICH_TAG = re.compile(r'</?(?:i|b|em|strong|sup|sub|sc|span)(?:\s[^<>]*)?/?>', re.I)
_NONWORD = re.compile(r'[\W_]+')


def clean(s):
    if s is None:
        return ''
    if not isinstance(s, str):
        s = str(s)
    return _WS.sub(' ', s).strip()


def plain(s):
    """CSL rich text -> plain text."""
    if not isinstance(s, str):
        return clean(s)
    return clean(html.unescape(RICH_TAG.sub('', s)))


def fold(s):
    """Case-fold and drop accents from Latin, Greek and Cyrillic letters only."""
    out, base = [], ''
    for ch in unicodedata.normalize('NFKD', s):
        if unicodedata.combining(ch):
            if base and ord(base) < 0x0530:
                continue
        else:
            base = ch
        out.append(ch)
    return unicodedata.normalize('NFC', ''.join(out)).casefold()


def norm_title(s):
    """Words only, any script, for comparing titles."""
    return _NONWORD.sub(' ', fold(plain(s))).strip()


def letters(s):
    return _NONWORD.sub('', fold(plain(s)))


_DOI_STRICT = re.compile(r'10\.\d{4,9}(?:\.\d+)*/[^\s"]+', re.I)
_DOI_LOOSE = re.compile(r'10\.[^\s/]+/[^\s"]+', re.I)      # SICI DOIs contain < and >


def norm_doi(s, loose=True, keep_case=False):
    if not s:
        return ''
    s = html.unescape(str(s))
    if re.search(r'%(?:2f|3c|3e|3b)', s, re.I):
        s = urllib.parse.unquote(s)
    m = (_DOI_LOOSE if loose else _DOI_STRICT).search(s)
    if not m:
        return ''
    d = m.group(0)
    while d and d[-1] in '.,;:':
        d = d[:-1]
    for o, c in ('()', '[]', '<>'):
        while d.endswith(c) and d.count(c) > d.count(o):
            d = d[:-1]
    d = re.sub(r'</?[a-z][^<>]*>$', '', d, flags=re.I)     # an HTML tag stuck to the end
    return d if keep_case else d.lower()


def titles_compatible(a, b):
    """Normalized titles that may name the same work (one with a subtitle, small edits)."""
    if not a or not b or a == b or a.startswith(b + ' ') or b.startswith(a + ' '):
        return True
    ta, tb = set(a.split()), set(b.split())
    return len(ta & tb) >= 0.8 * len(ta | tb)


def norm_url(s):
    s = clean(s)
    if not s:
        return ''
    s = re.sub(r'^https?://', '', s.replace(' ', '%20'), flags=re.I)
    s = re.sub(r'^www\.', '', s, flags=re.I)
    return s.rstrip('/').lower()


def doi_from_url(u):
    if u and re.search(r'(^|//)(dx\.)?doi\.org/', u, re.I):
        return norm_doi(u, loose=False)
    return ''


_DASHES = dict.fromkeys(map(ord, '\u2010\u2011\u2012\u2013\u2014\u2015\u2212'), '-')


def norm_pages(s):
    return re.sub(r'\s+', '', clean(s).translate(_DASHES))


def std_numbers(s):
    """ISBN/ISSN-like tokens."""
    return {re.sub(r'[^0-9X]', '', t.upper()) for t in re.findall(r'[0-9Xx][0-9Xx\- ]{6,}[0-9Xx]', clean(s))}


def ordinal(n):
    n = int(n)
    if 10 <= n % 100 <= 20:
        return '%dth' % n
    return '%d%s' % (n, {1: 'st', 2: 'nd', 3: 'rd'}.get(n % 10, 'th'))


def norm_edition(s):
    s = clean(s).lower()
    m = re.match(r'^(\d+)', s)
    if m:
        return m.group(1)
    words = {'first': 1, 'second': 2, 'third': 3, 'fourth': 4, 'fifth': 5, 'sixth': 6,
             'seventh': 7, 'eighth': 8, 'ninth': 9, 'tenth': 10}
    for w, n in words.items():
        if s.startswith(w):
            return str(n)
    return norm_title(s)


_BAD_XML_CHARS = re.compile('[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff\ud800-\udfff]')


def xesc(s):
    """Escape for XML text; characters XML cannot hold (vertical tab, form feed ...) become spaces."""
    s = _BAD_XML_CHARS.sub(' ', s)
    return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


def xattr(s):
    return xesc(s).replace('"', '&quot;')


def to_int(x):
    if isinstance(x, bool):
        return None
    if isinstance(x, int):
        return x
    m = re.match(r'^\s*(-?\d+)', str(x)) if x is not None else None
    return int(m.group(1)) if m else None


def key12(s):
    return hashlib.sha1(s.encode('utf-8')).hexdigest()[:12]


# ============================================================================ CSL data

NAME_PARTS = ('family', 'given', 'non-dropping-particle', 'dropping-particle', 'suffix', 'literal')


def name_parts(a):
    if isinstance(a, str):
        return {'literal': clean(a)} if clean(a) else {}
    if not isinstance(a, dict):
        return {}
    return {k: clean(a.get(k)) for k in NAME_PARTS if clean(a.get(k))}


def csl_names(d, role):
    v = d.get(role) or []
    if isinstance(v, dict):
        v = [v]
    if not isinstance(v, list):
        return []
    return [p for p in (name_parts(a) for a in v) if p]


def corporate(name):
    """EndNote's form of a name that must be printed as it is."""
    name = clean(name).rstrip(',').strip()
    if ',' in name:
        i = name.index(',')
        return name[:i] + ',,' + name[i + 1:]
    return name + ','


def en_name(p):
    """CSL name -> EndNote author string."""
    if p.get('literal'):
        return corporate(p['literal'])
    fam = ' '.join(x for x in (p.get('non-dropping-particle'), p.get('family')) if x)
    giv = ' '.join(x for x in (p.get('given'), p.get('dropping-particle')) if x)
    if not fam:
        return corporate(giv) if giv else ''
    if not giv:
        return corporate(fam)
    s = fam + ', ' + giv
    if p.get('suffix'):
        s += ', ' + p['suffix']
    return s


def parse_en_name(s):
    """EndNote author string -> CSL name."""
    s = clean(s)
    if not s:
        return None
    if ',,' in s:
        return {'literal': s.replace(',,', ',', 1).rstrip(',').strip()}
    if s.endswith(','):
        return {'literal': s.rstrip(',').strip()}
    if ',' in s:
        parts = [x.strip() for x in s.split(',')]
        n = {'family': parts[0]}
        if len(parts) > 1 and parts[1]:
            n['given'] = parts[1]
        if len(parts) > 2 and parts[2]:
            n['suffix'] = ', '.join(x for x in parts[2:] if x)
        return n
    w = s.split()
    if len(w) == 1:
        return {'family': s}
    return {'family': w[-1], 'given': ' '.join(w[:-1])}


def display_name(p):
    if p.get('literal'):
        return p['literal']
    fam = ' '.join(x for x in (p.get('non-dropping-particle'), p.get('family')) if x)
    return fam + (', ' + p['given'] if p.get('given') else '')


def csl_date(v):
    """-> (year, month, day, literal)."""
    if not v:
        return (None, None, None, '')
    if isinstance(v, (str, int)):
        v = {'raw': str(v)}
    if not isinstance(v, dict):
        return (None, None, None, '')
    dp = v.get('date-parts')
    if isinstance(dp, list) and dp and isinstance(dp[0], list) and dp[0]:
        p = dp[0]
        y = to_int(p[0])
        if y is not None:
            m = to_int(p[1]) if len(p) > 1 else None
            d = to_int(p[2]) if len(p) > 2 else None
            if m is not None and not 1 <= m <= 12:
                m, d = None, None
            if d is not None and not 1 <= d <= 31:
                d = None
            return (y, m, d, '')
    raw = clean(v.get('raw') or v.get('literal') or '')
    if raw:
        m = re.search(r'(\d{4})(?:[-/](\d{1,2}))?(?:[-/](\d{1,2}))?', raw)
        if m:
            mo = to_int(m.group(2)) if m.group(2) else None
            da = to_int(m.group(3)) if m.group(3) else None
            return (int(m.group(1)), mo if mo and 1 <= mo <= 12 else None, da if da and 1 <= da <= 31 else None, '')
        return (None, None, None, raw)
    return (None, None, None, '')


MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August',
          'September', 'October', 'November', 'December']


def iso_date(y, m, d):
    if y is None:
        return ''
    s = '%04d' % y
    if m:
        s += '-%02d' % m
        if d:
            s += '-%02d' % d
    return s


def parse_en_date(year, date):
    """EndNote year + date text -> CSL date dict."""
    y = None
    m = re.search(r'\d{4}', year or '') or re.search(r'\d{4}', date or '')
    if m:
        y = int(m.group(0))
    mo = da = None
    t = clean(date)
    iso = re.search(r'(\d{4})-(\d{1,2})(?:-(\d{1,2}))?', t)
    if iso:
        mo = int(iso.group(2))
        da = int(iso.group(3)) if iso.group(3) else None
    else:
        for i, name in enumerate(MONTHS):
            mm = re.search(r'\b' + name[:3] + r'[a-z]*\.?(?:\s+(\d{1,2})\b)?', t, re.I)
            if mm:
                mo = i + 1
                if mm.group(1):
                    da = int(mm.group(1))
                else:
                    dm = re.search(r'\b(\d{1,2})\s+' + name[:3], t, re.I)
                    if dm:
                        da = int(dm.group(1))
                break
        if mo is None:
            num = re.match(r'^(\d{1,2})/(\d{1,2})(?:/\d{2,4})?$', t)
            if num:
                mo, da = int(num.group(1)), int(num.group(2))
    if mo is not None and not 1 <= mo <= 12:
        mo = da = None
    if da is not None and not 1 <= da <= 31:
        da = None
    if y is None:
        lit = clean(year or date)
        return {'literal': lit} if lit else None
    return {'date-parts': [[x for x in (y, mo, da) if x is not None]]}


FACE_ORDER = ('bold', 'italic', 'underline', 'superscript', 'subscript')
_TAG_FACE = {'i': 'italic', 'em': 'italic', 'b': 'bold', 'strong': 'bold', 'sup': 'superscript', 'sub': 'subscript'}


def merge_runs(runs):
    out = []
    for faces, text in runs:
        if not text:
            continue
        if out and out[-1][0] == faces:
            out[-1] = (faces, out[-1][1] + text)
        else:
            out.append((faces, text))
    return out


def csl_runs(s):
    """CSL rich text -> [(frozenset of faces, text)]."""
    if not isinstance(s, str) or not s:
        return []
    stack, runs = [], []
    for tok in re.split('(' + RICH_TAG.pattern + ')', s, flags=re.I):
        if not tok:
            continue
        if RICH_TAG.fullmatch(tok):
            t = tok.lower()
            if t.startswith('</'):
                if stack:
                    stack.pop()
                continue
            if t.endswith('/>'):
                continue
            name = re.match(r'<\s*(\w+)', t).group(1)
            face = _TAG_FACE.get(name)
            if name == 'span' and 'underline' in t:
                face = 'underline'
            stack.append(face)
            continue
        runs.append((frozenset(f for f in stack if f), html.unescape(tok)))
    return merge_runs(runs)


def runs_to_csl(runs):
    """[(faces, text)] -> CSL rich text."""
    tags = {'bold': 'b', 'italic': 'i', 'superscript': 'sup', 'subscript': 'sub'}
    out = []
    for faces, text in runs:
        opened = [tags[f] for f in FACE_ORDER if f in faces and f in tags]
        if 'underline' in faces:
            out.append('<span style="text-decoration:underline;">')
        out.extend('<%s>' % t for t in opened)
        out.append(text)
        out.extend('</%s>' % t for t in reversed(opened))
        if 'underline' in faces:
            out.append('</span>')
    return ''.join(out)


def styled_parts(runs):
    """The formatted parts of a title, for comparison."""
    out = []
    for faces, text in merge_runs([(f, t) for f, t in runs]):
        t = norm_title(text)
        if faces and t:
            out.append((' '.join(f for f in FACE_ORDER if f in faces), t))
    return out


# ============================================================================ EndNote types and fields

EN_TYPE_NUM = {
    'Artwork': 2, 'Audiovisual Material': 3, 'Bill': 4, 'Book Section': 5, 'Book': 6, 'Case': 7,
    'Catalog': 8, 'Computer Program': 9, 'Conference Proceedings': 10, 'Web Page': 12, 'Generic': 13,
    'Hearing': 14, 'Journal Article': 17, 'Magazine Article': 19, 'Map': 20, 'Film or Broadcast': 21,
    'Newspaper Article': 23, 'Pamphlet': 24, 'Patent': 25, 'Personal Communication': 26, 'Report': 27,
    'Edited Book': 28, 'Statute': 31, 'Thesis': 32, 'Unpublished Work': 34, 'Manuscript': 36,
    'Figure': 37, 'Chart or Table': 38, 'Equation': 39, 'Electronic Article': 43, 'Electronic Book': 44,
    'Online Database': 45, 'Government Document': 46, 'Conference Paper': 47, 'Online Multimedia': 48,
    'Classical Work': 49, 'Legal Rule or Regulation': 50, 'Ancient Text': 51, 'Dictionary': 52,
    'Encyclopedia': 53, 'Grant': 54, 'Aggregated Database': 55, 'Blog': 56, 'Serial': 57,
    'Standard': 58, 'Dataset': 59, 'Electronic Book Section': 60, 'Music': 61}
# Types of newer EndNote versions. Citeranto reads them; it does not write them (their numbers vary).
EN_TYPES = set(EN_TYPE_NUM) | {'Discussion Forum', 'Interview', 'Multimedia Application', 'Podcast',
                               'Press Release', 'Social Media', 'Television Episode', 'Unused 1', 'Unused 2',
                               'Unused 3'}

CSL_TO_EN = {
    'article-journal': 'Journal Article', 'article-magazine': 'Magazine Article',
    'article-newspaper': 'Newspaper Article', 'article': 'Journal Article', 'review': 'Journal Article',
    'review-book': 'Journal Article', 'book': 'Book', 'chapter': 'Book Section',
    'paper-conference': 'Conference Proceedings', 'speech': 'Conference Paper', 'thesis': 'Thesis',
    'report': 'Report', 'webpage': 'Web Page', 'post-weblog': 'Blog', 'post': 'Web Page',
    'dataset': 'Dataset', 'software': 'Computer Program', 'patent': 'Patent', 'map': 'Map',
    'manuscript': 'Manuscript', 'standard': 'Standard', 'entry-encyclopedia': 'Encyclopedia',
    'entry-dictionary': 'Dictionary', 'entry': 'Encyclopedia',
    'personal_communication': 'Personal Communication', 'interview': 'Personal Communication',
    'motion_picture': 'Film or Broadcast', 'broadcast': 'Film or Broadcast', 'song': 'Music',
    'musical_score': 'Music', 'graphic': 'Artwork', 'figure': 'Figure', 'legal_case': 'Case',
    'legislation': 'Statute', 'bill': 'Bill', 'hearing': 'Hearing',
    'regulation': 'Legal Rule or Regulation', 'pamphlet': 'Pamphlet', 'classic': 'Classical Work',
    'periodical': 'Serial', 'document': 'Generic'}

# Other EndNote types that are an acceptable home for a CSL type.
EN_ALSO_OK = {
    'article': {'Electronic Article', 'Generic', 'Manuscript', 'Unpublished Work'},
    'article-journal': {'Electronic Article'}, 'book': {'Edited Book', 'Electronic Book'},
    'chapter': {'Electronic Book Section'},
    'paper-conference': {'Conference Paper', 'Conference Proceedings'},
    'speech': {'Conference Proceedings'}, 'interview': {'Personal Communication', 'Interview'},
    'webpage': {'Blog', 'Online Multimedia', 'Online Database'}, 'post-weblog': {'Web Page'},
    'post': {'Blog', 'Discussion Forum', 'Social Media'},
    'broadcast': {'Audiovisual Material', 'Podcast', 'Television Episode'},
    'motion_picture': {'Audiovisual Material'}, 'graphic': {'Figure', 'Chart or Table'},
    'report': {'Government Document', 'Grant', 'Press Release'}, 'dataset': {'Aggregated Database', 'Online Database'},
    'entry-encyclopedia': {'Dictionary', 'Book Section'}, 'entry-dictionary': {'Encyclopedia', 'Book Section'},
    'manuscript': {'Unpublished Work'}, 'software': {'Multimedia Application'},
    'legislation': {'Legal Rule or Regulation'}, 'regulation': {'Statute', 'Report'},
    'document': EN_TYPES}

EN_TO_CSL = {
    'Journal Article': 'article-journal', 'Electronic Article': 'article-journal',
    'Magazine Article': 'article-magazine', 'Newspaper Article': 'article-newspaper',
    'Book': 'book', 'Edited Book': 'book', 'Electronic Book': 'book', 'Classical Work': 'book',
    'Ancient Text': 'book', 'Catalog': 'book', 'Serial': 'book', 'Book Section': 'chapter',
    'Electronic Book Section': 'chapter', 'Conference Proceedings': 'paper-conference',
    'Conference Paper': 'paper-conference', 'Thesis': 'thesis', 'Report': 'report',
    'Government Document': 'report', 'Grant': 'report', 'Press Release': 'report',
    'Legal Rule or Regulation': 'legislation', 'Web Page': 'webpage', 'Online Multimedia': 'webpage',
    'Blog': 'post-weblog', 'Discussion Forum': 'post', 'Social Media': 'post', 'Dataset': 'dataset',
    'Online Database': 'dataset', 'Aggregated Database': 'dataset', 'Computer Program': 'software',
    'Multimedia Application': 'software', 'Patent': 'patent', 'Map': 'map', 'Manuscript': 'manuscript',
    'Unpublished Work': 'manuscript', 'Pamphlet': 'manuscript', 'Standard': 'standard',
    'Encyclopedia': 'entry-encyclopedia', 'Dictionary': 'entry-dictionary',
    'Personal Communication': 'personal_communication', 'Interview': 'interview',
    'Film or Broadcast': 'motion_picture', 'Audiovisual Material': 'motion_picture', 'Podcast': 'broadcast',
    'Television Episode': 'broadcast', 'Music': 'song', 'Artwork': 'graphic', 'Figure': 'graphic',
    'Chart or Table': 'graphic', 'Equation': 'graphic', 'Case': 'legal_case', 'Statute': 'legislation',
    'Bill': 'bill', 'Hearing': 'hearing', 'Generic': 'document'}

EN_ORDER = ['database', 'source-app', 'rec-number', 'foreign-keys', 'ref-type', 'contributors',
            'titles', 'periodical', 'alt-periodical', 'pages', 'volume', 'number', 'issue',
            'secondary-volume', 'num-vols', 'edition', 'section', 'reprint-edition', 'keywords', 'dates',
            'pub-location', 'publisher', 'orig-pub', 'isbn', 'accession-num', 'call-num',
            'electronic-resource-num', 'abstract', 'label', 'notes', 'research-notes', 'work-type',
            'reviewed-item', 'remote-database-name', 'remote-database-provider', 'language', 'urls',
            'access-date', 'modified-date', 'custom1', 'custom2', 'custom3', 'custom4', 'custom5', 'custom6',
            'custom7']
EN_SIMPLE = ['pages', 'volume', 'number', 'issue', 'secondary-volume', 'num-vols', 'edition',
             'section', 'reprint-edition', 'pub-location', 'publisher', 'orig-pub', 'isbn', 'accession-num',
             'call-num', 'electronic-resource-num', 'abstract', 'label', 'notes', 'work-type', 'reviewed-item',
             'remote-database-name', 'remote-database-provider', 'language', 'access-date', 'modified-date',
             'custom1', 'custom2', 'custom3', 'custom4', 'custom5', 'custom6', 'custom7']
EN_TITLES = ['title', 'secondary-title', 'tertiary-title', 'alt-title', 'short-title', 'translated-title']
EN_ROLES = ['authors', 'secondary-authors', 'tertiary-authors', 'subsidiary-authors', 'translated-authors']

ROLE_LABEL = {'authors': ('author', 'authors'), 'secondary-authors': ('secondary author (editor)',
                                                                     'secondary authors (editors)'),
              'tertiary-authors': ('tertiary author (series editor or editor)',
                                   'tertiary authors (series editors or editors)'),
              'subsidiary-authors': ('translator', 'translators'),
              'translated-authors': ('translated author', 'translated authors')}

# EndNote's own names for its generic fields (Generic reference type)
EN_FIELD_NAME = {
    'authors': 'Author', 'secondary-authors': 'Secondary Author', 'tertiary-authors': 'Tertiary Author',
    'subsidiary-authors': 'Subsidiary Author', 'translated-authors': 'Translated Author',
    'secondary-title': 'Secondary Title', 'tertiary-title': 'Tertiary Title', 'alt-title': 'Alternate Title',
    'short-title': 'Short Title', 'translated-title': 'Translated Title', 'pub-location': 'Place Published',
    'publisher': 'Publisher', 'volume': 'Volume', 'num-vols': 'Number of Volumes', 'number': 'Number',
    'issue': 'Issue', 'pages': 'Pages', 'section': 'Section', 'edition': 'Edition', 'date': 'Date',
    'work-type': 'Type of Work', 'isbn': 'ISBN/ISSN', 'orig-pub': 'Original Publication',
    'reprint-edition': 'Reprint Edition', 'reviewed-item': 'Reviewed Item', 'accession-num': 'Accession Number',
    'call-num': 'Call Number', 'label': 'Label', 'access-date': 'Access Date', 'secondary-volume': 'Secondary Volume',
    'electronic-resource-num': 'DOI', 'remote-database-name': 'Name of Database',
    'remote-database-provider': 'Database Provider',
    'custom1': 'Custom 1', 'custom2': 'Custom 2', 'custom3': 'Custom 3', 'custom4': 'Custom 4',
    'custom5': 'Custom 5', 'custom6': 'Custom 6', 'custom7': 'Custom 7', 'type': 'Reference Type'}
EN_FIELD_BY_NAME = {n.lower(): f for f, n in EN_FIELD_NAME.items()}

# ---------------------------------------------------------------- where each CSL variable goes in EndNote
#
# For every EndNote reference type: EndNote field -> the CSL variable(s) it holds, in the order tried.
# None: the reference type has no such field (EndNote's own reference type tables), so the value is kept
# in Research Notes instead (to-endnote) or in Zotero's Extra field (to-zotero), and restored on the way
# back. A CSL variable is used once; a later field that names it again only takes it if it is still free.
#   name:X  CSL name variable X     org:X  CSL text variable X written as a group name
#   year:X  the year of date X      acc-year / acc-md  year / "Month Day" of the access date
N = None
EN_SPEC_GENERIC = [
    ('authors', 'name:author'), ('secondary-authors', 'name:editor'),
    ('tertiary-authors', 'name:collection-editor'), ('subsidiary-authors', 'name:translator'),
    ('secondary-title', 'container-title'), ('tertiary-title', 'collection-title'),
    ('alt-title', 'container-title-short'), ('short-title', 'title-short'),
    ('pub-location', 'publisher-place'), ('publisher', 'publisher'), ('volume', 'volume'),
    ('num-vols', 'number-of-volumes'), ('number', 'number'), ('pages', 'page'), ('section', 'section'),
    ('edition', 'edition'), ('date', 'issued'), ('work-type', ('genre', 'medium')), ('isbn', ('ISBN', 'ISSN')),
    ('orig-pub', 'year:original-date'), ('reviewed-item', 'reviewed-title'), ('call-num', 'call-number'),
    ('accession-num', 'PMID'), ('notes', 'note'), ('remote-database-name', 'source')]

_NO_PEOPLE = {'secondary-authors': N, 'tertiary-authors': N, 'subsidiary-authors': N}
_LEGAL = dict(_NO_PEOPLE, authors=N, **{'work-type': N, 'isbn': N, 'alt-title': N, 'orig-pub': 'references'})
EN_SPEC = {
    'Journal Article': dict(_NO_PEOPLE, **{
        'pub-location': N, 'publisher': N, 'tertiary-title': N, 'num-vols': 'part-number', 'number': 'issue',
        'section': N, 'edition': N, 'isbn': 'ISSN', 'custom2': 'PMCID', 'custom7': 'number'}),
    'Electronic Article': dict(_NO_PEOPLE, **{
        'num-vols': N, 'number': 'issue', 'section': N, 'tertiary-title': N, 'isbn': 'ISSN', 'custom3': 'PMCID',
        'custom7': 'number', 'call-num': N}),
    'Magazine Article': dict(_NO_PEOPLE, **{
        'tertiary-title': N, 'num-vols': N, 'number': 'issue', 'section': N, 'isbn': 'ISSN'}),
    'Newspaper Article': dict(_NO_PEOPLE, **{
        'tertiary-title': N, 'alt-title': N, 'num-vols': N, 'number': N, 'custom2': 'issue', 'isbn': 'ISSN'}),
    'Book': {'secondary-authors': 'name:collection-editor', 'tertiary-authors': 'name:editor',
             'secondary-title': 'collection-title', 'tertiary-title': N, 'number': 'collection-number',
             'pages': ('page', 'number-of-pages'), 'section': N},
    'Edited Book': {'authors': 'name:editor', 'secondary-authors': 'name:collection-editor', 'tertiary-authors': N,
                    'secondary-title': 'collection-title', 'tertiary-title': N, 'number': 'collection-number',
                    'pages': ('page', 'number-of-pages'), 'section': N},
    'Book Section': {'number': 'collection-number', 'section': ('chapter-number', 'section'), 'work-type': N,
                     'date': N},
    'Encyclopedia': {'tertiary-authors': N, 'tertiary-title': N, 'number': N, 'section': N, 'work-type': N},
    'Dictionary': {'tertiary-authors': N, 'tertiary-title': N, 'section': 'version', 'date': N},
    'Conference Proceedings': {
        'subsidiary-authors': N, 'secondary-title': ('event-title', 'container-title'),
        'pub-location': ('event-place', 'publisher-place'), 'number': 'issue', 'section': N, 'work-type': N,
        'alt-title': N, 'orig-pub': N, 'custom1': 'publisher-place', 'custom3': 'container-title'},
    'Conference Paper': {
        'tertiary-authors': N, 'subsidiary-authors': N, 'secondary-title': ('event-title', 'container-title'),
        'tertiary-title': N, 'pub-location': ('event-place', 'publisher-place'), 'num-vols': 'container-title',
        'number': 'issue', 'section': N, 'edition': N, 'alt-title': N, 'isbn': N, 'orig-pub': N, 'call-num': N,
        'custom1': 'publisher-place'},
    'Thesis': dict(_NO_PEOPLE, **{
        'secondary-title': N, 'tertiary-title': N, 'alt-title': N, 'volume': N, 'num-vols': N, 'section': N,
        'edition': N, 'isbn': N, 'orig-pub': N, 'pages': ('page', 'number-of-pages'), 'work-type': 'genre'}),
    'Report': {'secondary-authors': ('name:collection-editor', 'name:editor'), 'tertiary-authors': N,
               'subsidiary-authors': N, 'secondary-title': 'collection-title', 'tertiary-title': N,
               'num-vols': 'collection-number', 'number': N, 'pages': ('page', 'number-of-pages'), 'section': N,
               'work-type': 'genre', 'isbn': 'number', 'custom6': 'issue'},
    'Computer Program': {
        'secondary-authors': 'name:collection-editor', 'tertiary-authors': N, 'subsidiary-authors': N,
        'secondary-title': 'collection-title', 'tertiary-title': N, 'volume': 'edition', 'num-vols': N,
        'number': N, 'pages': N, 'section': N, 'edition': 'version', 'date': N, 'work-type': 'genre',
        'orig-pub': N, 'custom1': 'medium'},
    'Dataset': dict(_NO_PEOPLE, **{
        'volume': N, 'num-vols': N, 'number': N, 'pages': N, 'section': N, 'edition': 'version',
        'work-type': N, 'accession-num': ('PMID', 'number'), 'custom3': 'genre'}),
    'Web Page': dict(_NO_PEOPLE, **{
        'tertiary-title': N, 'volume': 'acc-year', 'num-vols': N, 'number': 'acc-md', 'pages': N,
        'section': N, 'work-type': 'genre', 'orig-pub': N}),
    'Blog': {'tertiary-authors': N, 'subsidiary-authors': N, 'tertiary-title': N, 'volume': N, 'num-vols': N,
             'number': N, 'pages': N, 'section': N, 'work-type': 'genre', 'orig-pub': N},
    'Personal Communication': dict(_NO_PEOPLE, **{
        'secondary-authors': ('name:recipient', 'name:interviewer'), 'secondary-title': N, 'tertiary-title': N,
        'volume': N, 'num-vols': N, 'number': N, 'section': N, 'edition': N, 'isbn': N, 'orig-pub': N}),
    'Film or Broadcast': {
        'authors': ('name:director', 'name:author', 'name:host'), 'secondary-authors': N,
        'tertiary-authors': 'name:producer', 'subsidiary-authors': 'name:performer',
        'secondary-title': ('container-title', 'collection-title'), 'tertiary-title': N, 'alt-title': N,
        'pub-location': ('publisher-place', 'event-place'), 'volume': N, 'num-vols': N, 'number': N,
        'pages': 'dimensions', 'section': N, 'work-type': 'genre', 'isbn': N, 'custom5': 'medium'},
    'Music': {'authors': ('name:composer', 'name:author'), 'subsidiary-authors': 'name:producer',
              'alt-title': N, 'pub-location': ('publisher-place', 'event-place'), 'number': N,
              'work-type': 'genre', 'custom1': 'medium'},
    'Artwork': dict(_NO_PEOPLE, **{
        'secondary-title': N, 'tertiary-title': N, 'pub-location': ('publisher-place', 'event-place'),
        'volume': N, 'num-vols': N, 'number': N, 'pages': N, 'section': N, 'work-type': ('medium', 'genre'),
        'isbn': N, 'orig-pub': N, 'custom3': 'dimensions'}),
    'Map': {'secondary-authors': 'name:collection-editor', 'tertiary-authors': N, 'subsidiary-authors': N,
            'secondary-title': 'collection-title', 'tertiary-title': N, 'volume': N, 'num-vols': N, 'number': N,
            'pages': N, 'section': N, 'work-type': 'genre', 'orig-pub': N, 'custom1': 'scale'},
    'Manuscript': dict(_NO_PEOPLE, **{
        'secondary-title': ('container-title', 'collection-title'), 'tertiary-title': N,
        'publisher': ('publisher', 'archive'), 'num-vols': 'number', 'number': N,
        'pages': ('page', 'number-of-pages'), 'section': N, 'edition': N, 'work-type': 'genre', 'isbn': N,
        'orig-pub': N}),
    'Patent': {'secondary-authors': 'org:authority', 'tertiary-authors': N, 'subsidiary-authors': N,
               'tertiary-title': N, 'alt-title': N, 'volume': N, 'num-vols': N, 'number': 'call-number',
               'section': N, 'edition': N, 'work-type': 'genre', 'isbn': 'number', 'orig-pub': 'issue',
               'call-num': N, 'custom5': 'references', 'custom6': 'status'},
    'Case': dict(_LEGAL, **{
        'pub-location': N, 'publisher': 'authority', 'tertiary-title': N, 'num-vols': 'container-title-short',
        'section': N, 'edition': N}),
    'Statute': dict(_LEGAL, **{
        'alt-title': 'container-title-short', 'tertiary-title': N, 'num-vols': N, 'edition': 'chapter-number'}),
    'Bill': dict(_LEGAL, **{
        'subsidiary-authors': 'name:author', 'pub-location': N, 'publisher': N, 'num-vols': N,
        'tertiary-title': 'authority', 'edition': 'chapter-number'}),
    'Hearing': dict(_LEGAL, **{
        'secondary-title': 'section', 'tertiary-title': 'authority', 'volume': N, 'section': N,
        'edition': 'chapter-number'}),
    'Standard': dict(_NO_PEOPLE, **{
        'authors': ('name:author', 'org:authority'), 'secondary-title': 'part-title', 'tertiary-title': N,
        'volume': N, 'num-vols': N, 'number': N, 'pages': ('page', 'number-of-pages'), 'section': 'part-number',
        'edition': N, 'work-type': 'genre', 'isbn': 'number', 'orig-pub': N}),
    # types Citeranto reads but does not write
    'Electronic Book Section': {'number': 'collection-number', 'section': ('chapter-number', 'section')},
    'Online Database': {'number': N, 'accession-num': ('PMID', 'number')},
    'Aggregated Database': {'number': N, 'accession-num': ('PMID', 'number')},
    'Audiovisual Material': {
        'pub-location': ('publisher-place', 'event-place'),
        'secondary-authors': 'name:collection-editor', 'tertiary-authors': N, 'subsidiary-authors': 'name:performer',
        'secondary-title': 'collection-title', 'tertiary-title': N, 'pages': N, 'section': N,
        'work-type': 'genre', 'custom3': 'dimensions', 'custom5': 'medium'},
    'Interview': {'secondary-authors': 'name:interviewer', 'tertiary-authors': 'name:director',
                  'tertiary-title': N, 'volume': N, 'num-vols': N, 'work-type': 'medium'},
    # Title of Show (Zotero's Series Title) and Series Title
    'Podcast': {'secondary-authors': 'name:narrator', 'tertiary-authors': 'name:producer',
                'secondary-title': 'collection-title', 'tertiary-title': N, 'volume': N, 'num-vols': 'version',
                'section': 'dimensions', 'work-type': 'medium'},
    # its Title is the series and its Episode Title (Secondary Title) the episode: en_view_to_csl swaps them
    'Television Episode': {
        'authors': 'name:producer', 'secondary-authors': 'name:director', 'tertiary-authors': 'name:script-writer',
        'subsidiary-authors': 'name:narrator', 'tertiary-title': N, 'num-vols': 'publisher',
        'pages': 'dimensions', 'section': N, 'work-type': 'medium', 'isbn': N, 'orig-pub': N, 'custom4': 'genre'},
    'Online Multimedia': {'tertiary-authors': N, 'subsidiary-authors': N, 'tertiary-title': N, 'num-vols': N,
                          'number': N, 'pages': N, 'section': N, 'edition': N, 'alt-title': N, 'isbn': N,
                          'orig-pub': N, 'call-num': N},
    'Discussion Forum': {'secondary-authors': N, 'tertiary-authors': N, 'subsidiary-authors': 'name:original-author',
                         'tertiary-title': N, 'volume': N, 'num-vols': N, 'number': N, 'section': N, 'edition': N,
                         'isbn': N, 'orig-pub': N, 'work-type': 'genre'},
    'Social Media': {'secondary-authors': N, 'tertiary-authors': N, 'subsidiary-authors': 'name:original-author',
                     'secondary-title': N, 'tertiary-title': N, 'publisher': 'container-title', 'pub-location': N,
                     'volume': N, 'num-vols': N, 'number': N, 'pages': N, 'section': N, 'edition': N, 'orig-pub': N},
    'Press Release': {'tertiary-authors': 'name:producer', 'tertiary-title': N, 'volume': N, 'num-vols': N,
                      'number': 'number-of-pages'},
    # Rights Holder, App Title, Contributors, Website Name, Platform, Content Rating, Version, System Requirements
    'Multimedia Application': {
        'secondary-authors': 'name:contributor', 'tertiary-authors': N, 'subsidiary-authors': N,
        'secondary-title': N, 'tertiary-title': N, 'volume': 'medium', 'num-vols': N, 'number': 'version',
        'pages': N, 'section': N, 'work-type': 'genre', 'isbn': N, 'reviewed-item': N, 'custom3': 'dimensions'},
    'Government Document': {'secondary-authors': N, 'secondary-title': N, 'tertiary-authors': N,
                            'subsidiary-authors': N, 'tertiary-title': 'collection-title', 'num-vols': N,
                            'number': 'issue', 'isbn': 'number', 'work-type': N, 'alt-title': N, 'orig-pub': N,
                            'call-num': N},
    # Zotero has no regulation type; as a Statute, "1 C.F.R. § 12.3" comes out right in Zotero's styles:
    # Title Number -> Code Number, Abbreviation -> Code. The Document Number is no public law number
    # (styles print a number as "Pub. L. No."), so it is kept, like Rule Number and Start Page.
    'Legal Rule or Regulation': {'secondary-authors': 'org:authority', 'secondary-title': 'volume',
                                 'alt-title': 'container-title', 'tertiary-title': N, 'volume': N,
                                 'num-vols': 'chapter-number', 'number': N, 'isbn': N,
                                 'orig-pub': 'references'},
}
# EndNote -> CSL: fields read first (the first field to fill a CSL variable wins; later ones are kept) ...
EN_REVERSE_FIRST = {
    'Report': ['isbn', 'number'],
    'Bill': ['subsidiary-authors', 'secondary-authors', 'authors'],
    'Television Episode': ['publisher', 'num-vols'],
}
# ... and reading rules that differ from the table above
EN_REVERSE = {
    'Report': {'number': 'number'},
    'Bill': {'secondary-authors': 'name:author', 'authors': 'name:author'},
    'Film or Broadcast': {'custom4': 'genre'},
    'Statute': {'publisher': N, 'pub-location': N},
    'Patent': {'publisher': N},
}
DATE_IS_ACCESSED = ('Electronic Article', 'Online Multimedia')   # their Date field is the date accessed
NO_DATE_FIELD = ('Book Section', 'Dictionary', 'Computer Program')


def empty_view():
    v = {k: '' for k in EN_SIMPLE + EN_TITLES}
    v.update({r: [] for r in EN_ROLES})
    v.update({'type': '', 'typenum': '', 'title_runs': [], 'periodical': {}, 'year': '',
              'date': '', 'urls': [], 'rec': '', 'dbid': '', 'db': '', 'app': '', 'marker': '',
              'kept': [], 'kept_in': {}})
    return v


def en_spec(en):
    spec = dict(EN_SPEC_GENERIC)
    spec.update(EN_SPEC.get(en, {}))
    return spec


# CSL variables that carry data but are not bibliographic details, or are written elsewhere
CSL_NOT_KEPT = {'id', 'type', 'title', 'issued', 'accessed', 'URL', 'DOI', 'abstract', 'language', 'source',
                'citation-key', 'citation-label', 'journalAbbreviation', 'shortTitle', 'keyword', 'note',
                'categories', 'title-short'}
CSL_DATES = ('issued', 'accessed', 'original-date', 'submitted', 'event-date', 'available-date')
_CSL_VAR = re.compile(r'^\s*([A-Za-z][A-Za-z0-9_/-]*(?: [A-Za-z0-9][A-Za-z0-9_/-]*){0,3})\s*:\s*(.*?)\s*$')
KEPT_HEAD = 'Kept by %s for converting back to Zotero (Zotero data with no field here, and hints):' % NAME
KEPT_RE = re.compile(re.escape(KEPT_HEAD).replace(NAME, r'\w+'))         # also under an earlier name
EN_KEPT_PREFIX = 'EndNote '


def csl_text(d, var):
    x = d.get(var)
    if isinstance(x, bool) or x is None:
        return ''
    if isinstance(x, (int, float)):
        return str(x)
    return plain(x) if isinstance(x, str) else ''


def date_text(dv):
    """CSL date -> 2001-02-03 (or the literal text)."""
    y, m, dd, lit = csl_date(dv)
    return iso_date(y, m, dd) if y is not None else lit


def zotero_import_name(p):
    """A CSL name as Zotero's CSL JSON import keeps it. It reads only "family" and "given" (Zotero.Utilities.Item.
    itemFromCSLJSON), so particles and a suffix that Mendeley gives apart would be lost ("van den Berg" became
    "Berg"); they go where Zotero keeps them and its own CSL finds them again (parseParticles): "van den Berg",
    "Ludwig van", "John, Jr."."""
    if not isinstance(p, dict) or p.get('literal') or not (p.get('family') or p.get('given')):
        return p
    ndp, dp, suffix = (clean(p.get(k)) for k in ('non-dropping-particle', 'dropping-particle', 'suffix'))
    if not (ndp or dp or suffix):
        return {k: x for k, x in p.items() if k in ('family', 'given')}
    fam, giv = clean(p.get('family')), clean(p.get('given'))
    if ndp:
        fam = ndp + ('' if ndp.endswith(("'", '\u2019', '-')) else ' ') + fam      # "d'Alembert"
    if dp:
        giv = (giv + ' ' if giv else '') + dp
    if suffix:
        giv = (giv + ', ' if giv else '') + suffix
    return {'family': fam, 'given': giv}


def name_line(p):
    """CSL name -> the "Family || Given" form Zotero's Extra field uses."""
    if p.get('literal'):
        return p['literal']
    fam = ' '.join(x for x in (p.get('non-dropping-particle'), p.get('family')) if x)
    giv = ' '.join(x for x in (p.get('given'), p.get('dropping-particle')) if x)
    return fam + (' || ' + giv if giv else '') + (', ' + p['suffix'] if p.get('suffix') else '')


def parse_name_line(s):
    s = clean(s)
    if '||' in s:
        fam, giv = (x.strip() for x in s.split('||', 1))
        n = {'family': fam}
        if giv:
            n['given'] = giv
        return n
    return {'literal': s} if s else None


def csl_from_note(d):
    """Zotero keeps some data as "variable: value" lines in Extra (CSL note); citeproc applies them.
    -> (copy of d with those applied, EndNote fields named in "EndNote <field>: value" lines, the other lines)."""
    note = d.get('note')
    if not isinstance(note, str) or not note.strip():
        return d, {}, ''
    d = dict(d)
    known = set(CSL_TEXT_VARS) | set(CSL_DATES) | set(CSL_NAME_VARS)
    lower = {k.lower(): k for k in known}
    endnote, rest, from_note = {}, [], set()
    for line in note.replace('\r\n', '\n').replace('\r', '\n').split('\n'):
        m = _CSL_VAR.match(line)
        key = m.group(1) if m else ''
        if key.startswith(EN_KEPT_PREFIX) and key[len(EN_KEPT_PREFIX):].lower() in EN_FIELD_BY_NAME:
            endnote.setdefault(EN_FIELD_BY_NAME[key[len(EN_KEPT_PREFIX):].lower()], []).append(m.group(2))
            continue
        var = lower.get(key.lower().replace(' ', '-')) if m and m.group(2) else None
        if var in CSL_NAME_VARS and (var in from_note or not csl_names(d, var)):
            p = parse_name_line(m.group(2))
            if p:
                d[var] = (d[var] if var in from_note else []) + [p]
                from_note.add(var)
            continue
        if var in CSL_DATES and not d.get(var):
            d[var] = {'raw': m.group(2)}
            continue
        if var and var not in CSL_DATES:
            if not d.get(var):
                d[var] = m.group(2)
                continue
            if fold(clean(str(d.get(var)))) == fold(clean(m.group(2))):
                continue                       # the same value twice
        rest.append(line)
    return d, endnote, '\n'.join(rest).strip()


CSL_NAME_VARS = ('author', 'editor', 'collection-editor', 'translator', 'director', 'composer', 'recipient',
                 'interviewer', 'container-author', 'performer', 'producer', 'host', 'guest', 'narrator',
                 'script-writer', 'executive-producer', 'series-creator', 'chair', 'organizer', 'contributor',
                 'reviewed-author', 'original-author', 'illustrator', 'compiler', 'editorial-director',
                 'curator', 'author-director', 'author-editor')
CSL_TEXT_VARS = ('abstract', 'archive', 'archive_location', 'archive-place', 'authority', 'call-number',
                 'chapter-number', 'collection-number', 'collection-title', 'container-title',
                 'container-title-short', 'dimensions', 'DOI', 'edition', 'event-place', 'event-title', 'event',
                 'genre', 'ISBN', 'ISSN', 'issue', 'jurisdiction', 'language', 'license', 'medium', 'note',
                 'number', 'number-of-pages', 'number-of-volumes', 'original-publisher',
                 'original-publisher-place', 'original-title', 'page', 'part-number', 'part-title', 'PMCID',
                 'PMID', 'publisher', 'publisher-place', 'references', 'reviewed-title', 'scale', 'section',
                 'source', 'status', 'title', 'title-short', 'URL', 'version', 'volume', 'volume-title',
                 'year-suffix')


def en_view_from_csl(d, en_type=None):
    """What an EndNote record made from this CSL item should contain (as en_type, if given). v['kept'] lists, as
    "variable: value" lines, the values that this EndNote reference type has no field for."""
    d, endnote_lines, note_rest = csl_from_note(d)
    for alias, var in (('journalAbbreviation', 'container-title-short'), ('shortTitle', 'title-short'),
                       ('event', 'event-title')):
        if not csl_text(d, var) and csl_text(d, alias):
            d = dict(d, **{var: d[alias]})
    v = empty_view()
    t = d.get('type') or 'document'
    en = en_type_for(d)
    was = clean((endnote_lines.pop('type', None) or [''])[0])
    if was in EN_TYPE_NUM and EN_TO_CSL.get(was) == t:
        en = was                  # the EndNote type this came from (from an earlier to-zotero)
    if en_type:
        en = en_type
    v['type'] = en
    names = lambda ps: [x for x in (en_name(p) for p in ps) if x]
    moved = ''
    if t == 'article' and en == 'Journal Article' and not csl_text(d, 'container-title') and csl_text(d, 'publisher'):
        moved = d['publisher']
        d = dict(d, **{'container-title': d['publisher']})   # a preprint: the repository is the source
        d.pop('publisher')
    used = set()

    var_of = lambda src: src.split(':', 1)[1] if ':' in src else ('accessed' if src.startswith('acc-') else src)

    def value(src):
        if src.startswith('name:'):
            return names(csl_names(d, src[5:]))
        if src.startswith('org:'):
            x = csl_text(d, src[4:])
            return [corporate(x)] if x else []
        if src.startswith('year:'):
            y, _, _, lit = csl_date(d.get(src[5:]))
            return str(y) if y is not None else lit
        if src in ('acc-year', 'acc-md'):
            y, m, dd, _ = csl_date(d.get('accessed'))
            if src == 'acc-year':
                return str(y) if y is not None else ''
            return (MONTHS[m - 1] + (' %d' % dd if dd else '')) if m else ''
        if src == 'issued':
            return 'issued' if d.get('issued') else ''
        x = csl_text(d, src)
        if src == 'page':
            return norm_pages(x)
        if src == 'edition' and re.fullmatch(r'\d+', x):
            return ordinal(x)
        if src == 'note':
            return note_rest
        return x

    hints = []        # "variable: value" for fields filled by a second choice, so to-zotero puts them back
    if moved:
        hints.append('publisher: %s' % clean(moved))
    for el, src in en_spec(en).items():
        if src is None:
            continue
        for i, s in enumerate(src if isinstance(src, tuple) else (src,)):
            var = var_of(s)
            if var in used and var != 'accessed':
                continue
            x = value(s)
            if x:
                if el != 'date':
                    v[el] = x
                used.add(var)
                if i and el != 'pages':
                    if s.startswith('name:'):
                        hints += ['%s: %s' % (var, name_line(p)) for p in csl_names(d, var)]
                    else:
                        hints.append('%s: %s' % (var, clean(csl_text(d, var))))
                break
    # title, dates, links
    v['title_runs'] = csl_runs(d.get('title') or '')
    v['title'] = clean(''.join(x for _, x in v['title_runs']))
    if en == 'Television Episode' and v['secondary-title']:      # its Title is the series (en_view_to_csl)
        v['title'], v['secondary-title'] = v['secondary-title'], v['title']
        v['title_runs'] = [(frozenset(), v['title'])]
    y, m, dd, lit = csl_date(d.get('issued'))
    v['year'] = str(y) if y is not None else lit
    if en in DATE_IS_ACCESSED:
        used.discard('issued')
        v['date'] = date_text(d.get('accessed'))
    elif 'issued' in used:
        v['date'] = (MONTHS[m - 1] + (' %d' % dd if dd else '')) if m else ''
    v['electronic-resource-num'] = clean(d.get('DOI'))
    v['abstract'] = clean(d.get('abstract'))
    v['language'] = clean(d.get('language'))
    if d.get('URL'):
        v['urls'] = [clean(d.get('URL')).replace(' ', '%20')]
    ay, am, ad, alit = csl_date(d.get('accessed'))
    v['access-date'] = iso_date(ay, am, ad) or alit
    if en in ('Journal Article', 'Electronic Article', 'Magazine Article', 'Newspaper Article') and \
            v['secondary-title']:
        v['periodical'] = {'full-title': v['secondary-title'], 'abbr-1': v['alt-title']}
    # fields named in "EndNote <field>: value" lines (from an earlier to-zotero) go back where they were
    for el, vals in endnote_lines.items():
        if el in EN_ROLES:
            v[el] = v[el] or [clean(x) for x in vals if clean(x)]
        elif el == 'date':
            v['date'] = v['date'] or clean(vals[0])
        elif not v.get(el):
            v[el] = clean(' '.join(vals))
    # what this reference type has no field for
    kept = []
    for var in list(CSL_NAME_VARS):
        if var not in used:
            kept += ['%s: %s' % (var, name_line(p)) for p in csl_names(d, var)]
    for var in CSL_TEXT_VARS:
        if var not in used and var not in CSL_NOT_KEPT and csl_text(d, var):
            kept.append('%s: %s' % (var, clean(csl_text(d, var))))
    for var in CSL_DATES:
        if var in ('issued', 'accessed'):
            continue
        if var not in used and d.get(var) and date_text(d.get(var)):
            kept.append('%s: %s' % (var, date_text(d[var])))
    if 'issued' not in used and m:
        kept.append('issued: %s' % iso_date(y, m, dd))
    if EN_TO_CSL.get(en, 'document') != t and t in CSL_TO_EN:
        kept.insert(0, 'type: %s' % t)
    title = d.get('title') if isinstance(d.get('title'), str) else ''
    if re.search(r'<span\b|<sc>', title):
        kept.append('title: %s' % clean(title))     # e.g. <span class="nocase">: keep the case of a name
    v['kept'] = kept + [h for h in hints if h not in kept]
    return v


def en_type_for(d):
    """The EndNote reference type for a CSL item."""
    t = d.get('type') or 'document'
    en = CSL_TO_EN.get(t, 'Generic')
    if en == 'Book' and not csl_names(d, 'author') and csl_names(d, 'editor'):
        en = 'Edited Book'
    if t == 'paper-conference' and not (csl_text(d, 'container-title') or csl_text(d, 'event-title')
                                        or csl_text(d, 'event')):
        en = 'Conference Paper'
    return en


def kept_from_notes(text):
    """The "variable: value" lines that en_view_from_csl kept in Research Notes -> {variable: [values]}."""
    out = {}
    m = KEPT_RE.search(text or '')
    if not m:
        return out
    body = text[m.end():].replace('\r\n', '\n').replace('\r', '\n')
    known = set(CSL_TEXT_VARS) | set(CSL_DATES) | set(CSL_NAME_VARS) | {'type'}
    lines = [x for x in body.split('\n') if x.strip()]
    if len(lines) == 1:            # line breaks lost on the way: split before each "variable:"
        alt = '|'.join(re.escape(k) for k in sorted(known, key=len, reverse=True))
        starts = [m.start(1) for m in re.finditer(r'(?:^|\s)((?:%s)): ' % alt, lines[0])]
        lines = [lines[0][a:b] for a, b in zip(starts, starts[1:] + [None])]
    for line in lines:
        m = _CSL_VAR.match(line)
        if m and m.group(2) and m.group(1) in known:
            out.setdefault(m.group(1), []).append(m.group(2))
    return out


def en_view_to_csl(v, item_id=None):
    """EndNote record -> CSL item."""
    en = v.get('type') or 'Generic'
    if en == 'Television Episode' and clean(v.get('secondary-title')):
        # its Title is the series and its Episode Title (Secondary Title) the episode (EndNote's APA style
        # prints "Episode (Season 3, Episode 12) [TV series episode]. In Producer, Series.")
        v = dict(v, **{'title': clean(v['secondary-title']), 'title_runs': [(frozenset(), clean(v['secondary-title']))],
                       'secondary-title': clean(v.get('title'))})
    t = EN_TO_CSL.get(en, 'document')
    d = {'type': t}
    if item_id:
        d['id'] = item_id
    runs = v.get('title_runs') or ([(frozenset(), v.get('title'))] if v.get('title') else [])
    if runs:
        d['title'] = clean(runs_to_csl(runs))
    spec = en_spec(en)
    rev = EN_REVERSE.get(en, {})
    first = EN_REVERSE_FIRST.get(en, [])
    kept = {k: list(x) for k, x in (v.get('kept_in') or {}).items()}
    order = first + [el for el in list(spec) + list(rev) if el not in first]
    target = lambda el: rev[el] if el in rev else spec.get(el)
    endnote = []          # EndNote fields with no place in CSL -> "EndNote <field>: value" lines in note
    done = set()

    def keep(el, x):
        for y in (x if isinstance(x, list) else [x]):
            if clean(y):
                endnote.append('%s%s: %s' % (EN_KEPT_PREFIX, EN_FIELD_NAME.get(el, el), clean(y)))

    for el in order:
        if el in done or el in ('date', 'notes'):
            continue
        done.add(el)
        x = v.get(el)
        if not x:
            continue
        src = target(el)
        if isinstance(src, tuple):
            alts, src = src[1:], src[0]
            for alt in alts:
                av = alt.split(':', 1)[1] if ':' in alt else alt
                if av in kept and hint_matches(kept[av], x, alt):
                    src = alt
                    kept.pop(av)
                    break
            else:
                if src == 'ISBN' and re.fullmatch(r'\s*\d{4}-?\d{3}[\dXx]\s*', x):
                    src = 'ISSN'
        if src in ('acc-year', 'acc-md'):
            continue
        if src is None:
            keep(el, x)
            continue
        if src.startswith('name:'):
            var = src[5:]
            ns = [n for n in (parse_en_name(s) for s in x) if n]
            if d.get(var):
                keep(el, x)
            elif ns:
                d[var] = ns
            continue
        if src.startswith('org:'):
            var = src[4:]
            text = '; '.join(display_name(n) for n in (parse_en_name(s) for s in x) if n)
            if d.get(var):
                keep(el, x)
            elif text:
                d[var] = text
            continue
        if src.startswith('year:'):
            var = src[5:]
            yr = re.search(r'\d{4}', x)
            if yr and not d.get(var):
                d[var] = {'date-parts': [[int(yr.group(0))]]}
            else:
                keep(el, x)
            continue
        if src == 'page' and spec.get(el) == ('page', 'number-of-pages') and not re.search(r'\d\s*[-–]\s*\d', x):
            src = 'number-of-pages'
        if d.get(src):
            keep(el, x)
        else:
            d[src] = x
    # journal, dates, links
    per = v.get('periodical') or {}
    if en in ('Journal Article', 'Electronic Article', 'Magazine Article', 'Newspaper Article'):
        if not d.get('container-title') and per.get('full-title'):
            d['container-title'] = per['full-title']
        if not d.get('container-title-short') and per.get('abbr-1') and en != 'Newspaper Article':
            d['container-title-short'] = per['abbr-1']
        if not d.get('issue') and v.get('issue'):
            d['issue'] = v['issue']
    if d.get('container-title-short'):
        d['journalAbbreviation'] = d['container-title-short']      # the name Zotero's import reads
    if en == 'Case' and not d.get('container-title') and d.get('container-title-short'):
        d['container-title'] = d['container-title-short']
    if en in ('Conference Proceedings', 'Conference Paper'):
        if not d.get('container-title') and d.get('event-title') and en == 'Conference Proceedings':
            d['container-title'] = d['event-title']
        if not d.get('publisher-place') and d.get('event-place'):
            d['publisher-place'] = d['event-place']
    if en == 'Film or Broadcast' and d.get('container-title'):
        d['type'] = 'broadcast'                   # a series title: a TV or radio broadcast
    if en == 'Press Release' and not d.get('genre'):
        d['genre'] = 'Press release'
    if en in DATE_IS_ACCESSED:
        issued = parse_en_date(v.get('year'), '')
        acc = v.get('access-date') or v.get('date')
    else:
        issued = parse_en_date(v.get('year'), v.get('date'))
        acc = v.get('access-date')
    if issued:
        d['issued'] = issued
    if acc:
        a = parse_en_date(acc, acc)
        if a and 'date-parts' in a:
            d['accessed'] = a
    if en == 'Web Page':
        # its Access Date and Access Year fields (Number, Volume); older versions: Date Cited, Year Cited
        for md, yr in (('number', 'volume'), ('custom2', 'custom1')):
            if not (v.get(md) or v.get(yr)):
                continue
            a = parse_en_date(v.get(yr) or v.get(md), '%s %s' % (v.get(md), v.get(yr)))
            if a and len(a.get('date-parts', [[]])[0]) >= 2 and not d.get('accessed'):
                d['accessed'] = a
            elif md == 'number' and not (a and d.get('accessed') == a):
                keep(md, v.get(md))           # the Custom fields are kept with the other fields below
                keep(yr, v.get(yr))
            else:
                continue
            if md == 'custom2' and d.get('accessed') == a:
                done.update((md, yr))
    # fields no type maps (custom fields, reprint edition ...) and fields the generic table leaves out
    for el in EN_ROLES + EN_TITLES + EN_SIMPLE:
        if el in done or el in spec or el in rev or el in ('title', 'short-title', 'abstract', 'language',
                                                            'electronic-resource-num', 'access-date', 'notes',
                                                            'modified-date', 'issue'):
            continue
        if el == 'label' and MARKER_RE.fullmatch(clean(v.get(el)) or ''):
            continue
        if v.get(el):
            keep(el, v[el])
    d['DOI'] = norm_doi(v.get('electronic-resource-num'), keep_case=True)
    if clean(v.get('electronic-resource-num')) and not d['DOI']:
        keep('electronic-resource-num', v['electronic-resource-num'])      # not a DOI
    d['language'] = v.get('language')
    acc_num = clean(v.get('accession-num'))
    if acc_num and d.get('PMID') == acc_num and not (acc_num.isdigit() and t in ('article-journal', 'article')):
        del d['PMID']
        if en in ('Dataset', 'Online Database', 'Aggregated Database') and not d.get('number'):
            d['number'] = acc_num
        else:
            keep('accession-num', acc_num)
    if v.get('urls'):
        d['URL'] = v['urls'][0]
    if v.get('abstract'):
        d['abstract'] = v['abstract']
    # values an earlier to-endnote kept in Research Notes
    for var, vals in kept.items():
        if var == 'type':
            if CSL_TO_EN.get(vals[0]) == en:     # not if the reference type was changed in EndNote
                d['type'] = vals[0]
        elif var in CSL_NAME_VARS:
            if not d.get(var):
                d[var] = [n for n in (parse_name_line(x) for x in vals) if n]
        elif var in CSL_DATES:
            got = parse_en_date(vals[0], vals[0])
            if got and (not d.get(var) or (var == 'issued' and 'date-parts' in got and d[var].get('date-parts')
                                           and got['date-parts'][0][0] == d[var]['date-parts'][0][0])):
                d[var] = got
        elif var == 'title' and d.get('title') and letters(vals[0]) == letters(d['title']):
            d['title'] = vals[0]
        elif var in CSL_TEXT_VARS and not d.get(var):
            d[var] = vals[0]
    if re.fullmatch(r'\d+(?:st|nd|rd|th)', d.get('edition') or ''):
        d['edition'] = re.match(r'\d+', d['edition']).group(0)      # Citeranto wrote "2" as EndNote's "2nd"
    if d.get('type') == 'article' and d.get('publisher') and d.get('container-title') == d['publisher']:
        del d['container-title']          # a preprint: the repository was EndNote's journal
    if en in EN_TYPE_NUM and en_type_for(d) != en:
        endnote.insert(0, '%sReference Type: %s' % (EN_KEPT_PREFIX, en))
    note = '\n'.join(x for x in [clean_lines(v.get('notes'))] + endnote if x)
    if note:
        d['note'] = note
    return {k: x for k, x in d.items() if x not in (None, '', [], {})}


def hint_matches(vals, x, alt):
    """Does a kept "variable: value" line say that EndNote field value x came from that variable?"""
    if alt.startswith('name:'):
        got = [fold(display_name(n)) for n in (parse_en_name(y) for y in x) if n]
        want = [fold(display_name(n)) for n in (parse_name_line(y) for y in vals) if n]
        return bool(got) and got == want
    if alt.startswith('org:'):
        x = '; '.join(display_name(n) for n in (parse_en_name(y) for y in x) if n)
    return fold(clean(vals[0])) == fold(clean(x))


# ---------------------------------------------------------------- what Zotero's CSL JSON import keeps

# Zotero item type -> "CSL variables | CSL name variables" it can store, besides DOI URL abstract accessed citation-key issued license note title title-short and contributor.
# Generated from Zotero schema.json version 47 by tools/zotero_fields.py.
ZOTERO_VARS = {
    'artwork': 'archive archive_location call-number dimensions event-place language medium source | author',
    'audioRecording': 'ISBN archive archive_location call-number collection-title dimensions language medium number-of-volumes publisher publisher-place source volume | author composer original-author translator',
    'bill': 'authority chapter-number container-title language number page references section volume | author',
    'blogPost': 'ISSN container-title genre language | author translator',
    'book': 'ISBN ISSN archive archive_location call-number collection-number collection-title edition language medium number-of-pages number-of-volumes original-date original-publisher original-publisher-place publisher publisher-place source volume | author collection-editor editor translator',
    'bookSection': 'ISBN ISSN archive archive_location call-number collection-number collection-title container-title edition language medium number-of-volumes original-date original-publisher original-publisher-place page publisher publisher-place source volume | author collection-editor container-author editor translator',
    'case': 'authority container-title language number page references volume | author',
    'computerProgram': 'ISBN archive archive_location call-number collection-title genre medium publisher publisher-place source version | author',
    'conferencePaper': 'ISBN ISSN archive archive_location call-number collection-number collection-title container-title event-place event-title issue language number-of-volumes page publisher publisher-place source volume | author collection-editor editor translator',
    'dataset': 'archive archive_location call-number genre language medium number publisher publisher-place source version | author',
    'dictionaryEntry': 'ISBN archive archive_location call-number collection-number collection-title container-title edition language number-of-volumes page publisher publisher-place source volume | author collection-editor editor translator',
    'document': 'archive archive_location call-number genre language publisher publisher-place source | author editor reviewed-author translator',
    'email': 'language | author recipient translator',
    'encyclopediaArticle': 'ISBN archive archive_location call-number collection-number collection-title container-title edition language number-of-volumes page publisher publisher-place source volume | author collection-editor editor translator',
    'film': 'archive archive_location call-number dimensions genre language medium publisher publisher-place source | director guest host narrator performer producer script-writer translator',
    'forumPost': 'container-title genre language | author',
    'hearing': 'authority chapter-number language number number-of-volumes page publisher publisher-place references section | ',
    'instantMessage': 'language | author recipient',
    'interview': 'archive archive_location call-number language medium publisher publisher-place source | author interviewer translator',
    'journalArticle': 'ISSN PMCID PMID archive archive_location call-number collection-title container-title issue journalAbbreviation language page part-number part-title publisher publisher-place section source volume | author editor reviewed-author translator',
    'letter': 'archive archive_location call-number event-place genre language source | author recipient translator',
    'magazineArticle': 'ISSN archive archive_location call-number container-title issue language page publisher publisher-place source volume | author reviewed-author translator',
    'manuscript': 'archive archive_location call-number genre language number number-of-pages publisher publisher-place source | author translator',
    'map': 'ISBN archive archive_location call-number collection-title edition genre language publisher publisher-place scale source | author collection-editor',
    'newspaperArticle': 'ISSN archive archive_location call-number container-title edition issue language page publisher publisher-place section source volume | author reviewed-author translator',
    'patent': 'authority call-number issue language number original-date page publisher-place references status submitted | author',
    'podcast': 'collection-title dimensions language medium number publisher publisher-place | director executive-producer guest host performer producer script-writer series-creator translator',
    'preprint': 'archive archive_location call-number collection-number collection-title genre language number publisher publisher-place source | author editor reviewed-author translator',
    'presentation': 'collection-title container-title event-title genre language publisher-place | author chair organizer translator',
    'radioBroadcast': 'archive archive_location call-number container-title dimensions language medium number publisher publisher-place source | author director executive-producer guest host performer producer script-writer series-creator translator',
    'report': 'ISBN ISSN archive archive_location call-number collection-number collection-title genre language number page publisher publisher-place source | author collection-editor editor translator',
    'standard': 'ISBN archive archive_location authority call-number edition genre language number number-of-pages part-number part-title publisher publisher-place section source status version | author editor',
    'statute': 'chapter-number container-title language number page references section volume | author',
    'thesis': 'ISBN ISSN archive archive_location call-number collection-number collection-title genre language number-of-pages publisher publisher-place source | author',
    'tvBroadcast': 'archive archive_location call-number container-title dimensions language medium number publisher publisher-place source | director executive-producer guest host narrator performer producer script-writer series-creator translator',
    'videoRecording': 'ISBN archive archive_location call-number collection-title dimensions language medium number-of-volumes publisher publisher-place source volume | author director executive-producer guest host narrator performer producer script-writer translator',
    'webpage': 'container-title genre language publisher publisher-place | author translator',
}
ZOTERO_TYPE_OF_CSL = {   # the Zotero item type Zotero's CSL import makes of each CSL type
    'article': 'preprint', 'article-journal': 'journalArticle', 'article-magazine': 'magazineArticle',
    'article-newspaper': 'newspaperArticle', 'bill': 'bill', 'book': 'book', 'broadcast': 'podcast',
    'chapter': 'bookSection', 'dataset': 'dataset', 'document': 'document',
    'entry-dictionary': 'dictionaryEntry', 'entry-encyclopedia': 'encyclopediaArticle', 'graphic': 'artwork',
    'hearing': 'hearing', 'interview': 'interview', 'legal_case': 'case', 'legislation': 'statute',
    'manuscript': 'manuscript', 'map': 'map', 'motion_picture': 'film', 'paper-conference': 'conferencePaper',
    'patent': 'patent', 'personal_communication': 'letter', 'post': 'forumPost', 'post-weblog': 'blogPost',
    'report': 'report', 'software': 'computerProgram', 'song': 'audioRecording', 'speech': 'presentation',
    'standard': 'standard', 'thesis': 'thesis', 'webpage': 'webpage',
}
ZOTERO_CSL_TYPE = {   # the CSL type of each Zotero item type
    'artwork': 'graphic', 'attachment': 'document', 'audioRecording': 'song', 'bill': 'bill',
    'blogPost': 'post-weblog', 'book': 'book', 'bookSection': 'chapter', 'case': 'legal_case',
    'computerProgram': 'software', 'conferencePaper': 'paper-conference', 'dataset': 'dataset',
    'dictionaryEntry': 'entry-dictionary', 'document': 'document', 'email': 'personal_communication',
    'encyclopediaArticle': 'entry-encyclopedia', 'film': 'motion_picture', 'forumPost': 'post',
    'hearing': 'hearing', 'instantMessage': 'personal_communication', 'interview': 'interview',
    'journalArticle': 'article-journal', 'letter': 'personal_communication',
    'magazineArticle': 'article-magazine', 'manuscript': 'manuscript', 'map': 'map',
    'newspaperArticle': 'article-newspaper', 'note': 'document', 'patent': 'patent', 'podcast': 'broadcast',
    'preprint': 'article', 'presentation': 'speech', 'radioBroadcast': 'broadcast', 'report': 'report',
    'standard': 'standard', 'statute': 'legislation', 'thesis': 'thesis', 'tvBroadcast': 'broadcast',
    'videoRecording': 'motion_picture', 'webpage': 'webpage',
}
ZOTERO_COMMON = {'DOI', 'URL', 'abstract', 'accessed', 'citation-key', 'issued', 'license', 'note', 'title',
                 'title-short', 'id', 'type'}
# CSL types that Zotero's CSL JSON import accepts in a file (the list in its detectImport). A file with any
# other type, such as "software" (which Zotero itself writes for a Computer Program), is rejected whole:
# "The selected file is not in a supported format."
ZOTERO_FILE_TYPES = set('''article article-journal article-magazine article-newspaper bill book broadcast chapter
    classic collection dataset document entry entry-dictionary entry-encyclopedia event figure graphic hearing
    interview legal_case legislation manuscript map motion_picture musical_score pamphlet paper-conference patent
    performance personal_communication periodical post post-weblog regulation report review review-book song
    speech standard thesis treaty webpage'''.split())
# For those types the import file says "book" plus a "type: software" line in Extra: Zotero's import turns
# book+version into a Computer Program, and on saving it moves an item to the type an Extra "type:" line names,
# then fills its fields from the other "variable: value" lines. These variables mean the same in both types.
ZOTERO_SAFE_ON_TYPE_CHANGE = {'title', 'title-short', 'abstract', 'issued', 'accessed', 'URL', 'DOI', 'license',
                              'ISBN', 'archive', 'archive_location', 'call-number', 'source', 'publisher',
                              'publisher-place', 'note', 'id', 'type', 'author'}


def zotero_import_type(d):
    """The Zotero item type Zotero's CSL JSON import makes of a CSL item (its itemFromCSLJSON rules)."""
    t, g = d.get('type'), d.get
    if t == 'bill' and (g('publisher') or g('number-of-volumes')):
        return 'hearing'
    if t == 'broadcast' and any(g(k) for k in ('archive', 'archive_location', 'container-title', 'event-place',
                                               'publisher', 'publisher-place', 'source')):
        return 'radioBroadcast' if g('author') and g('director') else 'tvBroadcast'
    if t == 'book' and g('version'):
        return 'computerProgram'
    if t == 'song' and g('number'):
        return 'podcast'
    if t == 'motion_picture' and any(g(k) for k in ('collection-title', 'volume', 'number-of-volumes', 'ISBN')):
        return 'videoRecording'
    return ZOTERO_TYPE_OF_CSL.get(t, 'document')


def zotero_type_wanted(d):
    """The Zotero item type a CSL item stands for where its CSL type alone leaves Zotero a choice: an e-mail or an
    instant message (CSL personal_communication, which Zotero's import makes a letter) or a podcast (CSL broadcast,
    which it makes a TV broadcast when there is a publisher). None where the CSL type says enough."""
    t = d.get('type')
    kind = ' '.join(csl_text(d, k) for k in ('genre', 'medium')).lower()
    if t == 'personal_communication':
        if re.search(r'\be-?mail\b|electronic mail', kind):
            return 'email'
        if re.search(r'instant messag|text messag|\bchat\b|\bsms\b|whatsapp|wechat|direct messag', kind):
            return 'instantMessage'
    if t == 'broadcast' and (re.search(r'podcast', kind) or (
            csl_text(d, 'collection-title') and not csl_text(d, 'container-title')
            and not re.search(r'\b(?:tv|television|radio)\b', kind))):
        return 'podcast'      # a podcast's show is its series (Zotero's Series Title, EndNote's Title of Show)
    return None


def for_zotero_import(d):
    """A CSL item for Zotero's CSL JSON import: what that Zotero item type has no field for goes into Extra as
    "variable: value" lines, which Zotero keeps and uses when it formats the reference. Types that Zotero's
    import does not accept in a file are written as "book" with a "type:" line (see ZOTERO_FILE_TYPES)."""
    first = []
    if d.get('type') == 'bill' and csl_text(d, 'publisher'):
        d = dict(d)              # Zotero's import makes a bill with a publisher a hearing: it is the legislative body
        pub = d.pop('publisher')
        if csl_text(d, 'authority'):
            first.append('publisher: %s' % clean(csl_text({'p': pub}, 'p')))
        else:
            d['authority'] = pub
    d = {k: x for k, x in d.items() if x not in (None, '', [], {})}
    for t, var in (('song', 'number'), ('book', 'version')):
        if d.get('type') == t and csl_text(d, var) and not zotero_type_wanted(d):
            # Zotero's import makes a song with a number a podcast and a book with a version a computer program
            # (its itemFromCSLJSON); a recording's catalogue number or a book's version goes into Extra instead
            first.append('%s: %s' % (var, clean(csl_text(d, var))))
            d = {k: x for k, x in d.items() if k != var}
    zt = zotero_import_type(d)
    if zt in ('audioRecording', 'presentation', 'videoRecording') and d.get('event-place'):
        d = dict(d)                       # Zotero reads their place from event-place
        d.setdefault('publisher-place', d.pop('event-place'))
    if zt == 'preprint' and csl_text(d, 'container-title') and not csl_text(d, 'publisher'):
        d = dict(d)                       # a preprint server named as the "journal": Zotero's Repository
        d['publisher'] = d.pop('container-title')
    texts, people = ZOTERO_VARS.get(zt, ' | ').split('|')
    ok, ok_names = set(texts.split()) | ZOTERO_COMMON, set(people.split()) | {'contributor'}
    if 'journalAbbreviation' in ok and csl_text(d, 'container-title-short') and not csl_text(d, 'journalAbbreviation'):
        d = dict(d, journalAbbreviation=d['container-title-short'])   # the only name Zotero's import reads
    out, lines = {}, first
    want = zotero_type_wanted(d)
    if d.get('type') not in ZOTERO_FILE_TYPES:
        lines.append('type: %s' % d.get('type'))
        d = dict(d, type='book')
        if zotero_import_type(d) != zt:   # still a book when the import reads it: keep only what survives
            ok, ok_names = ok & ZOTERO_SAFE_ON_TYPE_CHANGE, ok_names & ZOTERO_SAFE_ON_TYPE_CHANGE
    elif want and want != zt:
        # an e-mail would come in as a letter, a podcast as a TV broadcast: a "type:" line in Extra moves the
        # item when Zotero saves it; fields the two types do not share go in as lines, which then fill the fields
        lines.append('type: %s' % want)
        texts2, people2 = ZOTERO_VARS.get(want, ' | ').split('|')
        ok &= set(texts2.split()) | ZOTERO_COMMON
        ok_names &= set(people2.split()) | {'contributor'}
    for k, x in d.items():
        if k in ok or k == 'journalAbbreviation' and 'journalAbbreviation' in ok:
            out[k] = x
        elif k == 'container-title-short' and 'journalAbbreviation' in ok or k == 'journalAbbreviation':
            continue
        elif k in CSL_NAME_VARS:
            if k in ok_names:
                out[k] = [zotero_import_name(p) for p in x] if isinstance(x, list) else x
            else:
                lines += ['%s: %s' % (k, name_line(p)) for p in csl_names(d, k)]
        elif k in CSL_DATES:
            if date_text(x):
                lines.append('%s: %s' % (k, date_text(x)))
        elif isinstance(x, (str, int, float)) and not isinstance(x, bool) and clean(x):
            lines.append('%s: %s' % (k, clean(x)))
        else:
            out[k] = x
    if lines:
        out['note'] = '\n'.join(x for x in [out.get('note')] + lines if x)
    return out


def clean_lines(s):
    if not s:
        return ''
    return '\n'.join(clean(x) for x in str(s).replace('\r\n', '\n').replace('\r', '\n').split('\n') if clean(x))


def en_record_xml(v, notes):
    """EndNote XML for one record, in the shape EndNote itself exports."""
    def st(text, faces=frozenset()):
        face = ' '.join(f for f in FACE_ORDER if f in faces) or 'normal'
        return '<style face="%s" font="default" size="100%%">%s</style>' % (face, xesc(text))
    out = ['<record>', '<source-app name="%s" version="%s">%s</source-app>' % (NAME, VERSION, NAME),
           '<ref-type name="%s">%d</ref-type>' % (xattr(v['type']), EN_TYPE_NUM[v['type']])]
    contrib = ''.join('<%s>%s</%s>' % (r, ''.join('<author>%s</author>' % st(n) for n in v[r]), r)
                      for r in EN_ROLES if v.get(r))
    if contrib:
        out.append('<contributors>%s</contributors>' % contrib)
    titles = []
    for f in EN_TITLES:
        if f == 'title' and v['title_runs']:
            titles.append('<title>%s</title>' % ''.join(st(x, faces) for faces, x in v['title_runs']))
        elif v.get(f):
            titles.append('<%s>%s</%s>' % (f, st(v[f]), f))
    if titles:
        out.append('<titles>%s</titles>' % ''.join(titles))
    if v.get('periodical'):
        out.append('<periodical>%s</periodical>' % ''.join(
            '<%s>%s</%s>' % (k, st(x), k) for k, x in v['periodical'].items() if x))
    for f in EN_ORDER[EN_ORDER.index('pages'):]:
        if f == 'dates':
            if v['year'] or v['date']:
                s = ('<year>%s</year>' % st(v['year'])) if v['year'] else ''
                if v['date']:
                    s += '<pub-dates><date>%s</date></pub-dates>' % st(v['date'])
                out.append('<dates>%s</dates>' % s)
        elif f == 'keywords':
            if v.get('keywords'):
                out.append('<keywords>%s</keywords>' % ''.join(
                    '<keyword>%s</keyword>' % st(k) for k in v['keywords']))
        elif f == 'research-notes':
            out.append('<research-notes>%s</research-notes>' % st(notes).replace('\n', '&#xD;'))
        elif f == 'notes':
            if v.get('notes'):
                out.append('<notes>%s</notes>' % st(v['notes']).replace('\n', '&#xD;'))
        elif f == 'urls':
            if v['urls']:
                out.append('<urls><related-urls>%s</related-urls></urls>' % ''.join(
                    '<url>%s</url>' % st(u) for u in v['urls']))
        elif f in EN_SIMPLE and v.get(f):
            out.append('<%s>%s</%s>' % (f, st(v[f]), f))
    out.append('</record>')
    return ''.join(out)


# ============================================================================ library exports

def el_text(el):
    return clean(''.join(el.itertext())) if el is not None else ''


def el_runs(el):
    runs = []
    if el is None:
        return runs
    if el.text and el.text.strip():
        runs.append((frozenset(), el.text))
    for ch in el:
        if ch.tag == 'style':
            runs.append((frozenset(f for f in (ch.get('face') or '').split() if f in FACE_ORDER),
                         ''.join(ch.itertext())))
        else:
            runs.append((frozenset(), ''.join(ch.itertext())))
        if ch.tail and ch.tail.strip():
            runs.append((frozenset(), ch.tail))
    # pretty-printed exports break lines inside styled text
    return merge_runs([(f, _WS.sub(' ', t)) for f, t in runs])


def en_view_from_element(r, keep_abstract=False):
    v = empty_view()
    v['rec'] = el_text(r.find('rec-number'))
    k = r.find('foreign-keys/key')
    if k is not None:
        v['dbid'] = k.get('db-id') or ''
    db = r.find('database')
    if db is not None:
        v['db'] = db.get('name') or el_text(db)
    app = r.find('source-app')
    if app is not None:
        v['app'] = app.get('name') or el_text(app)
    rt = r.find('ref-type')
    if rt is not None:
        v['type'] = clean(rt.get('name'))
        v['typenum'] = el_text(rt)
    c = r.find('contributors')
    if c is not None:
        for role in EN_ROLES:
            v[role] = [x for x in (el_text(a) for a in c.findall(role + '/author')) if x]
    t = r.find('titles')
    if t is not None:
        for f in EN_TITLES:
            v[f] = el_text(t.find(f))
        v['title_runs'] = el_runs(t.find('title'))
    p = r.find('periodical')
    if p is not None:
        v['periodical'] = {s: el_text(p.find(s)) for s in ('full-title', 'abbr-1', 'abbr-2', 'abbr-3')}
    for f in EN_SIMPLE:
        if f == 'abstract' and not keep_abstract:
            continue
        v[f] = el_text(r.find(f))
    dates = r.find('dates')
    if dates is not None:
        v['year'] = el_text(dates.find('year'))
        v['date'] = el_text(dates.find('pub-dates/date'))
    urls = []
    for kind in ('related-urls', 'web-urls', 'text-urls'):
        for u in r.findall('urls/%s/url' % kind):
            urls.extend(clean(x) for x in re.split(r'[\r\n]+', ''.join(u.itertext())) if x.strip())
    v['urls'] = urls
    m = MARKER_RE.search(' '.join(el_text(r.find(f)) for f in ('research-notes', 'notes', 'label')))
    v['marker'] = m.group(1) if m else ''
    raw = lambda el: ''.join(el.itertext()) if el is not None else ''
    v['keywords'] = list(dict.fromkeys(x for x in (el_text(k) for k in r.findall('keywords/keyword')) if x))
    v['notes'] = clean_lines(raw(r.find('notes')))
    v['kept_in'] = kept_from_notes(raw(r.find('research-notes')))
    return v


def read_bytes(path):
    try:
        with open(path, 'rb') as f:
            return f.read()
    except PermissionError:
        raise Stop("无法打开 %s。它是否正被其他程序占用，或仍在被 OneDrive 同步？" % path)
    except OSError as e:
        raise Stop("无法打开 %s（%s）。" % (path, e.strerror or e))


def decode_text(b):
    if b[:2] in (b'\xff\xfe', b'\xfe\xff'):
        return b.decode('utf-16')
    try:
        return b.decode('utf-8-sig')
    except UnicodeDecodeError:
        log("  注：此文件不是 UTF-8 编码，已按 Windows-1252 读取。若文献对不上，请改为导出 XML。")
        return b.decode('cp1252', errors='replace')


def read_endnote_export(path):
    """-> (list of record views, 'xml' or 'ris')."""
    b = read_bytes(path)
    head = b[:400].lstrip(b'\xef\xbb\xbf\xff\xfe\x00 \r\n\t')
    if head.startswith(b'<') or b'<\x00' in b[:20]:
        if b[:2] in (b'\xff\xfe', b'\xfe\xff') or b'<\x00' in b[:20]:
            b = re.sub(r'^\s*<\?xml[^>]*\?>', '', decode_text(b)).encode('utf-8')
        recs = []
        try:
            for _, el in ET.iterparse(io.BytesIO(b), events=('end',)):
                if el.tag == 'record':
                    recs.append(en_view_from_element(el))
                    el.clear()
        except ET.ParseError:
            text = _BAD_XML_CHARS.sub(' ', re.sub(r'^\s*<\?xml[^>]*\?>', '', decode_text(b)))
            try:
                recs = [en_view_from_element(r) for r in ET.fromstring(text).iter('record')]
            except ET.ParseError as e:
                raise Stop("%s 不是完整的 XML 文件（%s）。请从 EndNote 重新导出。" % (path, e))
        return recs, 'xml'
    return read_ris(decode_text(b)), 'ris'


def read_ris(t):
    out = []
    t = t.replace('\r\n', '\n').replace('\r', '\n')
    for block in re.split(r'\nER  -[^\n]*', '\n' + t):
        g = {}
        for line in block.split('\n'):
            m = re.match(r'^([A-Z][A-Z0-9])  - ?(.*)$', line)
            if m:
                g.setdefault(m.group(1), []).append(m.group(2).strip())
        if not g:
            continue
        one = lambda *tags: next((g[x][0] for x in tags if g.get(x)), '')
        v = empty_view()
        v['rec'] = one('ID')
        v['type'] = ''  # RIS types do not say which EndNote type the record has
        v['authors'] = g.get('AU', []) + g.get('A1', [])
        v['secondary-authors'] = g.get('A2', []) + g.get('ED', [])
        v['tertiary-authors'] = g.get('A3', [])
        v['subsidiary-authors'] = g.get('A4', [])
        v['title'] = one('TI', 'T1')
        v['title_runs'] = [(frozenset(), v['title'])] if v['title'] else []
        v['secondary-title'] = one('T2', 'JF', 'JO', 'BT')
        v['tertiary-title'] = one('T3')
        v['alt-title'] = one('J2', 'JA')
        v['year'] = one('PY', 'Y1').split('/')[0]
        sp, ep = one('SP'), one('EP')
        v['pages'] = sp + ('-' + ep if ep else '')
        for f, tag in (('volume', 'VL'), ('number', 'IS'), ('edition', 'ET'), ('publisher', 'PB'),
                       ('pub-location', 'CY'), ('isbn', 'SN'), ('electronic-resource-num', 'DO'),
                       ('work-type', 'M3'), ('language', 'LA'), ('access-date', 'Y2')):
            v[f] = one(tag)
        v['urls'] = g.get('UR', [])
        m = MARKER_RE.search(' '.join(g.get('N1', []) + g.get('RN', []) + g.get('LB', [])))
        v['marker'] = m.group(1) if m else ''
        out.append(v)
    return out


ZOTERO_URI_RE = re.compile(r'^https?://zotero\.org/(?:users|groups)/(?:local/)?[^/]+/items/[A-Z0-9]{8}$', re.I)


def read_csl_json(path):
    try:
        data = json.loads(decode_text(read_bytes(path)))
    except ValueError as e:
        raise Stop("%s 不是 CSL JSON 文件（%s）。在 Zotero 中：文件 > 导出文献库…（或右键点分类 > 导出…），格式选“CSL JSON”。" % (path, e))
    if isinstance(data, dict):
        data = data.get('items') or data.get('references') or [data]
    if not isinstance(data, list) or not all(isinstance(x, dict) for x in data):
        raise Stop("%s 不像是 Zotero 导出的 CSL JSON 文件。" % path)
    return data


# ============================================================================ the Word package

W_MAIN = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'


class Docx:
    def __init__(self, path):
        self.path = path
        b = read_bytes(path)
        if not b.startswith(b'PK'):
            raise Stop("%s 不是 .docx 文件。.doc、.rtf 格式或有密码的文件无法读取。在 Word 中：文件 > 另存为 >“Word 文档 (*.docx)”，不设密码。" % path)
        self.data = b               # kept in memory: the file itself is not held open (Word can still save it)
        try:
            self.zip = zipfile.ZipFile(io.BytesIO(b))
            self.names = self.zip.namelist()
        except zipfile.BadZipFile:
            raise Stop("%s 已损坏，或不是 .docx 文件。" % path)
        self.cache = {}
        self.main = self._main_part()
        if self.main not in self.names:
            raise Stop("%s 没有正文部分，可能已损坏。" % path)
        x = self.read(self.main)
        if 'purl.oclc.org/ooxml/wordprocessingml/main' in x[:3000]:
            raise Stop("%s 保存为“Strict Open XML”格式。在 Word 中：文件 > 另存为 >“Word 文档 (*.docx)”。" % path)
        if 'xmlns:w="%s"' % W_MAIN not in x[:5000]:
            raise Stop("%s 不是 Word 的常规格式（没有“w”命名空间）。请在 Word 中打开并重新保存。" % path)

    def _main_part(self):
        try:
            rels = self.zip.read('_rels/.rels').decode('utf-8', 'replace')
            for m in re.finditer(r'<Relationship\b[^>]*>', rels):
                tag = m.group(0)
                if re.search(r'Type="[^"]*/officeDocument"', tag):
                    tgt = re.search(r'Target="([^"]+)"', tag).group(1)
                    return tgt.lstrip('/')
        except (KeyError, AttributeError):
            pass
        return 'word/document.xml'

    def read(self, name):
        if name not in self.cache:
            self.cache[name] = self.zip.read(name).decode('utf-8-sig')
        return self.cache[name]

    def story_parts(self):
        """Parts that can hold citations: (name, convertible)."""
        out = [(self.main, True)]
        folder = self.main.rsplit('/', 1)[0] + '/' if '/' in self.main else ''
        for n in sorted(self.names):
            if n == self.main or not n.endswith('.xml') or not n.startswith(folder) or '/_rels/' in n:
                continue
            base = n[len(folder):]
            if base in ('footnotes.xml', 'endnotes.xml'):
                out.append((n, True))
            elif re.match(r'(header|footer|comments|commentsExtended|glossary/document)\d*\.xml$', base) \
                    or base.startswith('glossary/'):
                out.append((n, False))
        return out

    def write(self, out_path, new_parts):
        """Copy the package, replacing some parts and adding new ones; verify; never overwrite the original."""
        if os.path.abspath(out_path) == os.path.abspath(self.path):
            raise Stop("新文件无法替换原文件。")
        folder = os.path.dirname(os.path.abspath(out_path))
        fd, tmp = tempfile.mkstemp(suffix='.docx', dir=folder)
        os.close(fd)
        try:
            with zipfile.ZipFile(io.BytesIO(self.data)) as zin, \
                    zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
                for info in zin.infolist():
                    if info.filename in new_parts:
                        zout.writestr(info, new_parts[info.filename].encode('utf-8'))
                    else:
                        zout.writestr(info, zin.read(info.filename))
                for name in sorted(set(new_parts) - set(zin.namelist())):
                    zout.writestr(zipfile.ZipInfo(name, date_time=datetime.datetime.now().timetuple()[:6]),
                                  new_parts[name].encode('utf-8'), zipfile.ZIP_DEFLATED)
            with zipfile.ZipFile(tmp) as z:
                for n, x in new_parts.items():
                    if z.read(n).decode('utf-8') != x:
                        raise Stop("新文件读回时出错；未写出任何文件。")
                if z.testzip() is not None:
                    raise Stop("新文件已损坏；未写出任何文件。")
            os.replace(tmp, out_path)
        except PermissionError:
            raise Stop("无法写出 %s。同名文件是否正在 Word 中打开？" % out_path)
        finally:
            if os.path.exists(tmp):
                os.remove(tmp)


def free_name(path):
    """path, or path with _2, _3 ... if it exists."""
    if not os.path.exists(path):
        return path
    stem, ext = os.path.splitext(path)
    n = 2
    while os.path.exists('%s_%d%s' % (stem, n, ext)):
        n += 1
    return '%s_%d%s' % (stem, n, ext)


# ============================================================================ fields and content controls

class Field:
    def __init__(self, start):
        self.start = start          # start of the begin <w:fldChar>
        self.begin_end = None       # end of the begin <w:fldChar>
        self.sep = None             # start of the separate <w:fldChar>
        self.sep_end = None
        self.end = None             # start of the end <w:fldChar>
        self.end_end = None
        self.instr = ''
        self.data = ''              # base64 <w:fldData>
        self.parent = None
        self.children = []
        self.simple = False


FIELD_TOKEN = re.compile(
    r'<w:fldChar\b(?P<fca>[^>]*?)(?:/>|>(?P<fcb>.*?)</w:fldChar>)'
    r'|<w:instrText\b[^>]*?(?:/>|>(?P<itb>.*?)</w:instrText>)'
    r'|<w:fldSimple\b(?P<fsa>[^>]*?)(?P<fsc>/?)>'
    r'|(?P<fse></w:fldSimple>)', re.S)


def scan_fields(x):
    """All complex and simple fields of a part, in document order; and a list of damage found."""
    stack, simple, out, damage = [], [], [], []
    for m in FIELD_TOKEN.finditer(x):
        tok = m.group(0)
        if tok.startswith('<w:fldChar'):
            kind = re.search(r'w:fldCharType="(\w+)"', m.group('fca') or '')
            kind = kind.group(1) if kind else ''
            if kind == 'begin':
                f = Field(m.start())
                f.begin_end = m.end()
                body = m.group('fcb') or ''
                d = re.search(r'<w:fldData\b[^>]*>(.*?)</w:fldData>', body, re.S)
                if d:
                    f.data = re.sub(r'\s+', '', d.group(1))
                if stack:
                    f.parent = stack[-1]
                    stack[-1].children.append(f)
                stack.append(f)
            elif kind == 'separate':
                if stack and stack[-1].sep is None:
                    stack[-1].sep, stack[-1].sep_end = m.start(), m.end()
            elif kind == 'end':
                if stack:
                    f = stack.pop()
                    f.end, f.end_end = m.start(), m.end()
                    f.instr = html.unescape(f.instr)
                    out.append(f)
                else:
                    damage.append(m.start())
        elif tok.startswith('<w:instrText'):
            if stack and stack[-1].sep is None and m.group('itb'):
                stack[-1].instr += m.group('itb')
        elif tok.startswith('<w:fldSimple'):
            f = Field(m.start())
            f.simple = True
            a = re.search(r'w:instr="([^"]*)"', m.group('fsa') or '')
            f.instr = html.unescape(a.group(1)) if a else ''
            f.begin_end = m.end()
            if m.group('fsc') == '/':
                f.end = f.end_end = m.end()
                out.append(f)
            else:
                simple.append(f)
        elif m.group('fse') is not None and simple:
            f = simple.pop()
            f.end, f.end_end = m.start(), m.end()
            out.append(f)
    for f in stack:
        f.instr = html.unescape(f.instr)
        damage.append(f.start)
    out.sort(key=lambda f: f.start)
    return out, damage, stack


def classify(instr):
    t = clean(instr)
    u = t.upper()
    if u == 'CITATION' or u.startswith('CITATION '):
        return 'word'                                  # Word's own citations (References > Insert Citation)
    if u == 'BIBLIOGRAPHY' or u.startswith('BIBLIOGRAPHY '):
        return 'word-bibl'
    if not u.startswith('ADDIN'):
        return None
    r = t[5:].strip().upper()
    if r.startswith(('CITAVIPLACEHOLDER', 'CITAVI.PLACEHOLDER')):
        return 'citavi'
    if r.startswith(('CITAVI BIBLIOGRAPHY', 'CITAVI.BIBLIOGRAPHY')):
        return 'citavi-bibl'
    for prefix, kind in (('ZOTERO_ITEM', 'zotero'), ('ZOTERO_BIBL', 'zotero-bibl'),
                         ('ZOTERO_TEMP', 'zotero-temp'), ('CSL_CITATION', 'mendeley'),
                         ('MENDELEY CITATION', 'mendeley'), ('MENDELEY BIBLIOGRAPHY', 'mendeley-bibl'),
                         ('EN.CITE.DATA', 'endnote-data'), ('EN.CITE', 'endnote'),
                         ('EN.REFLIST', 'endnote-bibl')):
        if r.startswith(prefix):
            return kind
    for prefix, name in (('CITAVI', 'Citavi'), ('NE.', 'NoteExpress'), ('PAPERS2', 'Papers'),
                         ('RW.', 'RefWorks'), ('REFWORKS', 'RefWorks'), ('PAPERPILE', 'Paperpile'),
                         ('JABREF', 'JabRef'), ('READCUBE', 'ReadCube Papers')):
        if r.startswith(prefix):
            return 'other:' + name
    return None


SDT_TOKEN = re.compile(r'<w:sdt(?=[\s>])[^>]*>|</w:sdt>')


def all_sdts(x):
    """Every content control: (start, end, properties, content_start, content_end)."""
    out, stack = [], []
    for m in SDT_TOKEN.finditer(x):
        if not m.group(0).startswith('</'):
            stack.append(m.start())
            continue
        if not stack:
            continue
        s = stack.pop()
        c0 = x.find('<w:sdtContent', s, m.start())
        if c0 < 0:
            continue
        c0e = x.find('>', c0) + 1
        c1 = x.rfind('</w:sdtContent>', c0e, m.start())
        out.append((s, m.end(), x[s:c0], c0e, c1 if c1 >= 0 else c0e))
    return out


def enclosing_bib_sdt(x, f):
    """The innermost paragraph-level content control around a Citavi or Word bibliography field, if it holds only
    the bibliography: (start, end, tag, content_start, content_end) as scan_sdts gives."""
    best = None
    for s, e, pr, c0, c1 in all_sdts(x):
        if not (s < f.start and f.end_end <= e) or not PARA_OPEN.search(x, c0, c1):
            continue
        if not ('<w:bibliography/>' in pr or 'citavi' in pr.lower()):
            continue
        if best is None or s > best[0]:
            tag = re.search(r'<w:tag\b[^>]*w:val="([^"]*)"', pr)
            best = (s, e, html.unescape(tag.group(1)) if tag else '', c0, c1)
    return best


def scan_sdts(x):
    """Content controls tagged by Mendeley Cite: (start, end, tag, content_start, content_end)."""
    out, stack = [], []
    for m in SDT_TOKEN.finditer(x):
        if m.group(0).startswith('</'):
            if stack:
                s = stack.pop()
                head = x[s:m.start()]
                tag = re.search(r'<w:tag\b[^>]*w:val="([^"]*)"', head.split('<w:sdtContent', 1)[0])
                if tag and tag.group(1).upper().startswith('MENDELEY_'):
                    c0 = x.find('<w:sdtContent', s, m.start())
                    c0 = x.find('>', c0) + 1 if c0 >= 0 else m.start()
                    c1 = x.rfind('</w:sdtContent>', s, m.start())
                    out.append((s, m.end(), html.unescape(tag.group(1)), c0, c1 if c1 >= 0 else m.start()))
        else:
            stack.append(m.start())
    out.sort()
    return out


# ============================================================================ citations

class Item:
    def __init__(self, work):
        self.work = work
        self.locator = ''
        self.label = ''
        self.prefix = ''
        self.suffix = ''
        self.suppress_author = False
        self.author_only = False
        self.hidden = False
        self.exclude_year = False
        self.suppress_title = False   # Word's \t: no reference manager has it
        self.author_year = False


class Cite:
    def __init__(self, part, source):
        self.part = part
        self.source = source        # zotero, mendeley, mendeley-cite, endnote
        self.field = None
        self.sdt = None
        self.items = []
        self.props = {}
        self.n = 0


class Bib:
    def __init__(self, part, source, field=None, sdt=None, data=None):
        self.part, self.source, self.field, self.sdt, self.data = part, source, field, sdt, data or {}


class Work:
    def __init__(self, source):
        self.source = source
        self.csl = None             # CSL item (for EndNote sources: made from the record)
        self.en = None              # EndNote record view (EndNote sources)
        self.uris = []
        self.ident = None
        self.group = None
        self.occurrences = 0
        self.uncited = False        # a source in Word's source list that no citation cites

    def label(self):
        return csl_label(self.csl)


def csl_label(d):
    """Smith 2020 "Title" (for messages)."""
    d = d or {}
    names = csl_names(d, 'author') or csl_names(d, 'editor')
    who = display_name(names[0]).split(',')[0] if names else ''
    y = csl_date(d.get('issued'))
    year = str(y[0]) if y[0] else y[3]
    title = short(plain(d.get('title')), 60)
    return short(' '.join(x for x in (who, year, ('"%s"' % title) if title else "（无标题）") if x), 95)


def csl_json_from_instr(instr):
    i = instr.upper().find('CSL_CITATION')
    start = instr.find('{', i if i >= 0 else 0)
    if start < 0:
        return None
    dec = json.JSONDecoder(strict=False)
    try:
        return dec.raw_decode(instr, start)[0]
    except ValueError:
        end = instr.rfind('}')
        try:
            return json.loads(instr[start:end + 1], strict=False)
        except ValueError:
            return None


def decode_fld_data(b64):
    """base64 <w:fldData> (one string, or the pieces of a long one) -> text."""
    try:
        raw = b''.join(base64.b64decode(x + '=' * (-len(x) % 4)) for x in ([b64] if isinstance(b64, str) else b64))
    except (ValueError, TypeError):
        return ''
    if raw[:2] in (b'\xff\xfe', b'\xfe\xff') or raw[1:2] == b'\x00':
        txt = raw.decode('utf-16-le' if raw[1:2] == b'\x00' and raw[:2] not in (b'\xfe\xff',) else 'utf-16',
                         errors='replace')
    else:
        try:
            txt = raw.decode('utf-8-sig')
        except UnicodeDecodeError:
            txt = raw.decode('cp1252', errors='replace')
    return txt.replace('\x00', '')


def endnote_xml_from_field(f):
    """The <EndNote> payload of an EN.CITE field, as text. EndNote splits long data over several EN.CITE.DATA
    fields inside the citation field; their pieces are joined in order."""
    pieces = [c.data for c in f.children if c.data and classify(c.instr) == 'endnote-data']
    texts = []
    if pieces:
        texts.append(decode_fld_data(pieces))
    if f.data:
        texts.append(decode_fld_data(f.data))
    texts.append(f.instr)
    for t in texts:
        a = t.find('<EndNote')
        b = t.rfind('</EndNote>')
        if a >= 0 and b > a:
            return t[a:b + len('</EndNote>')]
    return ''


# ============================================================================ Word's own citations, Citavi

B_NAMESPACES = ('http://schemas.openxmlformats.org/officeDocument/2006/bibliography',
                'http://schemas.microsoft.com/office/word/2004/10/bibliography')
# Word's source types (References > Manage Sources) -> CSL types
WORD_SOURCE_TYPES = {
    'Book': 'book', 'BookSection': 'chapter', 'JournalArticle': 'article-journal',
    'ArticleInAPeriodical': 'article-magazine', 'ConferenceProceedings': 'paper-conference', 'Report': 'report',
    'SoundRecording': 'song', 'Performance': 'document', 'Art': 'graphic', 'DocumentFromInternetSite': 'webpage',
    'InternetSite': 'webpage', 'Film': 'motion_picture', 'Interview': 'interview', 'Patent': 'patent',
    'ElectronicSource': 'document', 'Case': 'legal_case', 'Misc': 'document',
}
# Word's roles -> CSL; Conductor and Counsel have no CSL variable and stay in the note ("Word Conductor: ...")
WORD_ROLES = {'Author': 'author', 'Editor': 'editor', 'Translator': 'translator', 'Compiler': 'editor',
              'BookAuthor': 'container-author', 'Composer': 'composer',
              'Performer': 'performer', 'ProducerName': 'producer', 'Director': 'director', 'Writer': 'script-writer',
              'Artist': 'author', 'Interviewee': 'author', 'Interviewer': 'interviewer', 'Inventor': 'author'}
WORD_CONTAINER = {'JournalArticle': 'JournalName', 'ArticleInAPeriodical': 'PeriodicalTitle', 'BookSection': 'BookTitle',
                  'ConferenceProceedings': 'ConferenceName', 'DocumentFromInternetSite': 'InternetSiteTitle',
                  'InternetSite': 'InternetSiteTitle', 'SoundRecording': 'AlbumTitle', 'Case': 'Reporter',
                  'Interview': 'BroadcastTitle'}
WORD_SKIP = {'Tag', 'SourceType', 'Guid', 'LCID', 'RefOrder', 'Author'}


def xml_text_from_bytes(raw):
    """Text of an XML part in any of the encodings Word uses, without its XML declaration."""
    if raw[:2] in (b'\xff\xfe', b'\xfe\xff'):
        t = raw.decode('utf-16')
    elif raw[:3] == b'\xef\xbb\xbf':
        t = raw[3:].decode('utf-8', 'replace')
    else:
        head = raw[:200].decode('ascii', 'replace')
        enc = re.search(r'encoding="([^"]+)"', head)
        try:
            t = raw.decode(enc.group(1) if enc else 'utf-8')
        except (LookupError, UnicodeDecodeError):
            t = raw.decode('utf-8', 'replace')
    return re.sub(r'^\s*<\?xml[^>]*\?>', '', t.lstrip('\ufeff'))


def _local(tag):
    return tag.rsplit('}', 1)[-1]


def read_word_sources(doc):
    """Word's source list stored in the document (customXml): {tag: CSL item}."""
    out = {}
    for n in doc.names:
        if not re.match(r'customXml/item\d*\.xml$', n):
            continue
        text = xml_text_from_bytes(doc.zip.read(n))
        if not any(ns in text[:3000] for ns in B_NAMESPACES):
            continue
        try:
            root = ET.fromstring(_BAD_XML_CHARS.sub(' ', text))
        except ET.ParseError:
            continue
        for src in root:
            if _local(src.tag) != 'Source':
                continue
            tag = ''.join(ch.text or '' for ch in src if _local(ch.tag) == 'Tag').strip()
            if tag and tag not in out:
                out[tag] = word_source_csl(src)
    return out


def word_source_csl(src):
    """One Word <b:Source> -> CSL item."""
    f, people = {}, {}
    for ch in src:
        name = _local(ch.tag)
        if name == 'Author':
            for role in ch:
                names = []
                for el in role.iter():
                    k = _local(el.tag)
                    if k == 'Person':
                        part = {_local(p.tag): clean(p.text) for p in el}
                        given = ' '.join(x for x in (part.get('First'), part.get('Middle')) if x)
                        if part.get('Last'):
                            names.append(dict({'family': part['Last']}, **({'given': given} if given else {})))
                        elif given:
                            names.append({'literal': given})
                    elif k == 'Corporate' and clean(el.text):
                        names.append({'literal': clean(el.text)})
                if names:
                    people[_local(role.tag)] = names
        elif len(ch) == 0 and clean(ch.text):
            f[name] = clean(ch.text)
    st = f.get('SourceType', 'Misc')
    d = {'type': WORD_SOURCE_TYPES.get(st, 'document')}
    used = set(WORD_SKIP)
    def take(var, *names):
        for n in names:
            if f.get(n) and var not in d:
                d[var] = f[n]
                used.add(n)
                return
    take('title', 'Title')
    take('title-short', 'ShortTitle')
    if st in WORD_CONTAINER:
        take('container-title', WORD_CONTAINER[st])
    take('container-title', 'PublicationTitle')
    take('volume', 'Volume')
    take('number-of-volumes', 'NumberVolumes')
    take('issue', 'Issue')
    take('page', 'Pages')
    take('edition', 'Edition')
    take('chapter-number', 'ChapterNumber')
    take('URL', 'URL')
    take('DOI', 'DOI')
    take('medium', 'Medium')
    take('version', 'Version')
    take('genre', 'ThesisType', 'Type')
    take('note', 'Comments')
    lcid = f.get('LCID', '')
    if re.fullmatch(r'\d+', lcid) and int(lcid):        # 0: "Default" in Word's Language list
        lang = locale.windows_locale.get(int(lcid))
        if lang:
            d['language'] = lang.replace('_', '-')
        else:
            used.discard('LCID')                          # an unknown code stays in the note
    if st == 'Case':
        take('authority', 'Court')
        take('number', 'CaseNumber', 'AbbreviatedCaseNumber')
    take('number', 'PatentNumber', 'RecordingNumber')
    take('publisher', 'Publisher', 'Institution', 'ProductionCompany', 'Broadcaster', 'Station', 'Theater',
         'Distributor')
    if f.get('StandardNumber'):
        # an ISSN, or a journal's two ("1234-5679, 2222-3333"), else an ISBN
        sn = f['StandardNumber']
        parts = [x for x in re.split(r'[,;\s]+', re.sub(r'(?i)\b(?:e-?)?issn:?', ' ', sn)) if x]
        issn = bool(parts) and all(re.fullmatch(r'\d{4}-?\d{3}[\dXx]', x) for x in parts)
        d['ISSN' if issn or (st in ('JournalArticle', 'ArticleInAPeriodical') and not looks_like_isbn(sn))
          else 'ISBN'] = sn
        used.add('StandardNumber')
    if st == 'Patent':
        take('authority', 'CountryRegion')            # the country (office) that granted it
    place = [f.get(k) for k in ('City', 'StateProvince', 'CountryRegion') if f.get(k) and k not in used]
    if place:
        d['publisher-place'] = ', '.join(place)
        used.update(('City', 'StateProvince', 'CountryRegion'))
    if st == 'Report' and re.search(r'thesis|dissertation|diplom|master|doctor|phd', d.get('genre', ''), re.I):
        d['type'] = 'thesis'
    if st == 'Performance':
        d.setdefault('genre', 'Performance')
    for ky, km, kd, var in (('Year', 'Month', 'Day', 'issued'),
                            ('YearAccessed', 'MonthAccessed', 'DayAccessed', 'accessed')):
        y, mo, da = f.get(ky), f.get(km), f.get(kd)
        if y or mo or da:
            if mo and re.fullmatch(r'\d{1,2}', mo):
                mo = MONTHS[int(mo) - 1] if 1 <= int(mo) <= 12 else ''
            dt = parse_en_date(y or '', ' '.join(x for x in (mo, da) if x))
            if dt:
                d[var] = dt
            used.update((ky, km, kd))
    if st == 'SoundRecording' and 'Author' not in people and 'Performer' in people:
        people = dict(people, Author=people.pop('Performer'))     # as CSL (and Zotero) name a recording's artist
    for role, names in people.items():
        var = WORD_ROLES.get(role)
        if var and var not in d:
            d[var] = names
        else:
            d.setdefault('_keep', []).append('%s: %s' % (role, '; '.join(display_name(n) for n in names)))
    keep = d.pop('_keep', []) + ['%s: %s' % (k, v) for k, v in f.items() if k not in used]
    if keep:
        d['note'] = '\n'.join(([d['note']] if d.get('note') else []) + ['Word ' + k for k in keep])
    return d


def word_citation_parts(instr):
    """CITATION Smi20 \\l 1033 \\p 25 \\m Lee19 \\n -> [(tag, {switch: value})] (one entry per source)."""
    toks = re.findall(r'"[^"]*"|\S+', clean(instr))
    out, i = [], 1
    cur = None
    while i < len(toks):
        t = toks[i]
        i += 1
        if t.startswith('\\') and len(t) > 1:
            sw, rest = t[1].lower(), t[2:]
            if sw in 'nyt' and not rest:
                if cur is not None:
                    cur[1][sw] = True
                continue
            if not rest and i < len(toks):
                rest = toks[i]
                i += 1
            rest = rest.strip('"')
            if sw == 'm':
                cur = (rest, {})
                out.append(cur)
            elif sw != 'l' and cur is not None:
                cur[1][sw] = rest
        elif cur is None:
            cur = (t.strip('"'), {})
            out.append(cur)
    return [c for c in out if c[0]]


# Citavi: the reference types (fields mean different things in some types)
CITAVI_TYPES = {
    'JournalArticle': 'article-journal', 'NewspaperArticle': 'article-newspaper', 'SpecialIssue': 'book',
    'Book': 'book', 'BookEdited': 'book', 'CollectedWorks': 'book', 'AudioBook': 'book', 'LegalCommentary': 'book',
    'Contribution': 'chapter', 'ContributionInLegalCommentary': 'chapter', 'ConferenceProceedings': 'book',
    'UnpublishedWork': 'manuscript', 'Manuscript': 'manuscript', 'ArchiveMaterial': 'manuscript',
    'PressRelease': 'report', 'NewsAgencyReport': 'report', 'Thesis': 'thesis', 'InternetDocument': 'webpage',
    'CourtDecision': 'legal_case', 'StatuteOrRegulation': 'legislation', 'Standard': 'standard', 'Patent': 'patent',
    'Movie': 'motion_picture', 'AudioOrVideoDocument': 'motion_picture', 'Broadcast': 'broadcast',
    'RadioPlay': 'broadcast', 'MusicAlbum': 'song', 'MusicTrack': 'song', 'ComputerProgram': 'software',
    'Software': 'software', 'Map': 'map', 'PersonalCommunication': 'personal_communication',
    'InterviewMaterial': 'interview', 'Lecture': 'speech', 'File': 'document', 'Unknown': 'document',
}
CITAVI_LOCATOR = {0: 'page', 1: 'column', 2: 'section', 3: 'paragraph'}
# fields that carry no bibliographic data, or that the mapping below handles
CITAVI_SKIP = {
    '$id', '$type', 'Id', 'CreatedBy', 'CreatedOn', 'ModifiedBy', 'ModifiedOn', 'Project', 'StaticIds',
    'CitationKey', 'CitationKeyUpdateType', 'Protected', 'HasLabel1', 'HasLabel2', 'AbstractComplexity',
    'AbstractSourceTextFormat', 'EvaluationComplexity', 'EvaluationSourceTextFormat', 'TableOfContentsComplexity',
    'TableOfContentsSourceTextFormat', 'Rating', 'ReferenceType', 'Locations', 'Quotations', 'Tasks',
    'SequenceNumber', 'ShortTitle', 'ShortTitleUpdateType', 'SourceOfBibliographicInformation', 'YearResolved',
    'Periodical', 'ParentReference', 'Authors', 'Editors', 'Collaborators', 'Organizations', 'Publishers',
    'Keywords', 'Title', 'Subtitle', 'TitleSupplement', 'Year', 'Date', 'AccessDate', 'Volume', 'Number',
    'NumberOfVolumes', 'Edition', 'PageRange', 'PageCount', 'PlaceOfPublication', 'Isbn', 'Doi', 'PubMedId',
    'PmcId', 'OnlineAddress', 'Abstract', 'Language', 'LanguageCode', 'SeriesTitle', 'BibTeXKey', 'Notes',
    'Groups', 'Categories', 'Evaluation', 'TableOfContents', 'CoverPath', 'Price', 'StorageMedium',
}


class CitaviData:
    """A decoded Citavi placeholder, with Newtonsoft "$ref" links resolved on access."""

    def __init__(self, obj):
        self.root, self.ids = obj, {}
        stack = [obj]
        while stack:
            o = stack.pop()
            if isinstance(o, dict):
                if '$id' in o:
                    self.ids[str(o['$id'])] = o
                stack.extend(o.values())
            elif isinstance(o, list):
                stack.extend(o)

    def r(self, v):
        if isinstance(v, dict) and '$ref' in v:
            return self.ids.get(str(v['$ref']), {})
        return v

    def get(self, o, k):
        o = self.r(o)
        return self.r(o.get(k)) if isinstance(o, dict) else None

    def text(self, o, k):
        v = self.get(o, k)
        return clean(str(v)) if isinstance(v, (str, int, float)) and not isinstance(v, bool) else ''

    def obj(self, o, k):
        v = self.get(o, k)
        return v if isinstance(v, dict) and v else None

    def items(self, o, k):
        v = self.get(o, k)
        return [x for x in (self.r(y) for y in v) if isinstance(x, dict)] if isinstance(v, list) else []


def citavi_payload(instr):
    """The JSON of an ADDIN CitaviPlaceholder field (base64 in the field code), or None."""
    squeezed = re.sub(r'\s+', '', instr)
    for cand in sorted(re.findall(r'[A-Za-z0-9+/]{24,}={0,2}', squeezed), key=len, reverse=True):
        try:
            raw = base64.b64decode(cand + '=' * (-len(cand) % 4))
            obj = json.loads(raw.decode('utf-8-sig'), strict=False)
        except (ValueError, TypeError, UnicodeDecodeError):
            continue
        if isinstance(obj, dict):
            return obj
    j = instr.find('{"')
    if j >= 0:
        try:
            obj = json.JSONDecoder(strict=False).raw_decode(instr, j)[0]
            return obj if isinstance(obj, dict) else None
        except ValueError:
            pass
    return None


def citavi_date(year, date):
    """Citavi's Year and Date texts ("15.03.2023", "2023-03-15", "March 2023") -> CSL date."""
    t = clean(date)
    m = re.fullmatch(r'(\d{1,2})\.\s*(\d{1,2})\.\s*(\d{4})', t)
    if m:
        y, mo, da = int(m.group(3)), int(m.group(2)), int(m.group(1))
        if (not year or str(y) in year) and 1 <= mo <= 12 and 1 <= da <= 31:
            return {'date-parts': [[y, mo, da]]}
        t = ''
    ydig = re.search(r'\d{4}', year or '')
    if t and ydig and ydig.group(0) not in t:
        t = ''                     # a date of another year (e.g. "last updated"): keep only the year
    return parse_en_date(year or '', t)


def citavi_names(D, lst):
    out = []
    lst = D.r(lst)
    for p in lst if isinstance(lst, list) else []:
        p = D.r(p)
        if not isinstance(p, dict):
            continue
        last, first, middle = D.text(p, 'LastName'), D.text(p, 'FirstName'), D.text(p, 'MiddleName')
        given = ' '.join(x for x in (first, middle) if x)
        if last and given:
            n = {'family': last, 'given': given}
            if D.text(p, 'Prefix'):
                n['non-dropping-particle'] = D.text(p, 'Prefix')
            if D.text(p, 'Suffix'):
                n['suffix'] = D.text(p, 'Suffix')
            out.append(n)
        elif last or given:
            out.append({'literal': last or given})
    return out


def citavi_csl(D, ref):
    """A Citavi Reference -> CSL item. Data with no CSL place is kept in the note as "Citavi Field: value"."""
    ref = D.r(ref)
    if not isinstance(ref, dict):
        ref = {}
    rt = D.text(ref, 'ReferenceType') or 'Unknown'
    parent = D.obj(ref, 'ParentReference')
    ptype = D.text(parent, 'ReferenceType') if parent else ''
    t = CITAVI_TYPES.get(rt, 'document')
    if rt in ('Contribution', 'ContributionInLegalCommentary') and ptype == 'ConferenceProceedings':
        t = 'paper-conference'
    elif rt == 'Contribution' and ptype == 'SpecialIssue':
        t = 'article-journal'
    d = {'type': t}
    keep = []
    title = D.text(ref, 'Title')
    sub = D.text(ref, 'Subtitle')
    if sub and rt != 'Patent':
        title = '%s: %s' % (title, sub) if title else sub
    elif sub:
        d['genre'] = sub                               # a patent's Subtitle is its type
    if title:
        d['title'] = title
    supp = D.text(ref, 'TitleSupplement')
    if supp:
        if rt == 'Thesis':
            d['genre'] = supp                          # e.g. "Dissertation"
        else:
            keep.append('TitleSupplement: ' + supp)
    authors = citavi_names(D, D.get(ref, 'Authors'))
    editors = citavi_names(D, D.get(ref, 'Editors'))
    collab = citavi_names(D, D.get(ref, 'Collaborators'))
    orgs = citavi_names(D, D.get(ref, 'Organizations'))
    if rt == 'InterviewMaterial':
        authors, d['interviewer'] = collab, authors            # Authors = interviewer, Collaborators = interviewee
        collab = []
    elif rt == 'PersonalCommunication' and collab:
        d['recipient'] = collab
        collab = []
    elif rt == 'Patent' and editors:
        keep.append('Assignee: ' + '; '.join(display_name(n) for n in editors))
        editors = []
    elif rt in ('Movie', 'AudioOrVideoDocument', 'Broadcast') and authors:
        d['director'], authors = authors, []
    if authors:
        d['author'] = authors
    if editors:
        d['editor'] = editors
    if collab:
        d['contributor'] = collab
    if orgs:
        if rt == 'Thesis':
            d['publisher'] = '; '.join(display_name(n) for n in orgs)
        elif rt in ('CourtDecision', 'StatuteOrRegulation', 'Standard'):
            d['authority'] = '; '.join(display_name(n) for n in orgs)
        elif not authors and rt not in ('Movie', 'Broadcast', 'AudioOrVideoDocument'):
            d['author'] = orgs
        else:
            keep.append('Organizations: ' + '; '.join(display_name(n) for n in orgs))
    per = D.obj(ref, 'Periodical')
    if per:
        if D.text(per, 'Name'):
            d['container-title'] = D.text(per, 'Name')
        ab = D.text(per, 'StandardAbbreviation') or D.text(per, 'UserAbbreviation1')
        if ab:
            d['container-title-short'] = ab
        if D.text(per, 'Issn') or D.text(per, 'Eissn'):
            d['ISSN'] = D.text(per, 'Issn') or D.text(per, 'Eissn')
    if parent:
        ptitle = D.text(parent, 'Title')
        if D.text(parent, 'Subtitle'):
            ptitle = '%s: %s' % (ptitle, D.text(parent, 'Subtitle')) if ptitle else D.text(parent, 'Subtitle')
        pper = D.obj(parent, 'Periodical')
        if ptype == 'SpecialIssue' and pper and D.text(pper, 'Name'):
            d.setdefault('container-title', D.text(pper, 'Name'))
            if ptitle:
                keep.append('Special issue: ' + ptitle)
        elif ptitle:
            d['container-title'] = ptitle
        if 'editor' not in d and citavi_names(D, D.get(parent, 'Editors')):
            d['editor'] = citavi_names(D, D.get(parent, 'Editors'))
        if citavi_names(D, D.get(parent, 'Authors')) and rt == 'Contribution' and ptype == 'Book':
            d['container-author'] = citavi_names(D, D.get(parent, 'Authors'))
        if ptype == 'ConferenceProceedings':
            if D.text(parent, 'SpecificField7'):
                d['event-title'] = D.text(parent, 'SpecificField7')
            if D.text(parent, 'SpecificField1'):
                d['event-place'] = D.text(parent, 'SpecificField1')
        for var, k in (('publisher-place', 'PlaceOfPublication'), ('volume', 'Volume'), ('edition', 'Edition'),
                       ('ISBN', 'Isbn'), ('number-of-volumes', 'NumberOfVolumes')):
            if D.text(parent, k):
                d.setdefault(var, D.text(parent, k))
        pubs = [D.text(p, 'Name') for p in D.items(parent, 'Publishers') if D.text(p, 'Name')]
        if pubs:
            d.setdefault('publisher', '; '.join(pubs))
        ser = D.obj(parent, 'SeriesTitle')
        if ser and D.text(ser, 'Name'):
            d.setdefault('collection-title', D.text(ser, 'Name'))
        year, date = D.text(ref, 'Year') or D.text(parent, 'Year'), D.text(ref, 'Date') or D.text(parent, 'Date')
    else:
        year, date = D.text(ref, 'Year'), D.text(ref, 'Date')
    if year or date:
        dt = citavi_date(year, date)
        if dt:
            d['issued'] = dt
    if D.text(ref, 'AccessDate'):
        acc = citavi_date('', D.text(ref, 'AccessDate'))
        if acc and 'date-parts' in acc:
            d['accessed'] = acc
    vol, num, nvol = D.text(ref, 'Volume'), D.text(ref, 'Number'), D.text(ref, 'NumberOfVolumes')
    if vol:
        if rt == 'Broadcast':
            d['number'] = vol                              # the episode
        else:
            d['volume'] = vol
    if num:
        if rt == 'JournalArticle':
            d['issue'] = num
        elif rt == 'Map':
            d['scale'] = num
        elif rt in ('Book', 'BookEdited', 'CollectedWorks', 'ConferenceProceedings'):
            d['collection-number'] = num
        else:
            d['number'] = num
    pr = D.get(ref, 'PageRange')
    pr = pr if isinstance(pr, (dict, str)) else None
    pages = ''
    if isinstance(pr, dict):
        pages = D.text(pr, 'OriginalString')
    elif isinstance(pr, str):
        os_ = re.findall(r'<os>(.*?)</os>', pr, re.S)
        pages = clean(html.unescape(os_[-1])) if os_ else clean(pr if '<' not in pr else '')
    if pages:
        d['page'] = pages
    if nvol:
        if rt == 'JournalArticle':
            if 'page' in d:
                keep.append('Article number: ' + nvol)
            else:
                d['page'] = nvol                           # an article number is cited like a page
        elif rt == 'RadioPlay':
            d['number'] = nvol
        else:
            d['number-of-volumes'] = nvol
    if D.text(ref, 'PageCount'):
        d['number-of-pages'] = D.text(ref, 'PageCount')
    for var, k in (('edition', 'Edition'), ('publisher-place', 'PlaceOfPublication'), ('ISBN', 'Isbn'),
                   ('DOI', 'Doi'), ('PMID', 'PubMedId'), ('PMCID', 'PmcId'), ('URL', 'OnlineAddress'),
                   ('abstract', 'Abstract'), ('citation-key', 'BibTeXKey')):
        if D.text(ref, k):
            d[var] = D.text(ref, k)
    lang = D.text(ref, 'LanguageCode') or D.text(ref, 'Language')
    if lang:
        d['language'] = lang
    pubs = [D.text(p, 'Name') for p in D.items(ref, 'Publishers') if D.text(p, 'Name')]
    if pubs:
        d['publisher'] = '; '.join(pubs)
    ser = D.obj(ref, 'SeriesTitle')
    if ser and D.text(ser, 'Name'):
        d['collection-title'] = D.text(ser, 'Name')
    kw = [D.text(k, 'Name') for k in D.items(ref, 'Keywords') if D.text(k, 'Name')]
    if kw:
        d['keyword'] = ', '.join(kw)
    if 'URL' not in d or 'DOI' not in d:
        for loc in D.items(ref, 'Locations'):
            uri = D.text(D.obj(loc, 'Address'), 'UriString') or D.text(D.obj(loc, 'Address'), 'OriginalString')
            mdoi = re.match(r'https?://(?:dx\.)?doi\.org/(10\.\S+)$', uri)
            if mdoi and 'DOI' not in d:
                d['DOI'] = mdoi.group(1)
            elif uri.startswith(('http://', 'https://')) and not mdoi and 'URL' not in d:
                d['URL'] = uri
    spec = {('ConferenceProceedings', 'SpecificField1'): 'event-place',
            ('ConferenceProceedings', 'SpecificField7'): 'event-title',
            ('Patent', 'SpecificField1'): 'publisher-place', ('Patent', 'SpecificField5'): 'call-number',
            ('Software', 'SpecificField4'): 'version', ('ComputerProgram', 'SpecificField4'): 'version',
            ('Movie', 'SpecificField2'): 'dimensions', ('Broadcast', 'SpecificField2'): 'dimensions'}
    for k in sorted(k for k in ref if k.startswith('SpecificField')):
        v = D.text(ref, k)
        if v and (rt, k) in spec and spec[(rt, k)] not in d:
            d[spec[(rt, k)]] = v
        elif v:
            keep.append('%s: %s' % (k, v))
    for k, v in sorted(ref.items()):
        if k in CITAVI_SKIP or k.startswith('SpecificField'):
            continue
        v = D.r(v)
        if isinstance(v, (str, int, float)) and not isinstance(v, bool) and clean(str(v)):
            keep.append('%s: %s' % (k, clean(str(v))))
        elif isinstance(v, list):
            names = [D.text(x, 'Name') for x in v if isinstance(D.r(x), dict) and D.text(x, 'Name')]
            if names:
                keep.append('%s: %s' % (k, '; '.join(names)))
    note = D.text(ref, 'Notes')
    lines = ([note] if note else []) + ['Citavi ' + k for k in keep]
    if rt not in CITAVI_TYPES or (t == 'document' and rt != 'Unknown'):
        lines.append('Citavi reference type: ' + rt)
    if lines:
        d['note'] = '\n'.join(lines)
    return d


class Reader:
    """Finds every citation and bibliography in the document."""

    def __init__(self, doc):
        self.doc = doc
        self.cites = []
        self.bibs = []
        self.blocked = []      # (part, kind) of citations in parts that cannot be converted
        self.others = {}       # unsupported managers -> count
        self.problems = []
        self.notes = []
        self.works_by_uri = {}
        self.works_by_ident = {}
        self.works = []
        self._pending = None   # the citation being read
        self.fields = {}       # part -> list of fields
        self.word_sources = None
        citavi = []
        for part, ok in doc.story_parts():
            x = doc.read(part)
            if not any(k in x for k in ('ADDIN', 'MENDELEY_', 'ZOTERO', 'CITATION', 'BIBLIOGRAPHY')):
                continue
            fields, damage, open_fields = scan_fields(x)
            self.fields[part] = fields
            for m in re.finditer(r'<w:delInstrText\b[^>]*>(.*?)</w:delInstrText>', x, re.S):
                k = classify(html.unescape(m.group(1)))
                if k and not k.startswith('other:'):
                    self.problem(k, "%s 中有一条已删除的引文仍作为修订保留。在 Word 中接受或拒绝所有修订（审阅 > 接受），保存后再运行。" % part)
                    break
            for f in open_fields:
                k = classify(f.instr)
                if k and not k.startswith('other:'):
                    self.problem(k, "%s 中有一个引文域已损坏（没有结尾）。在 Word 中打开文档，按两次 Alt+F9，保存后再运行。" % part)
            for f in fields:
                kind = classify(f.instr)
                if not kind or kind == 'endnote-data':
                    continue
                if kind.startswith('other:'):
                    self.others[kind[6:]] = self.others.get(kind[6:], 0) + 1
                    continue
                if not ok:
                    self.blocked.append((part, kind))
                    continue
                if kind == 'zotero-temp':
                    self.problem('zotero', "文档中有一条未完成的 Zotero 引文（ZOTERO_TEMP）。可能的原因：插入引文时 Word 或 Zotero 被关闭，或 Zotero 插件停止了。做法：在 Word 中打开文档，点 Zotero > Refresh（或删除这条引文后重新插入），保存后再运行。")
                elif kind in ('zotero', 'mendeley'):
                    self._csl_cite(part, f, kind)
                elif kind == 'endnote':
                    self._endnote_cite(part, f)
                elif kind == 'word':
                    self._word_cite(part, f)
                elif kind == 'citavi':
                    citavi.append((part, f))
                elif kind.endswith('-bibl'):
                    data = {}
                    if kind == 'zotero-bibl':
                        js = f.instr.find('{')
                        if js >= 0:
                            try:
                                data = json.JSONDecoder(strict=False).raw_decode(f.instr, js)[0]
                            except ValueError:
                                data = {}
                    box = enclosing_bib_sdt(x, f) if kind in ('citavi-bibl', 'word-bibl') else None
                    if box:
                        self.bibs.append(Bib(part, kind[:-5], sdt=box))
                    else:
                        self.bibs.append(Bib(part, kind[:-5], field=f, data=data if isinstance(data, dict) else {}))
            if 'MENDELEY_' in x:
                for sdt in scan_sdts(x):
                    tag = sdt[2]
                    if not ok:
                        self.blocked.append((part, 'mendeley-cite'))
                    elif tag.upper().startswith('MENDELEY_CITATION'):
                        self._mendeley_cite(part, sdt)
                    elif tag.upper().startswith('MENDELEY_BIBLIOGRAPHY'):
                        self.bibs.append(Bib(part, 'mendeley-cite', sdt=sdt))
        if citavi:
            self._citavi_cites(citavi)
        self.cites.sort(key=lambda c: (c.part != doc.main, c.part, (c.field.start if c.field else c.sdt[0])))
        self._pending = None
        for i, c in enumerate(self.cites, 1):
            c.n = i

    def problem(self, source, msg):
        self.problems.append((source.split('-')[0], msg))

    # ---- works
    def _work_for(self, source, uris, ident):
        uris = [u for u in uris if isinstance(u, str) and u]
        found = [self.works_by_uri[u] for u in uris if u in self.works_by_uri]
        if ident and ident in self.works_by_ident:
            found.append(self.works_by_ident[ident])
        w = found[0] if found else None
        merged = [w]
        for other in found[1:]:
            if not any(other is m for m in merged):     # one work can be found through several addresses
                self._merge(w, other)
                merged.append(other)
        if w is None:
            w = Work(source)
            w.ident = ident
            self.works.append(w)
        for u in uris:
            if u not in w.uris:
                w.uris.append(u)
            self.works_by_uri[u] = w
        if ident:
            self.works_by_ident[ident] = w
        return w

    def _merge(self, keep, gone):
        for u in gone.uris:
            if u not in keep.uris:
                keep.uris.append(u)
            self.works_by_uri[u] = keep
        for k, w in list(self.works_by_ident.items()):
            if w is gone:
                self.works_by_ident[k] = keep
        if keep.csl is None:
            keep.csl, keep.en = gone.csl, gone.en
        keep.occurrences += gone.occurrences
        for c in self.cites + ([self._pending] if self._pending else []):
            for it in c.items:
                if it.work is gone:
                    it.work = keep
        self.works.remove(gone)

    def _csl_items(self, c, obj, source, where):
        self._pending = c
        if not isinstance(obj, dict):
            self.problem(source, "%s：无法读取引文数据。" % where)
            return
        if 'citationItems' not in obj and any(k.isupper() and k.upper() == 'CITATIONITEMS' for k in obj):
            self.problem(source, "%s：这条引文被 Word 的“全部大写”格式损坏。请在插入它的那台电脑的 Word 中点 Zotero > Refresh，保存后再运行。" % where)
            return
        items = obj.get('citationItems')
        if not isinstance(items, list) or not items:
            self.problem(source, "%s：引文中没有文献。" % where)
            return
        c.props = dict(obj.get('properties') or {})
        men = obj.get('mendeley') if isinstance(obj.get('mendeley'), dict) else {}
        if men and not c.props.get('plainCitation'):
            c.props['plainCitation'] = men.get('plainTextFormattedCitation', '')
        if men.get('manualFormatting'):                       # Mendeley Desktop: edited by hand
            c.props['dontUpdate'] = True
            c.props['plainCitation'] = men['manualFormatting']
        mo = obj.get('manualOverride') if isinstance(obj.get('manualOverride'), dict) else {}
        if mo.get('isManuallyOverridden'):                     # Mendeley Cite: edited by hand
            c.props['dontUpdate'] = True
            c.props['plainCitation'] = mo.get('manualOverrideText') or ''
        for ci in items:
            if not isinstance(ci, dict):
                continue
            uris = ci.get('uris') or ci.get('uri') or []
            if isinstance(uris, str):
                uris = [uris]
            ident = ('mendeley-cite', str(ci.get('id'))) if source == 'mendeley-cite' and ci.get('id') else None
            w = self._work_for(source, uris, ident)
            d = ci.get('itemData')
            if isinstance(d, dict) and d and source in ('mendeley', 'mendeley-cite'):
                d = from_mendeley_csl(d, desktop=source == 'mendeley')
            if isinstance(d, dict) and d and (w.csl is None or len(d) > len(w.csl)):
                w.csl = d
            w.occurrences += 1
            it = Item(w)
            it.locator = clean(ci.get('locator'))
            it.label = clean(ci.get('label'))
            it.prefix = ci.get('prefix') or ''
            it.suffix = ci.get('suffix') or ''
            it.suppress_author = bool(ci.get('suppress-author'))
            it.author_only = bool(ci.get('author-only'))
            c.items.append(it)

    def _csl_cite(self, part, f, kind):
        c = Cite(part, kind)
        c.field = f
        where = "%s中的引文" % ("正文" if part == self.doc.main else part)
        obj = csl_json_from_instr(f.instr)
        if obj is None:
            self.problem(kind, "%s没有可读的引文数据（很旧的 Zotero 格式？）。在 Word 中点 Zotero > Refresh，保存后再运行。" % where)
            return
        self._csl_items(c, obj, kind, where)
        if c.items:
            self.cites.append(c)

    def _mendeley_cite(self, part, sdt):
        c = Cite(part, 'mendeley-cite')
        c.sdt = sdt
        obj = mendeley_tag_obj(sdt[2])
        if obj is None:
            self.problem('mendeley', "%s 中有一条 Mendeley Cite 引文无法解码。" % part)
            return
        self._csl_items(c, obj, 'mendeley-cite', "Mendeley Cite 引文")
        if c.items:
            self.cites.append(c)

    def _word_cite(self, part, f):
        if self.word_sources is None:
            self.word_sources = read_word_sources(self.doc)
        c = Cite(part, 'word')
        c.field = f
        self._pending = c
        for tag, sw in word_citation_parts(f.instr):
            d = self.word_sources.get(tag)
            if d is None:
                self.problem('word', "%s 中有一条引文指向源“%s”，但它不在文档的源列表中。在 Word 中：引用 > 管理源，把它复制到“当前列表”，保存后再运行。" % (part, tag))
                continue
            w = self._work_for('word', [], ('word', tag))
            if w.csl is None:
                w.csl = d
            w.occurrences += 1
            it = Item(w)
            if sw.get('p') and sw.get('v'):
                # one locator per reference elsewhere: "vol. 3, p. 25" keeps both, in Word's order
                it.locator, it.label = '%s, %s %s' % (sw['v'], 'pp.' if re.search(r'[-\u2013,]', sw['p'])
                                                      else 'p.', sw['p']), 'volume'
            elif sw.get('p'):
                it.locator, it.label = sw['p'], 'page'
            elif sw.get('v'):
                it.locator, it.label = sw['v'], 'volume'
            it.prefix = sw.get('f', '')
            it.suffix = sw.get('s', '')
            it.suppress_author = bool(sw.get('n'))
            it.exclude_year = bool(sw.get('y'))
            it.suppress_title = bool(sw.get('t')) and not (it.suppress_author and not it.exclude_year)
            c.items.append(it)
        if c.items:
            self.cites.append(c)

    def _citavi_cites(self, found):
        decoded, refs = [], {}
        for part, f in found:
            obj = citavi_payload(f.instr)
            if obj is None:
                self.problem('citavi', "%s 中有一条 Citavi 引文无法解码。" % part)
                continue
            D = CitaviData(obj)
            decoded.append((part, f, D))
            for e in D.items(obj, 'Entries'):
                ref = D.get(e, 'Reference')
                if isinstance(ref, dict) and ref:
                    refs.setdefault(D.text(ref, 'Id') or D.text(e, 'ReferenceId'), (D, ref))
        for part, f, D in decoded:
            c = Cite(part, 'citavi')
            c.field = f
            self._pending = c
            c.props['plainCitation'] = D.text(D.root, 'Text')
            for e in D.items(D.root, 'Entries'):
                ref = D.get(e, 'Reference')
                rid = (D.text(ref, 'Id') if isinstance(ref, dict) else '') or D.text(e, 'ReferenceId')
                if not (isinstance(ref, dict) and ref) and rid in refs:
                    RD, ref = refs[rid]
                else:
                    RD = D
                if not isinstance(ref, dict) or not ref:
                    self.problem('citavi', "%s 中有一条 Citavi 引文不含文献数据。在 Word 的 Citavi 选项卡上确认已打开“save reference data in the document”，刷新并保存后再运行。" % part)
                    continue
                w = self._work_for('citavi', [], ('citavi', rid) if rid else None)
                if w.csl is None:
                    w.csl = citavi_csl(RD, ref)
                w.occurrences += 1
                it = Item(w)
                pr = D.obj(e, 'PageRange')
                if pr and D.text(pr, 'OriginalString'):
                    it.locator = D.text(pr, 'OriginalString')
                    nt = D.get(pr, 'NumberingType')
                    it.label = CITAVI_LOCATOR.get(nt if isinstance(nt, int) else 0, '')
                it.prefix = D.text(e, 'Prefix')
                it.suffix = D.text(e, 'Suffix')
                it.hidden = D.text(e, 'BibliographyEntry').lower() == '/bibonly'
                c.items.append(it)
            if c.items:
                self.cites.append(c)

    def _endnote_cite(self, part, f):
        c = Cite(part, 'endnote')
        c.field = f
        xml = endnote_xml_from_field(f)
        if not xml:
            self.problem('endnote', "%s 中有一条 EndNote 引文不含文献数据。在 Word 中全选，用 EndNote > Convert Citations and Bibliography > Convert to Unformatted Citations，再点 Update Citations and Bibliography，保存后再运行。" % part)
            return
        try:
            root = ET.fromstring(_BAD_XML_CHARS.sub(' ', xml))
        except ET.ParseError as e:
            self.problem('endnote', "%s 中有一条 EndNote 引文无法读取（%s）。" % (part, e))
            return
        shown = [''.join(d.itertext()) for d in root.iter('DisplayText')]
        if shown and shown[0]:
            c.props['plainCitation'] = shown[0]
        for cite in root.iter('Cite'):
            rec = cite.find('record')
            if rec is None:
                self.problem('endnote', "有一条 EndNote 引文（%s，%s）不含文献数据。"
                                        % (el_text(cite.find('Author')), el_text(cite.find('Year'))))
                continue
            v = en_view_from_element(rec, keep_abstract=True)
            ident = ('endnote', v['dbid'] or v['db'], v['rec']) if v['rec'] else None
            w = self._work_for('endnote', [], ident)
            if w.en is None:
                w.en = v
                w.csl = en_view_to_csl(v)
            w.occurrences += 1
            it = Item(w)
            it.locator = el_text(cite.find('Pages'))
            it.label = 'page' if it.locator else ''
            it.prefix = ''.join(cite.find('Prefix').itertext()) if cite.find('Prefix') is not None else ''
            it.suffix = ''.join(cite.find('Suffix').itertext()) if cite.find('Suffix') is not None else ''
            it.suppress_author = cite.get('ExcludeAuth') == '1'
            it.exclude_year = cite.get('ExcludeYear') == '1'
            it.hidden = cite.get('Hidden') == '1'
            it.author_year = cite.get('AuthorYear') == '1'
            c.items.append(it)
        if c.items:
            self.cites.append(c)


def group_works(works):
    """Works that are the same reference (cited through two libraries, say) share a group."""
    parent = {id(w): w for w in works}

    def find(w):
        while parent[id(w)] is not w:
            parent[id(w)] = parent[id(parent[id(w)])]
            w = parent[id(w)]
        return w

    def same(w, r, w2, r2, by_url=False):
        if not titles_compatible(r.title, r2.title) or not same_family(r.family, r2.family):
            return False
        if by_url and r.year and r2.year and r.year != r2.year:
            return False
        if r.type != r2.type:
            # one reference manager gives one work one type; across managers the types may differ (a data set
            # that Mendeley keeps as Generic, a report that EndNote has as a web page), but not in kind
            if w.source == w2.source or not kinds_compatible(r.type, r2.type):
                return False
        return conflicts(r, r2) < 2 and not blocked(r, r2)

    seen, members = {}, {}
    for w in works:
        r = Ref.from_csl(w.csl or {})
        members[id(w)] = [r]
        if r.doi:
            keys = [('doi', r.doi)]
        else:
            keys = ([('ty', r.title, r.year)] if r.title and r.year else []) + [('url', u) for u in sorted(r.urls)]
        for k in keys:
            for w2, r2 in seen.get(k, []):
                if not ((k[0] == 'doi' and titles_compatible(r.title, r2.title))
                        or (k[0] != 'doi' and same(w, r, w2, r2, by_url=k[0] == 'url'))):
                    continue
                a, b = find(w2), find(w)
                if a is b:
                    break
                # not through a third one: two e-mails of other days are not one because a third has no day
                if not any(blocked(x, y) for x in members[id(a)] for y in members[id(b)]):
                    parent[id(b)] = a
                    members[id(a)] += members.pop(id(b))
                    break
            seen.setdefault(k, []).append((w, r))
    groups = {}
    for w in works:
        groups.setdefault(id(find(w)), []).append(w)
    out, keys = [], set()
    for members in groups.values():
        g = Group(members)
        n = 1
        while g.key in keys:                 # keep import markers unique
            n += 1
            g.key = key12('%s#%d' % (g.ident, n))
        keys.add(g.key)
        for w in members:
            w.group = g
        out.append(g)
    return out


class Group:
    def __init__(self, works):
        self.works = works
        self.csl = max((w.csl or {} for w in works), key=len)
        r = Ref.from_csl(self.csl)
        ident = ('doi:%s|%s' % (r.doi, r.title)) if r.doi else (min(u for w in works for u in w.uris)
                                                               if any(w.uris for w in works) else None)
        if not ident:
            en = next((w for w in works if w.en), None)
            ident = ('en:%s:%s' % (en.en['dbid'] or en.en['db'], en.en['rec'])) if en else \
                'ty:%s|%s|%s|%s|%s|%s' % (r.title, r.year, r.family, r.container, r.volume, r.page1)
            more = '|'.join(x for x in (r.number, r.version, r.edition, r.authority,
                                        '%s-%s' % (r.month, r.day) if r.month else '') if x)
            if more and not en:
                ident += '|' + more         # two e-mails of one subject and year, two data set versions ...
        self.ident = ident
        self.key = key12(ident)
        self.record = None           # matched target record (EndNote view, or Zotero CSL item)
        self.how = ''
        self.from_db = False         # record found in Zotero's database (only its address is used)
        self.n = 0
        self.en_recs = []            # record numbers of EndNote citations of it already in the document
        self.zuris = []              # Zotero links of Zotero citations of it already in the document
        self.uncited = all(getattr(w, 'uncited', False) for w in works)    # only in Word's source list, not cited

    def label(self):
        return self.works[0].label()


# ============================================================================ matching

class Ref:
    """The parts of a reference used to find it in a library."""
    __slots__ = ('doi', 'title', 'year', 'family', 'urls', 'marker', 'type', 'rec', 'obj', 'container',
                 'container_alt', 'volume', 'page1', 'ctype', 'number', 'version', 'edition', 'authority', 'month',
                 'day')

    def set_identity(self, d):
        """What tells apart works of one title and year: CSL type, number, version, edition, court or issuing
        body, and month and day."""
        self.ctype = d.get('type') or ''
        self.number = norm_number(csl_text(d, 'number'))
        self.version = norm_version(csl_text(d, 'version'))
        self.edition = norm_edition(csl_text(d, 'edition'))
        self.authority = norm_title(csl_text(d, 'authority'))
        _, m, dd, _ = csl_date(d.get('issued'))
        self.month, self.day = m or 0, dd or 0

    @classmethod
    def from_csl(cls, d, obj=None):
        r = cls()
        r.obj = obj
        r.set_identity(d)
        r.doi = norm_doi(d.get('DOI')) or doi_from_url(d.get('URL') or '')
        if not r.doi and isinstance(d.get('note'), str):
            m = re.search(r'^\s*DOI:\s*(\S+)', d['note'], re.I | re.M)
            r.doi = norm_doi(m.group(1)) if m else ''
        r.title = norm_title(d.get('title'))
        y, _, _, lit = csl_date(d.get('issued'))
        r.year = str(y) if y is not None else lit.lower()
        names = csl_names(d, 'author') or csl_names(d, 'editor')
        r.family = fold(display_name(names[0]).split(',')[0]) if names else ''
        r.urls = {norm_url(d.get('URL'))} - {''}
        r.container = norm_title(d.get('container-title'))
        r.container_alt = norm_title(d.get('container-title-short') or d.get('journalAbbreviation'))
        r.volume = clean(d.get('volume')).lower()
        r.page1 = first_page(d.get('page'))
        note = d.get('note') if isinstance(d.get('note'), str) else ''
        m = MARKER_RE.search(note)
        r.marker = m.group(1) if m else ''
        r.type = d.get('type') or ''
        r.rec = str(d.get('id') or '')
        return r

    @classmethod
    def from_en(cls, v):
        r = cls()
        r.obj = v
        d = en_view_to_csl(v)        # the fields as a document's citation would have them (a Web Page's Volume
        r.set_identity(d)            # is its access year, a TV episode's Title its series ...)
        r.doi = norm_doi(v.get('electronic-resource-num'))
        if not r.doi:
            r.doi = next((doi_from_url(u) for u in v.get('urls') or [] if doi_from_url(u)), '')
        r.title = norm_title(d.get('title') or v.get('title'))
        m = re.search(r'\d{4}', v.get('year') or '')
        r.year = m.group(0) if m else clean(v.get('year')).lower()
        first = (v.get('authors') or v.get('secondary-authors') or [''])[0]
        p = parse_en_name(first) or {}
        r.family = fold(display_name(p).split(',')[0]) if p else ''
        r.urls = {norm_url(u) for u in v.get('urls') or []} - {''}
        r.container = norm_title(d.get('container-title') or v.get('secondary-title')
                                 or (v.get('periodical') or {}).get('full-title'))
        r.container_alt = norm_title(d.get('container-title-short') or v.get('alt-title'))
        r.volume = clean(d.get('volume')).lower()
        r.page1 = first_page(d.get('page'))
        r.marker = v.get('marker') or ''
        r.type = v.get('type') or ''
        r.rec = v.get('rec') or ''
        return r


class Index:
    def __init__(self, refs):
        self.refs = refs
        self.by = {'marker': {}, 'doi': {}, 'ty': {}, 'url': {}, 'untitled': {}}
        for r in refs:
            if r.marker:
                self.by['marker'].setdefault(r.marker, []).append(r)
            if r.doi:
                self.by['doi'].setdefault(r.doi, []).append(r)
            if r.title:
                self.by['ty'].setdefault((r.title, r.year), []).append(r)
            for u in r.urls:
                self.by['url'].setdefault(u, []).append(r)
            if not r.title and not r.doi and r.family:
                self.by['untitled'].setdefault((r.family, r.year), []).append(r)

    def find(self, g):
        """-> (list of candidate Refs, how). False matches are worse than misses."""
        q = Ref.from_csl(g.csl)
        self.rejected = []          # records with the DOI but another title
        if self.by['marker'].get(g.key):
            return self.by['marker'][g.key], "导入标记"
        if q.doi and self.by['doi'].get(q.doi):
            c = [r for r in self.by['doi'][q.doi] if titles_compatible(q.title, r.title)]
            if c:
                return c, 'DOI'
            self.rejected = self.by['doi'][q.doi]
        # not another DOI, kind of work (an act is no book), number, version, edition, day, court, book or series
        ok = lambda r: not (q.doi and r.doi and r.doi != q.doi) and kinds_compatible(q.ctype, r.ctype) \
            and not blocked(q, r)
        if q.title:
            c = [r for r in self.by['ty'].get((q.title, q.year), []) if ok(r) and conflicts(q, r) < 2]
            if c and q.family:
                same = [r for r in c if r.family and same_family(r.family, q.family)]
                # a record by another first author counts only if it is in the same journal or book
                c = same or [r for r in c if not r.family or (q.container and r.container == q.container)]
            if len(c) > 1:
                c = [r for r in c if same_kind(q, r)] or c
            if c:
                return c, "标题和年份"
        for u in q.urls:           # a year in one of them only: a web page has its date in one library only
            c = [r for r in self.by['url'].get(u, []) if ok(r) and titles_compatible(q.title, r.title)
                 and same_family(r.family, q.family) and (q.year == r.year or not (q.year and r.year))]
            if c:
                return c, "网址和年份" if q.year and c[0].year else "网址和标题"
        if not q.title and not q.doi and not q.urls and q.family:
            c = [r for r in self.by['untitled'].get((q.family, q.year), []) if ok(r)]
            if len(c) == 1:
                return c, "作者和年份（无标题）"
        return [], ''


def first_page(s):
    m = re.match(r'\s*([A-Za-z]?\d+)', clean(s))
    return m.group(1).lower() if m else ''


JOURNAL_SMALL_WORDS = {'of', 'the', 'and', 'for', 'in', 'on', 'a', 'an', 'de', 'des', 'du', 'la', 'le', 'der',
                       'die', 'und', 'fur', 'et', 'y', 'e'}


def journal_like(a, b):
    """'box mak' and 'box making', 'j card print' and 'journal of card printing': the same journal, abbreviated."""
    wa, wb = a.split(), b.split()
    if len(wa) != len(wb):            # abbreviations leave out the small words
        wa, wb = [w for w in wa if w not in JOURNAL_SMALL_WORDS], [w for w in wb if w not in JOURNAL_SMALL_WORDS]
    return bool(wa) and len(wa) == len(wb) and all(x.startswith(y) or y.startswith(x) for x, y in zip(wa, wb))


def conflicts(a, b):
    """How many of journal/book, volume and first page clearly differ between two Refs."""
    n = 0
    ca, cb = {a.container, a.container_alt} - {''}, {b.container, b.container_alt} - {''}
    if ca and cb and not (ca & cb) and not any(journal_like(x, y) for x in ca for y in cb):
        n += 1
    if a.volume and b.volume and a.volume != b.volume:
        n += 1
    if a.page1 and b.page1 and a.page1 != b.page1:
        n += 1
    return n


def norm_number(s):
    """The digits of a number ('No. 42', 'Pub. L. 99-9999'), or its letters if it has none."""
    s = fold(clean(s))
    return re.sub(r'\D+', '', s) or re.sub(r'[\W_]+', '', s)


def numbers_differ(a, b):
    """'1234567' and '12345672' (a patent number with and without its kind code B2) are one number."""
    return bool(a and b and not (a.startswith(b) or b.startswith(a)))


def norm_version(s):
    """'v1.0', 'Version 1' and '1' -> '1'; '1.10' stays apart from '1.1'."""
    s = re.sub(r'(?i)^\s*(?:version|ver\.?|v)\s*(?=\d)', '', fold(clean(s)))
    parts = [p for p in re.split(r'[\W_]+', s) if p]
    while len(parts) > 1 and parts[-1].strip('0') == '':
        parts.pop()
    return '.'.join(p.lstrip('0') or '0' if p.isdigit() else p for p in parts)


# Kinds of work that one title and year do not make the same (an act and a book named after it, an e-mail and
# an article). Types of no fixed kind (Generic, a web page, a data set, which reference managers file in different
# ways) go with any kind; all other types are texts.
KIND_OF = {t: k for k, ts in (('legal', 'legislation bill regulation legal_case hearing treaty'),
                              ('communication', 'personal_communication interview letter'),
                              ('audiovisual', 'motion_picture broadcast song musical_score'),
                              ('patent', 'patent')) for t in ts.split()}
LOOSE_TYPES = {'', 'article', 'document', 'webpage', 'post', 'post-weblog', 'dataset', 'software'}
# where these differ, the works differ: numbers (reports, laws, patents, episodes), dates (letters, news, talks,
# court decisions), the book, series or code that holds them, and the first page of a chapter or court report
NUMBERED_TYPES = {'report', 'standard', 'patent', 'bill', 'legislation', 'regulation', 'hearing', 'legal_case',
                  'treaty', 'broadcast', 'dataset', 'software'}
DATED_TYPES = {'personal_communication', 'interview', 'letter', 'article-newspaper', 'article-magazine',
               'broadcast', 'motion_picture', 'speech', 'hearing', 'legal_case', 'post', 'post-weblog', 'song'}
CONTAINED_TYPES = {'chapter', 'entry', 'entry-dictionary', 'entry-encyclopedia', 'paper-conference', 'broadcast',
                   'legal_case', 'legislation', 'regulation'}
PAGED_TYPES = {'chapter', 'entry', 'entry-dictionary', 'entry-encyclopedia', 'paper-conference', 'legal_case'}
SERIAL_TYPES = {'article-journal', 'article-magazine', 'article-newspaper', 'review', 'review-book', 'article'}


def kinds_compatible(a, b):
    """May two CSL (or EndNote) types be one work filed in two ways?"""
    a, b = EN_TO_CSL.get(a, a), EN_TO_CSL.get(b, b)
    if a == b or a in LOOSE_TYPES or b in LOOSE_TYPES:
        return True
    return KIND_OF.get(a, 'text') == KIND_OF.get(b, 'text')


def container_conflict(a, b):
    ca, cb = {a.container, a.container_alt} - {''}, {b.container, b.container_alt} - {''}
    return bool(ca and cb and not (ca & cb) and not any(journal_like(x, y) for x in ca for y in cb))


def blocked(a, b):
    """Do two Refs of one title and year differ in something that tells works apart? Only values both have
    count: a reference with a number and the same one without it are still one."""
    types = {a.ctype, b.ctype} - {''}
    differ = lambda x, y: bool(x and y and x != y)
    if types & NUMBERED_TYPES and numbers_differ(a.number, b.number):
        return True
    if differ(a.version, b.version) or differ(a.edition, b.edition):
        return True
    # volumes 1 and 2 of a handbook (a journal's volume is weighed in conflicts(); a web page's may be the year
    # Mendeley put there)
    if differ(a.volume, b.volume) and not types & (SERIAL_TYPES | {'webpage', 'post', 'post-weblog'}):
        return True
    if types & DATED_TYPES and a.month and b.month and (a.month != b.month or differ(a.day, b.day)):
        return True
    if types & CONTAINED_TYPES and container_conflict(a, b):
        return True
    if types & PAGED_TYPES and differ(a.page1, b.page1):
        return True
    if types & {'legal_case', 'hearing'} and differ(a.authority, b.authority) and \
            a.authority not in b.authority and b.authority not in a.authority:
        return True
    return False


def same_family(a, b):
    """First-author family names that may be the same person: "van den Berg" and "Berg", "City Paper
    Office" and "Office" (a group name EndNote read as a person), but not "Li" and "Liu"."""
    if not a or not b or a == b:
        return True
    wa, wb = norm_title(a).split(), norm_title(b).split()
    if not wa or not wb:
        return False
    if len(wa) > len(wb):
        wa, wb = wb, wa
    if wb[-len(wa):] == wa or wb[:len(wa)] == wa:
        return True
    cjk = lambda w: all(ord(ch) >= 0x2E80 for ch in w)
    ja, jb = ''.join(wa), ''.join(wb)       # Chinese/Japanese/Korean names have no spaces: 张 / 张三
    return cjk(ja) and cjk(jb) and jb.startswith(ja)


def same_kind(q, r):
    """Is record/item r of the kind of reference q (a document reference) asks for?"""
    if not q.type or not r.type:
        return True
    if r.type in EN_TYPES:                         # an EndNote record
        want = CSL_TO_EN.get(q.type, '')
        return not want or r.type == want or r.type in EN_ALSO_OK.get(q.type, ())
    return q.type == r.type


def same_reference(a, b):
    if a.type and b.type and a.type != b.type:
        return False
    if conflicts(a, b) or blocked(a, b):
        return False
    if a.doi and b.doi:
        return a.doi == b.doi and titles_compatible(a.title, b.title)
    return bool(a.title) and a.title == b.title and a.year == b.year and a.family == b.family


def pick(cands):
    """One candidate, or None if they are different references."""
    if len(cands) == 1:
        return cands[0], []
    if all(same_reference(cands[0], r) for r in cands[1:]):
        srt = sorted(cands, key=lambda r: (to_int(r.rec) if to_int(r.rec) is not None else 1 << 60, r.rec))
        return srt[0], srt[1:]
    return None, []


# ============================================================================ checking

def name_key(s):
    """(is_corporate, family, initials) of an EndNote author string."""
    p = parse_en_name(s) or {}
    if p.get('literal'):
        return (True, fold(p['literal']), '')
    giv = p.get('given', '')
    initials = ''.join(w[0] for w in re.split(r'[\s.\-]+', fold(giv)) if w)
    return (False, fold(p.get('family', '')), initials)


def compare(exp, act, fmt, what=('文档', '库')):
    """Differences between two EndNote views (expected first)."""
    diffs = []
    A, B = what

    def add(label, e, a):
        diffs.append('%s：%s = %s；%s = %s' % (label, A, e or '（空）', B, a or '（空）'))

    if fmt == 'xml' and exp['type'] and act['type']:
        t = exp.get('_csl_type', '')
        if act['type'] != exp['type'] and act['type'] not in EN_ALSO_OK.get(t, ()) and \
                exp['type'] not in EN_ALSO_OK.get(t, ()):
            add("文献类型", exp['type'], act['type'])
    roles = list(EN_ROLES[:4])
    if exp['type'] in ('Edited Book', 'Book') or act['type'] in ('Edited Book', 'Book'):
        both = lambda v: [n for r in ('authors', 'tertiary-authors') for n in v[r]] if v['type'] != 'Edited Book' \
            else list(v['authors'])
        pairs = [(None, "作者或编者", "作者和编者", both(exp), both(act)),
                 ('secondary-authors', "丛书编者", "丛书编者", exp['secondary-authors'],
                  act['secondary-authors'])]
    else:
        pairs = [(r, ROLE_LABEL[r][0], ROLE_LABEL[r][1], exp[r], act[r]) for r in roles]
    for role, one, label, e, a in pairs:
        if not e and not a:
            continue
        if fmt == 'ris' and role == 'tertiary-authors':
            continue
        if len(e) != len(a):
            add("%s的数量" % label, len(e), len(a))
        for i, (x, y) in enumerate(zip(e, a), 1):
            kx, ky = name_key(x), name_key(y)
            if kx[0] and not ky[0] and fold(clean(y)) == kx[1]:
                if fmt == 'xml':
                    add("%s %d（EndNote 把这个名字当作人名；末尾需要加一个逗号）" % (one, i), x, y)
            elif kx[1] != ky[1] or (kx[2] and ky[2] and kx[2] != ky[2]):
                add('%s %d' % (one, i), x.rstrip(','), y)
    if norm_title(exp['title']) != norm_title(act['title']):
        add('标题', exp['title'], act['title'])
    elif fmt == 'xml' and styled_parts(exp['title_runs']) != styled_parts(act['title_runs']):
        show = lambda runs: ', '.join('%s "%s"' % (f, t) for f, t in styled_parts(runs)) or '无'
        add("标题格式（斜体、粗体、上标、下标）", show(exp['title_runs']),
            show(act['title_runs']))
    year = lambda s: (re.search(r'\d{4}', s or '') or [letters(s)])[0]
    if year(exp['year']) != year(act['year']):
        add('年份', exp['year'], act['year'])
    st = exp['secondary-title']
    if st:
        alts = [act['secondary-title'], act['alt-title']] + list((act.get('periodical') or {}).values())
        if letters(st) not in [letters(x) for x in alts if x]:
            add("期刊 / 书 / 网站 / 丛书", st, act['secondary-title'])
    no_field = {f for f, src in en_spec(act['type']).items() if src is None} if act['type'] else set()
    no_field |= {f for f, src in en_spec(exp['type']).items() if src in ('acc-year', 'acc-md')}
    for f, label in (('tertiary-title', '丛书'), ('volume', '卷'), ('number', '期或编号'),
                     ('pages', '页码'), ('edition', '版本'), ('publisher', '出版者'),
                     ('pub-location', '出版地'), ('work-type', '作品类型'), ('section', '部分')):
        e, a = exp.get(f, ''), act.get(f, '')
        if fmt == 'ris' and f in ('tertiary-title', 'section'):
            continue
        if not e or f in no_field:
            continue
        if f == 'pages':
            same = norm_pages(e) == norm_pages(a)
        elif f == 'edition' or en_spec(act['type'] or exp['type']).get(f) == 'edition':    # "12" and "12th"
            same = norm_edition(e) == norm_edition(a)
        elif f in ('volume', 'number'):
            same = clean(e).lower() == clean(a).lower()
        else:
            same = norm_title(e) == norm_title(a)
        if not same:
            add(label, e, a)
    if exp['isbn'] and not (std_numbers(exp['isbn']) & std_numbers(act['isbn'])) and \
            norm_title(exp['isbn']) != norm_title(act['isbn']):
        add("ISBN / ISSN / 报告编号", exp['isbn'], act['isbn'])
    ed, ad = norm_doi(exp['electronic-resource-num']), norm_doi(act['electronic-resource-num'])
    if (ed or ad) and ed != ad:
        add('DOI', exp['electronic-resource-num'], act['electronic-resource-num'])
    if exp['urls'] and fmt == 'xml':
        if not {norm_url(u) for u in exp['urls']} & {norm_url(u) for u in act['urls']}:
            add("网址", exp['urls'][0], ', '.join(act['urls']))
    if exp['access-date'] and fmt == 'xml':
        e = parse_en_date(exp['access-date'], exp['access-date'])
        a = parse_en_date(act['access-date'], act['access-date']) if act['access-date'] else None
        if a is None and act['type'] == 'Web Page' and act.get('volume'):      # its Access Year and Access Date
            a = parse_en_date(act['volume'], '%s %s' % (act.get('number') or '', act['volume']))
        if e != a:
            add("访问日期", exp['access-date'], act['access-date'])
    return diffs


def term_list_issue(exp, act):
    """Journal abbreviation that EndNote styles would print differently, or None."""
    if exp['type'] != 'Journal Article' or not exp['alt-title']:
        return None
    per = act.get('periodical') or {}
    want = clean(exp['alt-title'])
    have = clean(per.get('abbr-1'))
    if have == want:
        return None
    return (clean(exp['secondary-title']), want, have)


# ============================================================================ writing helpers

TRACKED = ('<w:ins ', '<w:ins>', '<w:del ', '<w:del>', '<w:moveFrom', '<w:moveTo', '<w:rPrChange',
           '<w:pPrChange', '<w:cellIns', '<w:cellDel')
BLOCKERS = (('<w:footnoteReference', "脚注标记"), ('<w:endnoteReference', "尾注标记"),
            ('<w:sectPr', "分节符"), ('<w:drawing', "图片"), ('<w:pict', "图片"),
            ('<w:object', "嵌入对象"), ('<w:txbxContent', "文本框"))
BALANCED = ('hyperlink', 'sdt', 'smartTag', 'customXml', 'fldSimple', 'tbl', 'tr', 'tc', 'bdo', 'dir')
KEEP_MARKERS = re.compile(r'<w:(?:bookmarkStart|bookmarkEnd|commentRangeStart|commentRangeEnd|permStart|permEnd)\b[^>]*/>')
COMMENT_RUN = re.compile(r'<w:r\b[^>]*>(?:(?!</w:r>).)*?<w:commentReference\b[^>]*/>(?:(?!</w:r>).)*?</w:r>', re.S)
MANAGER_BOOKMARK = re.compile(r'w:name="(?:_ENREF_\d+|ZOTERO_BREF_[^"]*|_GoBack)"')


_TRACK_TOKEN = re.compile(r'<(/?)w:(ins|del|moveFrom|moveTo)\b([^>]*?)(/?)>')


def tracked_spans(x):
    """(start, end) of every tracked insertion, deletion and move in a part."""
    out, stack = [], []
    for m in _TRACK_TOKEN.finditer(x):
        if m.group(4) == '/':
            continue
        if m.group(1):
            if stack and stack[-1][0] == m.group(2):
                out.append((stack.pop()[1], m.end()))
        else:
            stack.append((m.group(2), m.start()))
    return out


def check_tracked(x, spans, a, b, what):
    for s, e in spans:
        if s < b and a < e:
            raise Stop("%s在修订之中。请在 Word 中接受或拒绝所有修订（审阅 > 接受），保存后再运行。" % what)


def check_span(x, a, b, what):
    s = x[a:b]
    if any(t in s for t in TRACKED):
        raise Stop("%s中有修订。请在 Word 中接受或拒绝所有修订（审阅 > 接受），保存后再运行。" % what)
    for tag, desc in BLOCKERS:
        if tag in s:
            raise Stop("%s中有%s，本程序不会移动它。请在 Word 中把它移出引文，保存后再运行。" % (what, desc))
    for t in BALANCED:
        depth = 0
        for m in re.finditer(r'<(/?)w:%s(?=[\s>/])([^>]*?)(/?)>' % t, s):
            if m.group(3) == '/':
                continue
            depth += -1 if m.group(1) else 1
            if depth < 0:
                break
        if depth != 0:
            raise Stop("%s的开头和结尾位于文档结构的不同位置（例如一半在超链接或内容控件中）。请在 Word 中重新输入它周围的文字，保存后再运行。" % what)


def run_start(x, pos, lo=0):
    """Start of the last <w:r> or <w:r ...> tag before pos (searching back from pos, not from lo)."""
    step, i = 4096, -1
    end = pos
    while i < 0 and end > lo:
        start = max(lo, end - step)
        i = max(x.rfind('<w:r>', start, pos), x.rfind('<w:r ', start, pos))
        end, step = start, step * 4
    return i


def run_bounds(x, f, what):
    """Start of the run holding the field's first marker, end of the run holding its last."""
    if f.simple:
        return f.start, f.end_end, '', ''
    a = run_start(x, f.start)
    if a < 0 or '</w:r>' in x[a:f.start]:
        raise Stop("%s不在正常的文字中；文档结构不寻常。" % what)
    b = x.find('</w:r>', f.end_end)
    if b < 0:
        raise Stop("%s：文档结构不寻常。" % what)
    b += len('</w:r>')
    head = x[a:f.start]
    m = re.match(r'<w:r\b[^>]*>\s*((?:<w:rPr\b[^>]*/>|<w:rPr\b[^>]*>.*?</w:rPr>)?)', head, re.S)
    pre = ''
    if m and head[m.end():].strip():
        pre = head[:m.end()] + head[m.end():] + '</w:r>'
    tail = x[f.end_end:b - len('</w:r>')]
    post = ''
    if tail.strip():
        r0 = run_start(x, f.end)
        open_tag = re.match(r'<w:r\b[^>]*>\s*((?:<w:rPr\b[^>]*/>|<w:rPr\b[^>]*>.*?</w:rPr>)?)', x[r0:], re.S)
        post = (open_tag.group(0) if open_tag else '<w:r>') + tail + '</w:r>'
    if '</w:p>' in x[a:b]:
        raise Stop("%s跨越了两个段落。请在 Word 中删除其中的段落标记后再运行。" % what)
    return a, b, pre, post


PARA_OPEN = re.compile(r'<w:p(?=[\s>/])[^>]*>')    # a paragraph (not <w:pPr> or <w:proofErr>)


def sdt_cite_bounds(x, sdt, what):
    """Where a citation held in a content control (Mendeley Cite) is replaced:
    (a, b, pre, post, shown, ca, cb). The new citation goes between pre and post; shown is the visible runs;
    (ca, cb) is the stretch to check for things that cannot be moved. A citation alone in its paragraph is a
    content control around the whole paragraph: the paragraph stays (pre is its start, post its end)."""
    s, e, _, c0, c1 = sdt
    inner = x[c0:c1]
    paras = list(PARA_OPEN.finditer(inner))
    if not paras:
        return s, e, '', '', inner, s, e
    end = inner.rfind('</w:p>')
    outside = KEEP_MARKERS.sub('', inner[:paras[0].start()] + (inner[end + 6:] if end >= 0 else ''))
    if len(paras) > 1 or end < paras[0].end() or outside.strip():
        raise Stop("%s：有一条 Mendeley Cite 引文跨越了段落，不支持这种排版。请在 Word 中把它放回一个段落内（或删除后重新插入），保存后再运行。" % what)
    p = paras[0]
    body = inner[p.end():end]
    m = re.match(r'\s*(<w:pPr\b[^>]*/>|<w:pPr\b[^>]*>.*?</w:pPr>)?', body, re.S)
    ppr = m.group(1) or ''
    shown = body[m.end():]
    return s, e, p.group(0) + ppr, '</w:p>', shown, c0 + p.end() + m.end(), c0 + end


def kept_markers(x, a, b):
    s = x[a:b]
    keep = [m.group(0) for m in KEEP_MARKERS.finditer(s) if not MANAGER_BOOKMARK.search(m.group(0))]
    keep += COMMENT_RUN.findall(s)
    return ''.join(keep)


def result_runs(x, f):
    """The visible runs of a field (between its separate and end markers)."""
    if f.simple:
        inner = x[f.begin_end:f.end] if f.end > f.begin_end else ''
        return inner
    if f.sep is None:
        return ''
    a = x.find('</w:r>', f.sep_end)
    if a < 0 or a > f.end:
        return ''
    a += len('</w:r>')
    b = run_start(x, f.end)
    return x[a:b] if b > a else ''


_KEEP_RPR = re.compile(r'<w:(?:rFonts|sz|szCs|highlight|rtl|cs|lang)\b[^>]*/>')


def citation_rpr(runs_xml):
    """Font, size, highlight and language of a citation's first visible run (not superscript, colour or
    italics, which came from the old style), for the run that replaces it."""
    for m in re.finditer(r'<w:r\b[^>]*>(.*?)</w:r>', runs_xml, re.S):
        if '<w:t' not in m.group(1):
            continue
        p = re.match(r'\s*<w:rPr>(.*?)</w:rPr>', m.group(1), re.S)
        keep = ''.join(_KEEP_RPR.findall(p.group(1))) if p else ''
        return '<w:rPr>%s</w:rPr>' % keep if keep else ''
    return ''


def visible_text(runs_xml):
    return ''.join(html.unescape(t) for t in re.findall(r'<w:t\b[^>]*>(.*?)</w:t>', runs_xml, re.S))


def para_bounds(x, start, end, what):
    a = max(x.rfind('<w:p>', 0, start), x.rfind('<w:p ', 0, start))
    if a < 0 or '</w:p>' in x[a:start]:
        raise Stop("%s不在段落中；文档结构不寻常。" % what)
    b = x.find('</w:p>', end)
    if b < 0:
        raise Stop("%s：文档结构不寻常。" % what)
    return a, b + len('</w:p>')


_P_OPEN = re.compile(r'<w:p\b[^>]*>(\s*<w:pPr\b[^>]*/>|\s*<w:pPr\b[^>]*>.*?</w:pPr>)?', re.S)
_SECT = re.compile(r'<w:sectPr\b[^>]*/>|<w:sectPr\b.*?</w:sectPr>', re.S)


def bib_edit(x, b, what, new_inner):
    """Replace a bibliography (all its paragraphs) with one paragraph holding new_inner."""
    if b.field is not None:
        start, end = b.field.start, b.field.end_end
        a, z = para_bounds(x, start, end, what)
    else:
        start, end = b.sdt[0], b.sdt[1]
        if PARA_OPEN.search(x, b.sdt[3], b.sdt[4]):      # a content control that holds paragraphs
            a, z = start, end
        else:
            a, z = para_bounds(x, start, end, what)
    s = x[a:z]
    if any(t in s for t in TRACKED):
        raise Stop("%s中有修订。请在 Word 中接受或拒绝所有修订，保存后再运行。" % what)
    check_tracked(x, tracked_spans(x), a, z, what)
    if '<w:commentReference' in s:
        raise Stop("%s中有批注。请在 Word 中移走或删除批注，保存后再运行。" % what)
    for t in ('tbl', 'tc', 'hyperlink', 'sdt'):
        if s.count('<w:%s>' % t) + len(re.findall(r'<w:%s\s' % t, s)) != s.count('</w:%s>' % t):
            raise Stop("%s有一部分在表格、超链接或内容控件中。请在 Word 中把它移出后再运行。" % what)
    opens = list(_P_OPEN.finditer(s))
    if not opens or (b.field is not None and opens[0].start() != 0):
        raise Stop("%s：文档结构不寻常。" % what)
    first, last = opens[0], opens[-1]
    for m in opens[:-1]:
        if '<w:sectPr' in (m.group(1) or ''):
            raise Stop("%s中有分节符。请在 Word 中把分节符移出参考文献表（或删除），保存后再运行。" % what)
    last_ppr = last.group(1) or ''
    markers = kept_markers(x, a, z)
    keep_before = keep_after = ''
    if b.field is not None:
        # text typed in the same paragraph before the field, or after its end, stays, with that paragraph's
        # style; a section break stays on the paragraph that had it
        run0 = run_start(x, start, a)
        pre = x[a + first.end():run0] if run0 > a + first.end() else ''
        head = x[run0:start] if run0 >= 0 else ''
        if re.search(r'<w:t\b', head):
            pre += head + '</w:r>'
        if re.search(r'<w:t\b', pre):
            ppr = first.group(1) or ''
            if first is last:
                ppr = _SECT.sub('', ppr)
            keep_before = '<w:p>' + ppr + pre + '</w:p>'
        run_end = x.find('</w:r>', end)
        tail = x[end:run_end] if run_end >= 0 else ''
        post = x[run_end + len('</w:r>'):z - len('</w:p>')] if run_end >= 0 else ''
        if re.search(r'<w:t\b', tail):
            r0 = run_start(x, end, a)
            m = re.match(r'<w:r\b[^>]*>\s*(?:<w:rPr\b[^>]*/>|<w:rPr\b[^>]*>.*?</w:rPr>)?', x[r0:], re.S)
            post = (m.group(0) if m else '<w:r>') + tail + '</w:r>' + post
        if re.search(r'<w:t\b', post):
            keep_after = '<w:p>' + last_ppr + post + '</w:p>'
    sect = last_ppr if ('<w:sectPr' in last_ppr and not keep_after) else ''
    para = '<w:p>%s%s%s</w:p>' % (sect, new_inner, markers)
    return a, z, keep_before + para + keep_after


def temp_escape(s, also=''):
    """Make text safe inside an EndNote temporary citation."""
    s = re.sub(r'[\r\n\t]+', ' ', s)
    return ''.join('`' + ch if ch in '{};\\@#`' + also else ch for ch in s)


LABEL_ABBR = {'book': 'bk.', 'chapter': 'chap.', 'column': 'col.', 'figure': 'fig.', 'folio': 'fol.',
              'issue': 'no.', 'line': 'l.', 'note': 'n.', 'opus': 'op.', 'page': 'p.', 'paragraph': 'para.',
              'part': 'pt.', 'section': 'sec.', 'sub verbo': 's.v.', 'verse': 'v.', 'volume': 'vol.',
              'algorithm': 'alg.', 'appendix': 'app.', 'canon': 'can.', 'clause': 'cl.', 'equation': 'eq.',
              'rule': 'r.', 'table': 'tbl.', 'timestamp': '', 'title': 'tit.'}


def en_temp_author(first):
    """The 'last name' EndNote puts in a temporary citation for this author string."""
    s = clean(first)
    if not s:
        return ''
    if ',,' in s:
        # "Apple Computer,, Inc.": EndNote cites only the part before the double comma
        return s.split(',,')[0].strip()
    if s.endswith(','):
        return s.rstrip(',').strip()
    if ',' in s:
        return s.split(',')[0].strip()
    w = s.split()
    return w[-1] if w else ''


TITLE_NOTE = ("第 %d 条引文在 Word 中设为不显示标题；%s 没有这个选项，所以样式显示标题时（文献没有作者时）标题会出现。")


def temp_citation(items, record_only, author_year=False):
    """EndNote temporary citation for one Zotero/Mendeley citation.

    author_year: write EndNote's "Author (Year)" form, {Smith, 2020 #12@25@author-year}."""
    parts, notes = [], []
    for it in items:
        r = it.work.group.record
        rec = r['rec']
        pre = clean(it.prefix)
        pre = (temp_escape(pre, ',') + ' \\') if pre else ''
        loc, lab = clean(it.locator), (it.label or 'page').lower()
        pages = suffix = ''
        if loc:
            if lab == 'page':
                pages = '@' + temp_escape(re.sub(r'\s+', '', loc))
            else:
                ab = LABEL_ABBR.get(lab, lab)
                suffix = ', ' + (ab + ' ' if ab else '') + loc
                notes.append("“%s %s”写成了引文后的文字（EndNote 只认页码）"
                             % (lab, loc))
        suf = it.suffix
        if suf:
            suf = re.sub(r'[\r\n\t]+', ' ', suf)
            suffix += suf if re.match(r'^[\s,.;:)\]]', suf) else ' ' + suf
        suffix = temp_escape(suffix)
        if author_year:
            pages = (pages or '@') + '@author-year'
        if it.hidden:
            # EndNote's "Bibliography Only" form, {Smith, 1995 #98@@hidden}: the first @ stands for the (empty)
            # pages (EndNote: Components of a Temporary Citation)
            first = (r['authors'] or [''])[0]
            year = temp_escape(clean(r['year']), ',')
            body = '#%s' % rec if record_only else '%s, %s#%s' % (temp_escape(en_temp_author(first), ','),
                                                                    year + ' ' if year else '', rec)
            parts.append(body + '@@hidden')
            continue
        if record_only:
            body = '#%s' % rec
        elif it.exclude_year and not author_year:
            first = (r['authors'] or [''])[0]
            author = '' if it.suppress_author else temp_escape(en_temp_author(first), ',')
            body = '%s, #%s' % (author, rec)
        else:
            first = (r['authors'] or [''])[0]
            author = '' if it.suppress_author and not author_year else temp_escape(en_temp_author(first), ',')
            year = temp_escape(clean(r['year']), ',')
            body = '%s, %s#%s' % (author, year + ' ' if year else '', rec)
        if it.author_only and not author_year:
            notes.append("“仅作者”在 EndNote 中没有对应选项；写成普通引文")
        if it.suppress_title:
            notes.append("Word 的“不显示标题”在 EndNote 中没有对应选项；样式显示标题时（文献没有作者时）标题会出现")
        parts.append(pre + body + pages + suffix)
    return '{' + ';'.join(parts) + '}', notes


def zotero_field_xml(cite_obj, result):
    instr = ' ADDIN ZOTERO_ITEM CSL_CITATION %s ' % json.dumps(cite_obj, ensure_ascii=False)
    return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:instrText xml:space="preserve">%s</w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>%s'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>') % (xesc(instr), result or '<w:r><w:t>{Citation}</w:t></w:r>')


def zotero_bib_xml(uncited):
    data = json.dumps({'uncited': uncited, 'omitted': [], 'custom': []}, ensure_ascii=False)
    return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:instrText xml:space="preserve"> ADDIN ZOTERO_BIBL %s CSL_BIBLIOGRAPHY </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            '<w:r><w:t>{Bibliography}</w:t></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>') % xesc(data)


def apply_edits(x, edits):
    edits.sort(key=lambda e: e[0])
    for (a1, b1, _), (a2, b2, _) in zip(edits, edits[1:]):
        if a2 < b1:
            raise Stop("文档中有两条引文重叠，文档可能已损坏。请在 Word 中打开并保存后再运行。")
    out, pos = [], 0
    for a, b, s in edits:
        out.append(x[pos:a])
        out.append(s)
        pos = b
    out.append(x[pos:])
    return ''.join(out)


def unwrap_emptied_sdts(x):
    """Remove the content controls that held Word's own or Citavi citations and bibliographies once those are
    converted (what was inside them stays)."""
    if '<w:sdt' not in x:
        return x
    cut, stack = [], []
    for m in SDT_TOKEN.finditer(x):
        if not m.group(0).startswith('</'):
            stack.append(m.start())
            continue
        if not stack:
            continue
        s = stack.pop()
        c0 = x.find('<w:sdtContent', s, m.start())
        if c0 < 0 or x[c0:x.find('>', c0) + 1].endswith('/>'):
            continue
        c0e = x.find('>', c0) + 1
        c1 = x.rfind('</w:sdtContent>', c0e, m.start())
        if c1 < 0:
            continue
        pr, content = x[s:c0], x[c0e:c1]
        mine = ('<w:citation/>' in pr or '<w:bibliography/>' in pr or 'w:val="Bibliographies"' in pr
                or 'citavi' in pr.lower())
        if mine and not re.search(r'<w:instrText\b[^>]*>\s*(?:CITATION|BIBLIOGRAPHY)\b|CITAVI\s*\.?\s*'
                                  r'(?:PLACEHOLDER|BIBLIOGRAPHY)', content, re.I):
            cut += [(s, c0e), (c1, m.end())]
    if not cut:
        return x
    out, pos = [], 0
    for a, b in sorted(cut):
        out.append(x[pos:a])
        pos = b
    out.append(x[pos:])
    return ''.join(out)


def well_formed(x, part):
    try:
        ET.fromstring(x.encode('utf-8'))
    except ET.ParseError as e:
        raise Stop("转换后的 %s 将会无效（%s）；未写出任何文件。请报告此问题。" % (part, e))


# ============================================================================ document checks

def doc_warnings(doc, reader, target):
    out = []
    try:
        settings = doc.read('word/settings.xml')
    except KeyError:
        settings = ''
    if '<w:trackRevisions' in settings and '<w:trackRevisions w:val="0"' not in settings \
            and '<w:trackRevisions w:val="false"' not in settings:
        out.append("此文档开着“修订”。在 Word 中更新引文前请先关闭它，否则每次更新都会记为修订。")
    temps, brace = temp_citations(doc, reader)
    if temps:
        out.append(TEMP_NOTE % (plural(len(temps), 'EndNote temporary citation'), short(temps[0], 50)))
        m = re.match(r'(.+)_EndNote(?:_\d+)?\.docx$', os.path.basename(doc.path), re.I)
        if m and not reader.cites and os.path.isfile(os.path.join(os.path.dirname(os.path.abspath(doc.path)),
                                                                   m.group(1) + '.docx')):
            out.append("这看起来是“转成 EndNote”（to-endnote）由 %s.docx 写出的文件。要使用它，请按上面所说让 EndNote 排版。转成 Zotero 不需要它：原文件 %s.docx 仍有原来的引文。" % (m.group(1), m.group(1)))
    out += diagnose(doc, reader, target)
    if target == 'endnote' and brace:
        out.append("%s已含有%.0s花括号，EndNote 会把它们当作引文，例如“%s”。请改掉，或在 EndNote 中另设 Temporary Citation Delimiters。"
                   % (plural(len(brace), 'paragraph'), 'contains' if len(brace) == 1 else 'contain', brace[0]))
    return out

# Signs that citations were not updated, or were made where their data does not travel: (text to look for,
# what it is, likely reason, what to do)
LINK_SIGNS = (
    ('zotero.org/google-docs/', "来自 Google 文档的 Zotero 引文",
     "文档是从 Google 文档下载的 .docx，每条引文只保留了链接，没有数据",
     "在 Google 文档中用“文件 > 创建副本”；在副本中用 Zotero > Switch word processors…；下载为 .docx；在 Word 中打开它并点 Zotero > Refresh。然后再运行。"),
    ('paperpile.com/c/', "来自 Google 文档的 Paperpile 引文",
     "文档是从 Google 文档下载的 .docx，每条引文只保留了链接",
     "请用 Paperpile 自己的 Google 文档到 Word 的转换（见 Paperpile 的帮助）；本程序无法读取 Paperpile 引文。"),
)
BIB_STYLES = {'Bibliography': "Zotero、Mendeley 或 Word", 'EndNoteBibliography': 'EndNote',
              'EndNoteBibliographyTitle': 'EndNote', 'MendeleyBibliography': 'Mendeley'}


def diagnose(doc, reader, target=None):
    """Likely reasons why citations cannot be converted as they are, and what to do."""
    out = []
    texts = []
    for part, _ in doc.story_parts():
        texts.append(doc.read(part))
        rels = part.rsplit('/', 1)[0] + '/_rels/' + part.rsplit('/', 1)[-1] + '.rels' if '/' in part else ''
        if rels in doc.names:
            texts.append(doc.read(rels))
    allx = ''.join(texts)
    for sign, what, why, todo in LINK_SIGNS:
        n = allx.count(sign)
        if n:
            out.append("正文中有 %s指向 %s…（%s）。可能的原因：%s。做法：%s"
                       % (plural(n, 'link'), sign, what, why, todo))
    fields = sum(1 for c in reader.cites) + len(reader.bibs) + sum(reader.others.values())
    st = zotero_doc_state(doc)
    if st['bookmarks']:
        out.append("Zotero 引文存成了书签。可能的原因：文件是从 LibreOffice 保存的，或 Zotero 的“文档首选项”设为把引注存储为书签。做法：在 Word 中点 Zotero > Document Preferences，取消勾选“引注存储为书签”，保存后再运行。")
    if st['transfer']:
        out.append("文档是 Zotero 的转移格式（用“改用其他的文档编辑软件…”生成）。做法：在 Word 中打开它，点 Zotero > Refresh，保存后再运行。")
    if st['delayed']:
        out.append("Zotero 的“文档首选项”关闭了“自动更新引注”，所以 Word 中的引文文字可能不是最新的（编号、“同上”、消歧）。这不影响转换，转换用的是每条引文中存的数据；想先看到最新文字，可点 Zotero > Refresh。")
    out += changed_citations(doc, reader, target)
    if not fields:
        x = doc.read(doc.main)
        styles = [s for s in re.findall(r'<w:pStyle w:val="([^"]+)"', x) if s in BIB_STYLES]
        if len(styles) >= 2:
            who = BIB_STYLES[max(set(styles), key=styles.count)]
            out.append("参考文献表是纯文本（%s 个段落用了“%s”样式，但没有引文域）。可能的原因：引文被转成了纯文本（在 %s 中：Unlink Citations、Convert to Plain Text 或 Remove Field Codes），或文字是从别的文件粘贴来的。纯文本无法转换：请用那一步之前保存的副本。"
                       % (len(styles), max(set(styles), key=styles.count), who))
        if reader.word_sources is None:
            reader.word_sources = read_word_sources(doc)
        if reader.word_sources:
            out.append("此文件的 Word 源列表中有 %s，但正文中没有 Word 引文。可能的原因：引文被转成了静态文本，或被删除了。" % plural(len(reader.word_sources), 'source'))
    for name, n in sorted(reader.others.items()):
        out.append("%s来自 %s，本程序无法读取（%s）。做法：索取插入引文之前保存的副本，或在 %s 中导出文献，用自己的文献管理软件重新插入引文。" % (plural(n, 'citation field'), name, OTHER_WHY.get(name, "它的格式不公开"), name))
    return out


MANAGER_NAME = {'zotero': 'Zotero', 'mendeley': 'Mendeley', 'mendeley-cite': 'Mendeley', 'endnote': 'EndNote',
                'citavi': 'Citavi'}


def _norm_cite_text(s):
    s = plain(s or '').replace('\u00a0', ' ').replace('\u2009', ' ').replace('\u202f', ' ')
    s = re.sub(r'[\u2010-\u2015\u2212]', '-', s)
    s = re.sub(r'[\u2018\u2019\u201c\u201d"\']', '', s)
    return re.sub(r'\s+', '', s).lower()


def changed_citations(doc, reader, target=None):
    """Citations whose text in Word is not what their reference manager last wrote, and citations that were
    never formatted: likely edited by hand, or not updated."""
    out, changed, placeholders = [], {}, {}
    for c in reader.cites:
        if c.source not in MANAGER_NAME or c.props.get('dontUpdate') or all(it.hidden for it in c.items):
            continue
        x = doc.read(c.part)
        shown = visible_text(result_runs(x, c.field) if c.field is not None else x[c.sdt[3]:c.sdt[4]])
        name = MANAGER_NAME[c.source]
        if clean(shown) in ('{Citation}', ''):
            placeholders.setdefault(name, []).append(c)
            continue
        stored = c.props.get('plainCitation') or ''
        if stored and _norm_cite_text(shown) != _norm_cite_text(stored):
            changed.setdefault(name, []).append((c, clean(shown), plain(stored)))
    for name, cs_ in sorted(placeholders.items()):
        out.append("%s%.0s没有文字或只显示“{Citation}”：%s 还没有排版%.0s。可能的原因：%s 在更新时被关闭，或插入后文档没有刷新%.0s。这不影响转换。" % (plural(len(cs_), '%s citation' % name), 'shows' if len(cs_) == 1 else 'show',
                                        name,
                                        'it' if len(cs_) == 1 else 'them', name,
                                        'it was' if len(cs_) == 1 else 'they were'))
    for name, lst in sorted(changed.items()):
        c, shown, stored = lst[0]
        out.append("%s%.0s在 Word 中显示的文字与 %s 上次写入的不同（第 %d 条引文显示“%s”，%s 写入的是“%s”）。可能的原因：%.0s在 Word 中被手动修改过，或改动（如换样式、改文献）后文档没有刷新。%s"
                   % (plural(len(lst), '%s citation' % name), 'has' if len(lst) == 1 else 'have', name, c.n,
                      short(shown, 40), name, short(stored, 40), 'it was' if len(lst) == 1 else 'they were',
                      "转换后的引文保留 Word 中显示的文字，直到 Mendeley Cite 重新排版，那时手动修改会被替换。" if target == 'mendeley' else
                      "转换按文献数据重建引文，所以手动修改不会保留。"))
    return out


OTHER_WHY = {
    'NoteExpress': "它的格式不公开；如果能提供测试文档，或许可以支持",
    'RefWorks': "RefWorks 把文献数据存在在线库中，而不是文档里",
    'Papers': "它的格式不公开", 'ReadCube Papers': "它的格式不公开",
    'Paperpile': "它的格式不公开", 'JabRef': "JabRef 没有自己的 Word 引文",
}


def no_citations_stop(doc, reader, what, target):
    """Stop with the likely reason when there is nothing to convert."""
    found = doc_warnings(doc, reader, target)
    found = [w for w in found if not w.startswith('Track Changes')]
    msg = "文档中没有要转换的 %s。" % what
    if found:
        msg += '\n' + '\n'.join('  - ' + w for w in found)
    raise Stop(msg)


TEMP_CITE_RE = re.compile(r'\{[^{}]*#\d+[^{}]*\}')       # {Smith, 2020 #12} or {Smith, 2020 #12;Lee, 2019 #7}
TEMP_NOTE = ("文档中有 %s，例如“%s”。EndNote 还没有排版它们，所以它们是纯文本，不是引文。可能的原因：EndNote 的 Instant Formatting 关着，用过“Convert to Unformatted Citations”，或文件是本程序的“转成 EndNote”（to-endnote）写出的。要排版它们：打开 EndNote 库，在 Word 中打开文档，点 EndNote > Update Citations and Bibliography，然后保存。")


def temp_citations(doc, reader):
    """Text outside citation fields: EndNote temporary citations, and other paragraphs with curly braces."""
    temps, brace = [], []
    for part, ok in doc.story_parts():
        if not ok:
            continue
        x = doc.read(part)
        cut = sorted([(f.start, f.end_end) for f in reader.fields.get(part, []) if classify(f.instr)] +
                     [(s[0], s[1]) for s in (scan_sdts(x) if 'MENDELEY_' in x else [])])
        keep, pos = [], 0
        for a, b in cut:
            if a >= pos:
                keep.append(x[pos:a])
            pos = max(pos, b)
        keep.append(x[pos:])
        x = ''.join(keep)
        for p in re.findall(r'<w:p\b.*?</w:p>', x, re.S):
            t = visible_text(re.sub(r'<w:instrText\b.*?</w:instrText>', '', p, flags=re.S))
            found = TEMP_CITE_RE.findall(t)
            temps += found
            rest = TEMP_CITE_RE.sub('', t)
            if '{' in rest or '}' in rest:
                brace.append(short(t, 60))
    return temps, brace


def stop_on_reader_problems(reader, sources, target):
    mine = []
    for s, m in reader.problems:
        if s in sources and m not in mine:
            mine.append(m)
    if mine:
        raise Stop(mine[0] if len(mine) == 1 else '\n'.join('  - ' + m for m in mine))
    blocked = sorted({k for _, k in reader.blocked if k.split('-')[0] in sources})
    if blocked:
        parts = sorted({p for p, k in reader.blocked if k.split('-')[0] in sources})
        raise Stop("%s 中有引文（页眉、页脚或批注）。本程序只转换正文、脚注和尾注。请移走它们，保存后再运行。" % ', '.join(parts))


def zotero_doc_state(doc):
    """Bookmark mode, transfer format, style."""
    info = {'bookmarks': False, 'transfer': False, 'style': '', 'delayed': False}
    x = doc.read(doc.main)
    if 'ZOTERO_TRANSFER_DOCUMENT' in x:
        info['transfer'] = True
    if re.search(r'w:name="ZOTERO_BREF_', x):
        info['bookmarks'] = True
    try:
        c = doc.read('docProps/custom.xml')
    except KeyError:
        c = ''
    if c:
        if 'ZOTERO_BREF_' in c:
            info['bookmarks'] = True
        chunks = re.findall(r'<property\b[^>]*name="ZOTERO_PREF_(\d+)"[^>]*>\s*<vt:lpwstr>(.*?)</vt:lpwstr>', c, re.S)
        prefs = ''.join(html.unescape(v) for _, v in sorted(chunks, key=lambda t: int(t[0])))   # in their order
        m = re.search(r'<style\b[^>]*\bid="([^"]+)"', prefs)
        if m:
            info['style'] = m.group(1)
        if re.search(r'name="fieldType"\s+value="Bookmark"', prefs):
            info['bookmarks'] = True
        if re.search(r'name="delayCitationUpdates"\s+value="true"', prefs):
            info['delayed'] = True
        if 'ZOTERO_TRANSFER_DOCUMENT' in c:
            info['transfer'] = True
    return info


# ============================================================================ commands

def describe_reader(reader, doc):
    counts = {}
    for c in reader.cites:
        counts[c.source] = counts.get(c.source, 0) + 1
    names = {'zotero': 'Zotero', 'mendeley': 'Mendeley Desktop', 'mendeley-cite': 'Mendeley Cite',
             'endnote': 'EndNote', 'word': 'Word', 'citavi': 'Citavi'}
    parts = ', '.join('%s %d' % (names[k], v) for k, v in sorted(counts.items()))
    in_notes = sum(1 for c in reader.cites if c.part != doc.main)
    log("文档：%s" % os.path.basename(doc.path))
    log("  %s（%s）%s；%s" % (plural(len(reader.cites), 'citation'), parts or '无',
                            "，其中 %d 条在脚注或尾注中" % in_notes if in_notes else '',
                            plural(len(reader.bibs), 'bibliography', 'bibliographies')))
    if reader.others:
        log("  未转换：%s。" % ', '.join("%d 个来自 %s 的域" % (n, k) for k, n in reader.others.items()))


def cmd_inspect(args):
    doc = Docx(args.document)
    reader = Reader(doc)
    describe_reader(reader, doc)
    st = zotero_doc_state(doc)
    if st['style']:
        log("  Zotero 样式：%s" % st['style'])
    for _, p in reader.problems:
        log("  问题：" + p)
    for part, kind in reader.blocked:
        log("  问题：一条 %s 引文（在 %s 中）无法转换（只转换正文、脚注和尾注）。" % (kind, part))
    for w in doc_warnings(doc, reader, 'endnote'):
        log("  注：" + w)
    groups = group_works(reader.works)
    log("  %s：" % plural(len(groups), 'reference'))
    for i, g in enumerate(sorted(groups, key=lambda g: g.label().lower()), 1):
        doi = norm_doi(g.csl.get('DOI'))
        log('   %3d. %s%s' % (i, g.label(), ('  doi:' + doi) if doi else ''))
    return 0


MODE_SOURCES = {'to-endnote': ('zotero', 'mendeley', 'mendeley-cite', 'word', 'citavi'),
                'to-zotero': ('endnote', 'mendeley', 'mendeley-cite', 'word', 'citavi'),
                'to-mendeley': ('zotero', 'endnote', 'mendeley', 'word', 'citavi'),
                'to-word': ('zotero', 'endnote', 'mendeley', 'mendeley-cite', 'citavi')}
MODE_NAME = {'to-endnote': "转成 EndNote", 'to-zotero': "转成 Zotero",
             'to-mendeley': "转成 Mendeley", 'to-word': "转成 Word 自带引文"}
MODE_TARGET = {'to-endnote': 'endnote', 'to-zotero': 'zotero', 'to-mendeley': 'mendeley-cite', 'to-word': 'word'}
WORD_EXT = ('.docx', '.docm', '.dotx', '.dotm')


def citation_counts_text(counts):
    """{'zotero': 80, 'citavi': 2} -> '80 Zotero citations and 2 Citavi citations (experimental)'."""
    names = {'zotero': 'Zotero', 'mendeley': 'Mendeley Desktop', 'mendeley-cite': 'Mendeley Cite',
             'endnote': 'EndNote', 'citavi': 'Citavi', 'word': 'Word'}
    parts = []
    for k, n in sorted(counts.items(), key=lambda kv: (-kv[1], kv[0])):
        t = plural(n, '%s citation' % names.get(k, k))
        if k == 'citavi':
            t += ' (experimental)'
        elif k == 'word':
            t += "（用 Word 的“引用 > 插入引文”插入）"
        parts.append(t)
    return ', '.join(parts[:-1]) + ' and ' + parts[-1] if len(parts) > 1 else ''.join(parts)


SDT_OPEN = re.compile(r'<w:sdt(?=[\s>])')
# between Word citations standing side by side: nothing but spaces (and proofing marks)
CITATION_GAP = re.compile(
    r'(?:\s|<w:proofErr\b[^>]*/>|<w:r\b[^>]*>\s*(?:<w:rPr\b[^>]*/>|<w:rPr\b[^>]*>(?:(?!</w:rPr>).)*</w:rPr>)?\s*'
    r'<w:t\b[^>]*>[ \u00a0]*</w:t>\s*</w:r>)*', re.S)


def word_citation_sdts(x):
    """Word's own citations as Word writes them, a content control holding one CITATION field and nothing else:
    [(start, end, content start, field)], in document order."""
    fields = [f for f in scan_fields(x)[0] if not f.simple and f.sep is not None and f.end_end is not None
              and f.instr.strip().upper().startswith('CITATION')]
    out, stack = [], []
    for m in SDT_TOKEN.finditer(x):
        if not m.group(0).startswith('</'):
            stack.append(m.start())
            continue
        if not stack:
            continue
        s, e = stack.pop(), m.end()
        c0 = x.find('<w:sdtContent>', s, e)
        if c0 < 0 or '<w:citation/>' not in x[s:c0] or SDT_OPEN.search(x, s + 1, e):
            continue                     # not a citation, or one with another content control inside
        c0 += len('<w:sdtContent>')
        c1 = x.rfind('</w:sdtContent>', c0, e)
        inner = [f for f in fields if c0 <= f.start < c1]
        if len(inner) != 1 or re.search(r'<w:(?:ins|del|moveFrom|moveTo)\b|<w:comment', x[c0:c1]):
            continue
        f = inner[0]
        a, b = run_start(x, f.start), x.find('</w:r>', f.end_end)
        if a < 0 or b < 0 or x[c0:a].strip() or x[b + 6:c1].strip():
            continue                     # something else in the content control besides the field
        out.append((s, e, c0, f))
    out.sort(key=lambda t: t[0])
    return out


def join_word_citations(doc, apply=True):
    """Word's own citations that stand side by side, with only spaces between them, read as one citation of several
    references, as the other reference managers keep such a citation (to-word splits a citation that holds more
    references than one Word citation can). With apply, the parts as read are changed (the file is not).
    -> (citations joined, citations they become)."""
    joined = made = 0
    for part, convertible in doc.story_parts():
        x = doc.read(part)
        if not convertible or '<w:citation/>' not in x:
            continue
        groups, cur = [], []
        for t in word_citation_sdts(x):
            if cur and CITATION_GAP.fullmatch(x[cur[-1][1]:t[0]]):
                cur.append(t)
                continue
            if len(cur) > 1:
                groups.append(cur)
            cur = [t]
        if len(cur) > 1:
            groups.append(cur)
        joined += sum(len(g) for g in groups)
        made += len(groups)
        if not apply or not groups:
            continue
        for g in reversed(groups):
            parts, shown = [], []
            for i, (s, e, c0, f) in enumerate(g):
                parts += word_citation_parts(f.instr)
                shown.append(result_runs(x, f))
                if i + 1 < len(g):
                    shown.append(x[e:g[i + 1][0]])          # the spaces between them
            words = ['CITATION']
            for i, (tag, sw) in enumerate(parts):
                words += (['\\m'] if i else []) + [tag]
                for k in ('p', 'v', 'f', 's'):
                    if sw.get(k):
                        words += ['\\' + k, word_cite_arg(sw[k], quote=k in 'fs')]
                words += ['\\' + k for k in ('n', 'y', 't') if sw.get(k)]
            s0, _, c0, f0 = g[0]
            head = x[run_start(x, f0.start):f0.start]
            m = re.match(r'<w:r\b[^>]*>\s*((?:<w:rPr\b[^>]*/>|<w:rPr\b[^>]*>.*?</w:rPr>)?)', head, re.S)
            rpr = m.group(1) if m else ''
            body = ('<w:r>%s<w:fldChar w:fldCharType="begin"/></w:r><w:r>%s<w:instrText xml:space="preserve"> %s '
                    '</w:instrText></w:r><w:r>%s<w:fldChar w:fldCharType="separate"/></w:r>%s<w:r>%s<w:fldChar '
                    'w:fldCharType="end"/></w:r>') % (rpr, rpr, xesc(' '.join(words)), rpr, ''.join(shown), rpr)
            x = x[:s0] + x[s0:c0] + body + '</w:sdtContent></w:sdt>' + x[g[-1][1]:]
        doc.cache[part] = x
    return joined, made


def log_joined(joined, made):
    if joined:
        log("  注：%d 条相邻的 Word 引文（之间只有空格）合成了 %s，每条含多个文献，与其他文献管理软件保存这种引文的方式一致（用 --no-join，或在窗口中取消勾选“相邻的 Word 引文合成一条”，可分开保留）。" % (joined, plural(made, 'citation')))


def quick_look(path, mode, zotero_db=None):
    """What a Word file holds and whether the chosen task can run on it; nothing is written. For the window,
    which shows it as soon as a file is chosen. Returns a dict:
      level    'ok' (ready), 'note' (ready, with notes) or 'stop' (the task would stop)
      summary  one line;  lines  the details;  counts  {source: citations}
      suggest  the other conversion when only it has something to convert, else None"""
    res = {'level': 'stop', 'summary': '', 'lines': [], 'counts': {}, 'suggest': None, 'uncited': 0, 'join': 0}
    name = os.path.basename(path)
    try:
        doc = Docx(path)
        if mode in ('to-endnote', 'to-zotero', 'to-mendeley'):
            res['join'] = join_word_citations(doc, apply=False)[0]
        reader = Reader(doc)
    except Stop as e:
        res['summary'] = "无法读取此文件：见下文。"
        res['lines'] = ["文件：%s" % name, '  ' + str(e)]
        return res
    counts = {}
    for c in reader.cites:
        counts[c.source] = counts.get(c.source, 0) + 1
    res['counts'] = counts
    target = MODE_TARGET.get(mode, 'endnote')
    holds = citation_counts_text(counts) or "没有文献管理软件的引文"
    bibs = plural(len(reader.bibs), 'bibliography', 'bibliographies') if reader.bibs else "没有参考文献表"
    lines = ["文件：%s" % name, "  内容：%s；%s。" % (holds, bibs)]
    in_notes = sum(1 for c in reader.cites if c.part != doc.main)
    if in_notes:
        lines.append("  %s在脚注或尾注中。" % plural(in_notes, 'citation is', 'citations are'))
    st = zotero_doc_state(doc)
    if st['style'] and counts.get('zotero'):
        lines.append("  Zotero 样式：%s" % st['style'])
    problems = []
    for _, m in reader.problems:
        if m not in problems:
            problems.append(m)
    for part, kind in reader.blocked:
        m = ("一条 %s 引文（在 %s 中）无法转换（只能转换正文、脚注和尾注）。"
             % (MANAGER_NAME.get(kind.split('-')[0], kind), part))
        if m not in problems:
            problems.append(m)
    try:
        notes = doc_warnings(doc, reader, 'mendeley' if mode == 'to-mendeley' else target)
    except Exception as e:                              # a note must never hide the rest
        notes = ["注意事项的检查提前中止了（%s）。" % type(e).__name__]
    mine, blocking = 0, ''
    if mode in MODE_SOURCES:
        sources = MODE_SOURCES[mode]
        mine = sum(n for k, n in counts.items() if k in sources)
        other = {'to-endnote': 'to-zotero', 'to-zotero': 'to-endnote'}.get(mode)
        if not mine and other and any(k in MODE_SOURCES[other] for k in counts):
            res['suggest'] = other
        try:
            if mode in ('to-endnote', 'to-mendeley') and st['transfer']:
                raise Stop("文档是 Zotero 的转移格式（见下面的说明）。")
            stop_on_reader_problems(reader, sources, target)
            cites, works = collect_items(reader, sources)
            if cites:
                check_work_data(works)
            if mode == 'to-word':           # references shown only in the bibliography
                shown = {id(it.work) for c in cites for it in c.items if not it.hidden}
                res['uncited'] = len({id(it.work) for c in cites for it in c.items if it.hidden} - shown)
            elif cites:
                res['uncited'] = len(uncited_word_works(reader, argparse.Namespace(no_uncited=False)))
        except Stop as e:
            blocking = str(e).strip()
            if blocking.startswith('- '):
                blocking = blocking[2:]
    for m in problems:
        lines.append("  问题：" + m)
    if blocking and blocking not in problems and not any(blocking.lstrip('- ') in m for m in problems):
        lines.append("  问题：" + blocking)
    for m in notes:
        lines.append("  注：" + m)
    if mode == 'to-zotero' and mine:
        try:
            dbp = zotero_db_path(argparse.Namespace(zotero_db=zotero_db or None), required=False)
        except Stop as e:
            dbp, why = None, str(e)
        else:
            why = "未找到"
        if dbp:
            lines.append("  Zotero 数据库：%s；引文会链接到库中已有的条目。" % dbp)
        else:
            notes.append("Zotero 数据库：%s，所以引文不会链接到库中已有的条目，导入导入文件还会产生重复条目。请在“选项”中指定它（Zotero 在 设置 > 高级 > 文件和文件夹 中显示它的文件夹）。" % why)
            lines.append("  注：" + notes[-1])
    if mode in MODE_SOURCES:
        if mine and not blocking:
            res['level'] = 'note' if notes else 'ok'
            done = ("%s保持不变%.0s。" % (plural(counts.get(target), '%s citation' % (
                'Mendeley Cite' if target == 'mendeley-cite' else MANAGER_NAME.get(target, 'Word'))),
                'it is' if counts.get(target) == 1 else 'they are') if counts.get(target) else '')
            lines.append("可以了：点“运行”。" + done if done else "可以了：点“运行”。")
            res['summary'] = "%s；%s。可以了：点“运行”。%s" % (holds[0].upper() + holds[1:], bibs,
                                                              "见下面的注意事项。" if notes else '')
        elif mine:
            res['summary'] = "%s，但不能直接转换：见下文。" % (holds[0].upper() + holds[1:])
        elif res['suggest']:
            res['summary'] = "%s：这个方向没有可转换的。请选“%s”。" % (
                holds[0].upper() + holds[1:], MODE_NAME[res['suggest']])
        elif mode == 'to-mendeley' and counts.get('mendeley-cite'):
            res['summary'] = "%s：它们已经是 Mendeley 的引文。要转成 Zotero 或 EndNote，请选那个任务。" % (
                holds[0].upper() + holds[1:])
        elif mode == 'to-word' and counts.get('word'):
            res['summary'] = "%s：它们已经是 Word 自带引文。要转到某个文献管理软件，请选那个任务。" % (holds[0].upper() + holds[1:])
        else:
            res['summary'] = "没有可转换的：%s。%s" % (
                why_nothing(doc, reader, notes, st) or holds, "见下文。" if notes or problems else '')
    else:
        res['level'] = 'note' if notes or problems else 'ok'
        res['summary'] = '%s; %s.' % (holds[0].upper() + holds[1:], bibs) if counts else \
            "%s。%s" % (why_nothing(doc, reader, notes, st) or holds, "见下文。" if notes else '')
    res['lines'] = lines
    return res


def why_nothing(doc, reader, notes, st):
    """In a few words, what a file without convertible citations has instead ('' if nothing known)."""
    temps, _ = temp_citations(doc, reader)
    if temps:
        return "此文件中有 %s（EndNote 尚未排版），例如“%s”" % (
            plural(len(temps), 'EndNote temporary citation'), short(temps[0], 30))
    for sign, what, _, _ in LINK_SIGNS:
        if any(sign in n for n in notes):
            return "此文件只有链接（%s），因为它是从 Google 文档下载的" % what
    if st['transfer']:
        return "此文件中的 Zotero 引文是转移格式，须先在 Word 中刷新"
    if st['bookmarks']:
        return "此文件中的 Zotero 引文存成了书签，而不是域"
    if reader.others:
        return "此文件中有来自 %s 的引文，本程序无法读取" % '、'.join(sorted(reader.others))
    if any(n.startswith('The bibliography is plain text') for n in notes):
        return "此文件中有纯文本的参考文献表，但没有引文域"
    if any(n.startswith('Word\'s source list') for n in notes):
        return "此文件中有 Word 源列表，但正文中没有 Word 引文"
    return ''


def collect_items(reader, sources):
    cites = [c for c in reader.cites if c.source in sources]
    works = []
    for c in cites:
        for it in c.items:
            if it.work not in works:
                works.append(it.work)
    return cites, works


def uncited_word_works(reader, args):
    """Works for the sources in Word's source list that the text does not cite. Word's bibliography lists every
    source in that list, so they come along unless --no-uncited is given."""
    if getattr(args, 'no_uncited', False) or not reader.word_sources or not (
            any(c.source == 'word' for c in reader.cites) or any(b.source == 'word' for b in reader.bibs)):
        return []                  # no Word citation or Word bibliography made use of the list
    cited = {it.work.ident[1] for c in reader.cites if c.source == 'word' for it in c.items
             if it.work.ident and it.work.ident[0] == 'word'}
    out = []
    for tag, d in reader.word_sources.items():
        if tag not in cited and d:
            w = Work('word')
            w.ident, w.csl, w.uncited = ('word', tag), dict(d), True
            out.append(w)
    return out


def log_cited(groups):
    """'6 different references cited', and the uncited sources from Word's source list that come along."""
    un = sum(1 for g in groups if g.uncited)
    log("  引用了 %s" % plural(len(groups) - un, 'different reference'))
    if un:
        log("  %s来自 Word 的源列表、正文未引用，也会带过去%.0s（Word 的参考文献表列出了它们%.0s）"
            % (plural(un, 'source'), 'comes' if un == 1 else 'come', 'it' if un == 1 else 'them'))


def check_work_data(works):
    bad = [w for w in works if not w.csl]
    if bad:
        raise Stop("%s在文档中没有文献数据。可能的原因：它们是旧版 Zotero 或 Mendeley 插入的，只存了指向库的链接。做法：打开那个库，在 Word 中打开文档，点 Zotero > Refresh（或 Mendeley > Refresh），保存后再运行。" % plural(len(bad), 'citation'))


def new_source_notes(reader, cites, carried=True):
    """Notes for Word's own citations and Citavi citations. carried: the sources in Word's source list that the
    text does not cite come along."""
    notes = []
    if any(c.source == 'citavi' for c in cites):
        notes.append("读取 Citavi 引文是试验性功能：依据公开的 Citavi 格式说明编写，用生成的文件测试过，尚未在很多 Citavi 生成的文件上测试。请逐条核对转换后的文献，有问题请报告。目标中没有对应字段的 Citavi 数据，以“Citavi …: …”行保存在备注中。")
    if any(c.source == 'word' for c in cites):
        notes.append("读取 Word 自带引文（引用 > 插入引文）是新功能；请核对转换后的文献。")
        cited = {w.ident[1] for c in cites if c.source == 'word' for it in c.items for w in [it.work]
                 if w.ident and w.ident[0] == 'word'}
        extra = [k for k in reader.word_sources or {} if k not in cited]
        if extra:
            one = len(extra) == 1
            notes.append("Word 源列表中有 %s%.0s在正文中未被引用（%s）。Word 的参考文献表列出了该列表中的每个源，%s" % (
                             plural(len(extra), 'source'), 'is' if one else 'are',
                             '; '.join(csl_label(reader.word_sources[k]) for k in extra[:5]) +
                             ('; ...' if len(extra) > 5 else ''),
                             ("所以它们也会带过去%.0s（用 --no-uncited，或在窗口中取消勾选“Word 源列表中未引用的源”，可不带%.0s）。" % ('it comes' if one else 'they come', 'it' if one else 'them')) if carried else
                             "但按要求%.0s不带过去（--no-uncited）。" % ('it is' if one else 'they are')))
    return notes


def report_notes(cites):
    notes = []
    for c in cites:
        if c.props.get('dontUpdate'):
            notes.append("第 %d 条引文被手动修改过（“%s”）；它会重新生成，如果仍需要这处修改，请重做。" % (c.n, short(plain(c.props.get('plainCitation', '')), 50)))
    return notes


def write_report(path, args):
    if getattr(args, 'check', False):
        return
    try:
        with open(path, 'w', encoding='utf-8') as f:
            f.write('\n'.join(log.lines) + '\n')
        print("报告已保存：%s" % path)
    except OSError:
        pass


def bib_summary(reader, sources):
    out = []
    for b in reader.bibs:
        if b.source not in sources:
            continue
        d = b.data or {}
        if d.get('uncited'):
            out.append("Zotero 参考文献表中有 %s%.0s在正文中未被引用；EndNote 会把它们%.0s去掉（可在 EndNote 中用 Edit & Manage Citations > Show Only in Bibliography 加上%.0s）。"
                       % (plural(len(d['uncited']), 'reference'), 'is' if len(d['uncited']) == 1 else 'are',
                          'it' if len(d['uncited']) == 1 else 'them', 'it' if len(d['uncited']) == 1 else 'them'))
        if d.get('custom'):
            out.append("Zotero 参考文献表中有 %s%.0s被手动修改过；EndNote 会重新生成%.0s。"
                       % (plural(len(d['custom']), 'entry', 'entries'),
                          'was' if len(d['custom']) == 1 else 'were', 'it' if len(d['custom']) == 1 else 'them'))
        if d.get('omitted'):
            out.append("从 Zotero 参考文献表中删去的 %s会出现在 EndNote 的参考文献表中。"
                       % plural(len(d['omitted']), 'reference'))
    return out


def out_name(args, suffix):
    if not args.out:
        return base_out(args, suffix, '.docx')
    own = os.path.splitext(args.document)[1].lower()
    stem, ext = os.path.splitext(args.out)
    if own in ('.docm', '.dotx', '.dotm') and ext.lower() != own:
        log("  注：转换后的文件和原文件一样以 %s 结尾，因为 Word 只按这个扩展名打开 %s 文件。" % (own, own))
        return stem + own
    return args.out


def base_out(args, suffix, ext):
    stem, own = os.path.splitext(args.document)
    if ext == '.docx' and own.lower() in ('.docm', '.dotx', '.dotm'):
        ext = own                 # a macro-enabled file or template keeps its kind
    return stem + suffix + ext


NUMBERED_CITATION = re.compile(r'^[\s\[\](){}]*\d+(?:\s*[-\u2013\u2014,;]\s*\d+)*[\s\[\](){}.,]*$')


def no_author(d):
    return not (csl_names(d, 'author') or csl_names(d, 'editor'))


def temp_author_missing(g):
    """Has this reference's EndNote temporary citation no author part ({, 2026 #12})? The part is the first of the
    record's Authors: a film's director is there, but not the editors of a Generic record, which are its Secondary
    Authors. Before EndNote has the record, the record Citeranto writes for it is asked."""
    r = g.record
    if r is not None and 'authors' in r:
        authors = r['authors'] or []
    else:
        authors = en_view_from_csl(g.csl, en_type='Generic' if mendeley_generic(g) else None).get('authors') or []
    return not (authors and en_temp_author(authors[0]))


def invisible_exclusions(cites):
    """Drop "exclude author" from references without an author in citations shown as numbers. A numbered style
    shows no difference, and EndNote sets it by itself: it formats {, 2020 #12}, the temporary citation of a
    reference without an author, as if the author had been removed. In an author-date style it hides the title
    that stands in for the author, so these citations showed only the year ("(2026; 2026)"). Returns a note, or ''."""
    n = set()
    for c in cites:
        shown = clean(plain(c.props.get('plainCitation') or ''))
        if not shown or not NUMBERED_CITATION.match(shown) or max(int(x) for x in re.findall(r'\d+', shown)) >= 1000:
            continue                     # not a number, or a year: "(2025)"
        for it in c.items:
            g = it.work.group
            if it.suppress_author and not it.author_year and no_author(g.csl if g is not None else it.work.csl):
                it.suppress_author = False
                n.add(id(g))
    if not n:
        return ''
    return ("%s没有作者，却在显示为编号的引文中设了“exclude author”（不显示作者）。这在编号样式中不起作用，EndNote 也会为这类文献自动设置；著者-出版年样式则只会显示年份。已去掉这一设置。" % plural(len(n), 'reference'))


def cmd_to_endnote(args):
    doc = Docx(args.document)
    joined = (0, 0) if getattr(args, 'no_join', False) else join_word_citations(doc)
    reader = Reader(doc)
    describe_reader(reader, doc)
    log_joined(*joined)
    st = zotero_doc_state(doc)
    sources = ('zotero', 'mendeley', 'mendeley-cite', 'word', 'citavi')
    if st['transfer']:
        raise Stop("文档是 Zotero 的转移格式。请在 Word 中打开它，点 Zotero > Refresh，保存后再运行。")
    stop_on_reader_problems(reader, sources, 'endnote')
    cites, works = collect_items(reader, sources)
    if not cites:
        if st['bookmarks']:
            raise Stop("Zotero 引文存成了书签。在 Word 中点 Zotero > Document Preferences，取消勾选“引注存储为书签”，保存后再运行。")
        no_citations_stop(doc, reader, "Zotero、Mendeley、Citavi 或 Word 引文", 'endnote')
    check_work_data(works)
    works += uncited_word_works(reader, args)
    _, en_works = collect_items(reader, ('endnote',))
    groups = [g for g in group_works(works + [w for w in en_works if w.csl])
              if any(w.source in sources for w in g.works)]
    for i, g in enumerate(groups, 1):
        g.n = i
        g.en_recs = sorted({w.en['rec'] for w in g.works if w.source == 'endnote' and w.en and w.en.get('rec')},
                           key=lambda r: to_int(r) or 0)
    log_cited(groups)
    dw = data_warnings(groups)
    if dw:
        log("文献数据中可能的错误（来自文献管理软件；请在那里更正，在 Word 中刷新引文，然后再运行）：")
        for x in dw:
            log('   ' + x)
    for g in groups:
        items = {tuple(sorted(w.uris)) for w in g.works if w.uris and w.source != 'endnote'}
        if len(items) > 1:
            log("  注：%s通过 %s被引用（在不同的库中？）；一条 EndNote 记录会供它们共用。"
                % (g.label(), plural(len(items), 'library item')))
    notes = report_notes(cites) + bib_summary(reader, sources)
    x = invisible_exclusions(cites)
    if x:
        notes.append(x)
    shortened = sorted({a.split(',,')[0] for g in groups for a in (en_view_from_csl(g.csl).get('authors') or [])[:1]
                        if ',,' in a})
    if shortened:
        notes.append("EndNote 对名称中带逗号的团体作者只显示逗号前的部分，所以正文引文会显示为“%s”（这是 EndNote 的限制；参考文献表显示全名）。"
                     % '", "'.join(short(x, 50) for x in shortened[:3]))
    n_en = sum(1 for c in reader.cites if c.source == 'endnote')
    if n_en:
        notes.append("文档中还有 %s，保持不变%.0s%.0s。" % (
            plural(n_en, 'EndNote citation'), 'it is' if n_en == 1 else 'they are', 'it is' if n_en == 1 else 'they are'))
    if any(c.source == 'mendeley-cite' for c in cites):
        notes.append("对 Mendeley Cite 的支持是新功能；请核对转换后的引文。")
    notes += new_source_notes(reader, cites, carried=not getattr(args, 'no_uncited', False))
    if args.record_only:
        notes.append("--record-only：著者-出版年样式中 {#12} 在正文里什么也不显示；只在编号样式中使用它。")

    def check_document_first():
        try:
            preflight(doc, reader, cites, sources)
        except Stop as e:
            raise Stop("%s\n未写出任何文件，导入文件也没有：请先解决这个问题，这样 EndNote 有了这些文献后就能写出 Word 文件。" % e, e.code)
    if not args.library:
        check_document_first()
        known = [g for g in groups if g.en_recs]
        todo = [g for g in groups if not g.en_recs]
        if known:
            notes.append("%s也被文档中已有的 EndNote 引文引用，所以没有写进导入文件%.0s（它们应已在 EndNote 库中%.0s）。"
                         % (plural(len(known), 'reference is', 'references are'),
                            'it is' if len(known) == 1 else 'they are', 'it' if len(known) == 1 else 'they'))
        if not todo:
            for n in notes:
                log("  注：" + n)
            log("不需要导入任何文献。下一步：在 EndNote 中用 File > Export 把库导出为 XML，然后运行：to-endnote \"%s\" \"<导出的 .xml>\"" % os.path.basename(doc.path))
            return 3
        return endnote_import_only(args, doc, todo, notes, "所有被引用的文献" if not known else
                                   "尚未被 EndNote 引用的文献")

    recs, fmt = read_endnote_export(args.library)
    log("库的导出文件：%s（%s，%s）" % (os.path.basename(args.library), 'EndNote XML' if fmt == 'xml'
                                         else "RIS 文本", plural(len(recs), 'record')))
    if not recs:
        raise Stop("%s 中没有找到任何记录。" % args.library)
    if fmt == 'xml' and any(not r['rec'] for r in recs):
        apps = sorted({r['app'] or 'unknown' for r in recs if not r['rec']})
        raise Stop("%s 中的记录没有 EndNote 记录号（生成者：%s）。请用 EndNote 自己导出的文件（File > Export，类型 XML），不要用 Zotero 或本程序生成的。"
                   % (args.library, ', '.join(apps)))
    if fmt == 'ris' and any(not r['rec'] for r in recs):
        raise Stop("RIS 文件没有 ID 行（记录号）。请在 EndNote 中用输出样式“RefMan (RIS) Export”导出，最好改为导出 XML。")
    seen, dup = set(), set()
    for r in recs:
        (dup if r['rec'] in seen else seen).add(r['rec'])
    if dup:
        raise Stop("%s 中的记录号有重复（%s）。这个文件可能合并了不同库的导出。"
                   % (args.library, ', '.join(sorted(dup, key=lambda s: to_int(s) or 0)[:10])))
    dbids = sorted({r['dbid'] for r in recs if r['dbid']})
    if len(dbids) > 1:
        raise Stop("%s 混有来自 %d 个 EndNote 库的记录。请只从要配合 Word 使用的那个库导出。" % (args.library, len(dbids)))
    if fmt == 'ris':
        notes.append("导出文件是 RIS 文本，所以无法核对文献类型和标题格式；导出为 XML 可完整核对。")

    index = Index([Ref.from_en(r) for r in recs])
    hows, missing, ambiguous, dup_notes = {}, [], [], []
    for g in groups:
        cands, how = index.find(g)
        if index.rejected:
            dup_notes.append("%s：记录 %s 的 DOI 相同但标题不同，所以当作另一篇文献。"
                             % (g.label(), ', '.join('#' + r.rec for r in index.rejected)))
        if not cands:
            missing.append(g)
            continue
        best, others = pick(cands)
        if best is None:
            ambiguous.append((g, cands))
            continue
        if others:
            dup_notes.append("%s：库中有重复记录（%s）；使用记录 %s。如果要在 EndNote 中删除重复记录，请保留这一条（或先删除，再导出并重新运行）：引用了已删除记录的引文会找不到。"
                             % (g.label(), ', '.join(r.rec for r in [best] + others), best.rec))
        g.record, g.how = best.obj, how
        hows[how] = hows.get(how, 0) + 1
        if g.en_recs and best.rec not in g.en_recs:
            dup_notes.append("%s：文档中已有的 EndNote 引文指向记录 %s，但在提供的库中它是记录 %s（这些引文可能来自另一个库）。如果 EndNote 把它列了两次，请用 Edit & Manage Citations 替换旧引文。"
                             % (g.label(), ', '.join('#' + r for r in g.en_recs), '#' + best.rec))
    used = {}
    for g in groups:
        if g.record is not None:
            used.setdefault(g.record['rec'], []).append(g)
    clash = {rec: gs for rec, gs in used.items() if len(gs) > 1}
    log("在库中找到：%d / %d（%s）" % (sum(hows.values()), len(groups),
                                                 '，'.join('%s %d 条' % (h, n) for h, n in hows.items()) or '无'))
    for n in dup_notes:
        log("  注：" + n)
    stop = False
    for g, cands in ambiguous:
        log("  有多条记录可能是这篇文献（%s）：%s" % (', '.join('#' + r.rec for r in cands), g.label()))
        stop = True
    for rec, gs in clash.items():
        log("  记录 #%s 与 %s相符：" % (rec, plural(len(gs), 'different reference')))
        for g in gs:
            log('     %s' % g.label())
        stop = True
    if stop:
        raise Stop("未写出任何文件。请在 EndNote 中让上面的记录不再含糊（合并或删除重复记录，或更正标题），重新导出后再运行。")
    if missing:
        log("库中没有：%s" % plural(len(missing), 'reference'))
        for g in missing[:30]:
            log('   %s' % g.label())
        if len(missing) > 30:
            log('   …')
        check_document_first()
        return endnote_import_only(args, doc, missing, notes, "缺少的文献")

    # ---- every reference is in the library: check, then write
    log("用文档中存的文献数据核对库中的记录：")
    n_diff, terms = 0, {}
    for g in sorted(groups, key=lambda g: to_int(g.record['rec']) or 0):
        for w in g.works:
            if w.source not in sources:
                continue
            rt = g.record.get('type') or ''
            # a record of a type of newer EndNote versions (Citeranto writes the classic type nearest to it):
            # compare the fields as that type has them
            newer = rt in EN_TYPES and rt not in EN_TYPE_NUM and EN_TO_CSL.get(rt) == w.csl.get('type')
            # a Mendeley Generic says no more than "a document" (the import file makes it an EndNote Generic):
            # compare the fields as the library record's type has them, not as a journal article's
            vague = mendeley_generic(g) and rt in EN_TYPES
            exp = en_view_from_csl(w.csl, en_type=rt if newer or vague else None)
            exp['_csl_type'] = w.csl.get('type', '')
            diffs = compare(exp, g.record, fmt)
            if diffs:
                n_diff += 1
                log('  #%s %s' % (g.record['rec'], w.label()))
                for d in diffs:
                    log('      ' + d)
            if fmt == 'xml':
                t = term_list_issue(exp, g.record)
                if t and t[0]:
                    terms[t[0]] = t
    log('  %s' % ('%s。' % plural(n_diff, 'reference differs', 'references differ') if n_diff else "全部一致。"))
    if n_diff:
        log("  可能的原因：在 Word 中最后一次更新引文之后，文献在文献管理软件或 EndNote 中被修改过，或 EndNote 记录来自更早的导入。EndNote 会使用它自己的记录。如果文档中的值是对的，请在 EndNote 中更正这些记录（或删除后重新导入），再导出并重新运行。")
    if terms:
        log("期刊缩写：%s在 EndNote 的 Journals 术语表中的缩写与文档中存的不同。打印缩写的样式会使用术语表：" %
            plural(len(terms), 'journal'))
        for full, want, have in sorted(terms.values()):
            log("   %s：文档中为“%s”；术语表中为“%s”" % (full, want, have or '（无）'))
        if not args.check:
            tpath = free_name(base_out(args, '_EndNote_journal_terms', '.txt'))
            with open(tpath, 'w', encoding='utf-8', newline='\r\n') as f:
                for full, want, have in sorted(terms.values()):
                    if looks_swapped(full, want):
                        log("   （未写进术语文件：“%s”和“%s”看起来颠倒了；请先在文献管理软件中更正）" % (full, want))
                        continue
                    f.write('%s\t%s\t%s\n' % (full, want, re.sub(r'\.(?=\s|$)', '', want).replace('.', '')))
            log("  已写出：%s。用法：在 EndNote 中打开 Library > Open Term Lists > Journals Term List（旧版本在 Tools 菜单中）；删除这些期刊；在 Lists 选项卡上点 Import List，选这个文件。" % tpath)
            if any(ord(ch) > 127 for t in terms.values() for ch in t[0] + t[1]):
                log("  （有些名称带重音符号；导入后请在术语表中核对。）")
    x = no_author_note(cites, args)
    for n in ([x] if x else []) + notes:
        log("  注：" + n)
    for w in doc_warnings(doc, reader, 'endnote'):
        log("  注：" + w)
    if n_diff and args.strict:
        raise Stop("--strict：文献有不一致，所以未写出任何文件。")

    edits, cite_notes, spans = {}, [], {}
    # sources in Word's source list that the text does not cite: EndNote citations shown only in the bibliography,
    # where the old bibliography was (or after the last citation)
    un = [g for g in groups if g.uncited]
    hidden_runs, in_bib = '', any(b.source in sources for b in reader.bibs)
    if un:
        texts = []
        for g in un:
            it = Item(g.works[0])
            it.hidden = True
            texts.append(temp_citation([it], args.record_only)[0])
        hidden_runs = '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % xesc(''.join(texts))
        cite_notes.append("Word 源列表中的 %s%.0s写成了只在参考文献表中显示的 EndNote 引文（%s，即 EndNote 的“Show Only in Bibliography”），位置在%s。" % (
                              plural(len(un), 'uncited source'), 'is' if len(un) == 1 else 'are', short(texts[0], 40),
                              "原参考文献表处" if in_bib else "最后一条引文之后"))
    # Zotero has no "Author (Year)" citation; people (and to-zotero) write an author-only citation
    # followed by the same reference with "Omit Author". EndNote's form for that is @author-year.
    paired, skip = {}, set()
    for c1, c2 in zip(cites, cites[1:]):
        if (args.record_only or c1.part != c2.part or c1.field is None or c2.field is None or c1.field.simple
                or c2.field.simple or len(c1.items) != 1 or len(c2.items) != 1 or id(c1) in skip):
            continue
        i1, i2 = c1.items[0], c2.items[0]
        if not (i1.author_only and i2.suppress_author and i1.work.group is i2.work.group):
            continue
        x = doc.read(c1.part)
        a1, b1, pre1, post1 = run_bounds(x, c1.field, "第 %d 条引文" % c1.n)
        a2, b2, pre2, post2 = run_bounds(x, c2.field, "第 %d 条引文" % c2.n)
        gap = x[b1:a2] if b1 <= a2 else None
        if gap is None or PARA_OPEN.search(gap) or '</w:p>' in gap or 'w:fldChar' in gap or '<w:instrText' in gap:
            continue
        rest = re.sub(r'<w:proofErr\b[^>]*/>', '', KEEP_MARKERS.sub('', gap))
        rest = re.sub(r'<w:r\b[^>]*>\s*(?:<w:rPr\b[^>]*/>|<w:rPr\b[^>]*>.*?</w:rPr>)?\s*'
                      r'(?:<w:t\b[^>]*>\s*</w:t>\s*)*</w:r>', '', rest, flags=re.S)
        if rest.strip() or post1 or pre2:      # only spaces may stand between the two
            continue
        paired[id(c1)] = (c2, a1, b2)
        skip.add(id(c2))
    for c in cites:
        if id(c) in skip:
            continue
        x = doc.read(c.part)
        what = "第 %d 条引文" % c.n
        if c.part not in spans:
            spans[c.part] = tracked_spans(x)
        if id(c) in paired:
            c2, a, b = paired[id(c)]
            it = Item(c2.items[0].work)
            for k in ('locator', 'label', 'suffix'):
                setattr(it, k, getattr(c2.items[0], k))
            it.prefix = c.items[0].prefix or c2.items[0].prefix
            text, nn = temp_citation([it], False, author_year=True)
            cite_notes += ["第 %d 条引文：%s" % (c.n, n) for n in nn]
            cite_notes.append("第 %d 和 %d 条引文（先是作者，再是“省略作者”的年份）合成了一条 EndNote“Author (Year)”引文。" % (c.n, c2.n))
            run = '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (citation_rpr(result_runs(x, c.field)),
                                                                       xesc(text))
            _, _, pre, _ = run_bounds(x, c.field, what)
            _, _, _, post = run_bounds(x, c2.field, what)
            check_span(x, a, b, what)
            check_tracked(x, spans[c.part], a, b, what)
            tail = hidden_runs if not in_bib and c2 is cites[-1] else ''
            edits.setdefault(c.part, []).append((a, b, pre + run + kept_markers(x, a, b) + tail + post))
            continue
        text, nn = temp_citation(c.items, args.record_only)
        cite_notes += ["第 %d 条引文：%s" % (c.n, n) for n in nn]
        if c.field is not None:
            a, b, pre, post = run_bounds(x, c.field, what)
            shown, ca, cb = result_runs(x, c.field), a, b
        else:
            a, b, pre, post, shown, ca, cb = sdt_cite_bounds(x, c.sdt, what)
        run = '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (citation_rpr(shown), xesc(text))
        check_span(x, ca, cb, what)
        check_tracked(x, spans[c.part], a, b, what)
        tail = hidden_runs if not in_bib and c is cites[-1] else ''
        edits.setdefault(c.part, []).append((a, b, pre + run + kept_markers(x, a, b) + tail + post))
    for b in reader.bibs:
        if b.source not in sources:
            continue
        x = doc.read(b.part)
        inner, hidden_runs = hidden_runs, ''          # only the first bibliography gets them
        if args.place_bibliography:
            inner += ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> '
                      'ADDIN EN.REFLIST </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
                      '<w:r><w:fldChar w:fldCharType="end"/></w:r>')
        edits.setdefault(b.part, []).append(bib_edit(x, b, "参考文献表", inner))
    for n in cite_notes:
        log("  注：" + n)
    new_parts = {}
    for part, ed in edits.items():
        new = unwrap_emptied_sdts(apply_edits(doc.read(part), ed))
        well_formed(new, part)
        new_parts[part] = new
    left = 0
    for part, x in new_parts.items():
        fs, _, _ = scan_fields(x)
        left += sum(1 for f in fs if classify(f.instr) in ('zotero', 'mendeley', 'zotero-bibl', 'mendeley-bibl',
                                                              'word', 'word-bibl', 'citavi', 'citavi-bibl'))
        left += sum(1 for s in scan_sdts(x) if s[2].upper().startswith('MENDELEY_'))
    if left:
        raise Stop("转换后的文档中留下了 %s；未写出任何文件。请报告此问题。"
                   % plural(left, 'Zotero/Mendeley field'))
    if args.check:
        log("只检查（--check）：未写出任何文件。")
        return 0
    out = free_name(out_name(args, '_EndNote'))
    doc.write(out, new_parts)
    log("已写出：%s" % out)
    log("下一步：打开 EndNote 库；在 Word 中打开这个文件；选样式；点 Update Citations and Bibliography。")
    if not args.record_only:
        log("      临时引文形如 {Smith, 2020 #12}；EndNote 可按任何样式排版它们。")
    write_report(base_out(args, '_EndNote_report', '.txt'), args)
    return 0


def looks_swapped(full, abbr):
    """Journal name and abbreviation the wrong way round ("Pencils Ribbons" / "Pencils and Ribbons")."""
    f, a = norm_title(full), norm_title(abbr)
    return bool(f and a) and len(a) > len(f) and (journal_like(f, a) or set(f.split()) <= set(a.split()))


# the name of a file this tool writes (Draft_Zotero_import_2.json ...): a reference with such a title is no reference
TOOL_FILE_TITLE = re.compile(r'_(?:Zotero|EndNote|Mendeley|Word)_(?:import|tags|report|journal_terms)(?:_\d+)?'
                             r'(?:\.(?:json|xml|js|txt))?$', re.I)


def data_warnings(groups):
    """Likely mistakes in the reference data itself (they come from Zotero/Mendeley, not from this tool)."""
    out = []
    names = {}
    fullfam = lambda n: clean(' '.join(x for x in (n.get('non-dropping-particle'), n.get('family')) if x))
    for g in groups:
        for n in g.csl.get('author') or []:
            if isinstance(n, dict) and n.get('family') and n.get('given'):
                names.setdefault(fold(clean(n['given'])), set()).add(fullfam(n))
    for g in groups:
        d, lab, w = g.csl, g.label(), []
        full = plain(d.get('container-title'))
        abbr = plain(d.get('container-title-short') or d.get('journalAbbreviation'))
        if full and abbr and looks_swapped(full, abbr):
            w.append("期刊“%s”和缩写“%s”看起来颠倒了" % (full, abbr))
        for n in d.get('author') or []:
            if not isinstance(n, dict):
                continue
            fam, giv = fullfam(n), clean(n.get('given'))
            if re.match(r'^[A-Z]\.\s', fam):
                w.append("作者“%s, %s”：姓中有首字母缩写" % (fam, giv))
            for other in names.get(fold(giv), ()):
                if other != fam and other.lower().endswith(' ' + fam.lower()):
                    w.append("作者“%s, %s”在另一篇文献中是“%s, %s”" % (fam, giv, other, giv))
        if d.get('type') == 'article-journal' and d.get('volume') and not d.get('page') and not d.get('number'):
            w.append("期刊文章有卷号，但没有页码或文章编号")
        if TOOL_FILE_TITLE.search(plain(d.get('title'))):
            w.append("标题是本工具写出的文件名：多半是错误条目，是把那个文件当作文档加进文献管理软件时产生的。请在那里删除它，并删除它在 Word 中的引文")
        lang = clean(d.get('language')).lower()
        if lang[:2] in ('zh', 'ja', 'ko') and not re.search(r'[\u2e80-\u9fff\uac00-\ud7af]', plain(d.get('title'))):
            w.append("语言是“%s”，但标题中没有中文、日文或韩文" % lang)
        out += ['%s: %s' % (lab, x) for x in dict.fromkeys(w)]
    return out


def zotero_data_dirs():
    """Folders that may hold zotero.sqlite: the data directory set in Zotero (Settings > Advanced > Files and
    Folders, which Zotero keeps in prefs.js), then the default Zotero folder in the home folder."""
    home = os.path.expanduser('~')
    out = []
    appdata = os.environ.get('APPDATA')
    for folder in ([os.path.join(appdata, 'Zotero', 'Zotero', 'Profiles')] if appdata else []) + [    # Windows
            os.path.join(home, 'Library', 'Application Support', 'Zotero', 'Profiles'),             # macOS
            os.path.join(home, '.zotero', 'zotero')]:                                               # Linux
        for prefs in sorted(glob.glob(os.path.join(glob.escape(folder), '*', 'prefs.js'))):
            try:
                with open(prefs, encoding='utf-8', errors='replace') as f:
                    text = f.read()
            except OSError:
                continue
            if re.search(r'user_pref\("extensions\.zotero\.useDataDir",\s*false\)', text):
                continue
            m = re.search(r'user_pref\("extensions\.zotero\.dataDir",\s*"((?:[^"\\]|\\.)*)"\)', text)
            if m:
                try:
                    out.append(json.loads('"%s"' % m.group(1)))
                except ValueError:
                    pass
    out += [os.path.join(home, 'Zotero'), os.path.join(os.environ.get('USERPROFILE', '') or home, 'Zotero')]
    return [d for d in dict.fromkeys(out) if d]


def zotero_db_path(args, required=True):
    """Zotero's database: --zotero-db, else where Zotero keeps it. None if not found and not required.
    The environment variable CITERANTO_ZOTERO_DB can name it, or be "none" to stop the search (the tests)."""
    given = getattr(args, 'zotero_db', None)
    if given:
        if not (os.path.isfile(given) or os.path.isfile(os.path.join(given, 'zotero.sqlite'))):
            raise Stop("--zotero-db：未找到：%s" % given)
        return given
    env = os.environ.get('CITERANTO_ZOTERO_DB', '')
    found = ([] if env.lower() == 'none' else [env] if env else
             [os.path.join(d, 'zotero.sqlite') for d in zotero_data_dirs()])
    for p in found:
        if os.path.isfile(p) or os.path.isfile(os.path.join(p, 'zotero.sqlite')):
            return p
    if not required:
        return None
    raise Stop("在通常的位置没有找到 Zotero 的数据库（zotero.sqlite）（标签和分类需要它）。在 Zotero 中，编辑 > 设置 > 高级 > 文件和文件夹 显示数据目录；请指定其中的 zotero.sqlite：--zotero-db \"<那个文件夹>\\zotero.sqlite\"，或在窗口的“Zotero 数据库”中指定。")


class zotero_db_copy:
    """with zotero_db_copy(path) as con: a connection to a copy of Zotero's database, so that the database
    itself is never touched and Zotero can stay open."""

    def __init__(self, path):
        self.path = os.path.join(path, 'zotero.sqlite') if os.path.isdir(path) else path
        self.tmp = None

    def __enter__(self):
        self.tmp = tempfile.mkdtemp(prefix='citeranto_')
        copy = os.path.join(self.tmp, 'zotero.sqlite')
        try:
            shutil.copyfile(self.path, copy)
            if os.path.isfile(self.path + '-wal'):         # changes Zotero has not yet written into the file
                shutil.copyfile(self.path + '-wal', copy + '-wal')
            self.con = sqlite3.connect(copy)
            self.con.execute('SELECT count(*) FROM sqlite_master').fetchall()
        except (OSError, sqlite3.Error) as e:
            self.__exit__()
            raise Stop("无法读取 Zotero 的数据库（%s）：%s。请关闭 Zotero 后再运行。"
                       % (e, self.path))
        return self.con

    def __exit__(self, *exc):
        if getattr(self, 'con', None) is not None:
            self.con.close()
            self.con = None
        shutil.rmtree(self.tmp, ignore_errors=True)
        return False


def zotero_library_items(path):
    """Every item of every library in Zotero's database (not the trash, not feeds), as CSL-like data for
    finding references: type, title, DOI, URL, year, first creator, journal or book, volume, first page, Extra
    (as note, where the import marker is) and, as "id", the Zotero address that links a citation to the item."""
    with zotero_db_copy(path) as con:
        try:
            q = lambda sql: con.execute(sql).fetchall()
            names = {r[0] for r in q("SELECT name FROM sqlite_master WHERE type IN ('table', 'view')")}
            table = lambda *ts: next((t for t in ts if t in names), ts[-1])
            account = dict(q("SELECT key, value FROM settings WHERE setting='account'"))
            user = 'users/%s' % (account.get('userID') or 'local/%s' % (account.get('localUserKey') or 'unknown'))
            where = {lid: user for lid, typ in q('SELECT libraryID, type FROM libraries') if typ == 'user'}
            label = {lid: "我的文库" for lid in where}
            for gid, lid, gname in q('SELECT groupID, libraryID, name FROM groups'):
                where[lid], label[lid] = 'groups/%s' % gid, gname
            types = dict(q('SELECT itemTypeID, typeName FROM %s' % table('itemTypesCombined', 'itemTypes')))
            fields = dict(q('SELECT fieldID, fieldName FROM %s' % table('fieldsCombined', 'fields')))
            base = {(t, f): b for t, b, f in q('SELECT itemTypeID, baseFieldID, fieldID FROM %s'
                                               % table('baseFieldMappingsCombined', 'baseFieldMappings'))}
            trash = {r[0] for r in q('SELECT itemID FROM deletedItems')}
            items = {}
            for iid, tid, lid, key in q('SELECT itemID, itemTypeID, libraryID, key FROM items'):
                zt = types.get(tid)
                if lid in where and iid not in trash and zt not in (None, 'note', 'attachment', 'annotation'):
                    items[iid] = (tid, 'http://zotero.org/%s/items/%s' % (where[lid], key), zt, {}, label[lid])
            for iid, fid, val in q('SELECT itemID, fieldID, value FROM itemData JOIN itemDataValues '
                                   'USING (valueID)'):
                it = items.get(iid)
                if it is not None:
                    for name in (fields.get(fid), fields.get(base.get((it[0], fid)))):
                        if name:
                            it[3][name] = val if isinstance(val, str) else str(val)
            first = {}
            for iid, last, given, mode in q('SELECT itemID, lastName, firstName, fieldMode FROM itemCreators '
                                            'JOIN creators USING (creatorID) ORDER BY itemID, orderIndex DESC'):
                first[iid] = {'literal': last or ''} if mode == 1 else {'family': last or '', 'given': given or ''}
        except sqlite3.Error as e:
            raise Stop("无法读取 Zotero 的数据库（%s）。请关闭 Zotero 后再运行，或改为提供 Zotero 库的 CSL JSON 导出文件。" % e)
    out = []
    for iid, (tid, uri, zt, z, lib) in items.items():
        d = {'id': uri, 'type': ZOTERO_CSL_TYPE.get(zt, ''), '_library': lib}
        for var, field in (('title', 'title'), ('DOI', 'DOI'), ('URL', 'url'), ('container-title', 'publicationTitle'),
                           ('container-title-short', 'journalAbbreviation'), ('volume', 'volume'), ('page', 'pages'),
                           ('note', 'extra')):
            if z.get(field):
                d[var] = z[field]
        date = z.get('date') or ''          # Zotero keeps "2020-05-00 May 2020": the parsed date, then the text
        m = re.match(r'(\d{4})-\d\d-\d\d(?: |$)', date)
        year = m.group(1) if m and m.group(1) != '0000' else \
            (re.findall(r'(?<!\d)(\d{4})(?!\d)', date[11:] if m else date) or [''])[0]
        if year:
            d['issued'] = {'date-parts': [[int(year)]]}
        if iid in first:
            d['author'] = [first[iid]]
        out.append(d)
    return out


def note_text(h):
    """A Zotero note (HTML) as plain text."""
    h = re.sub(r'(?i)<br\s*/?>|</(?:p|div|li|h[1-6]|tr|blockquote|pre)>', '\n', h or '')
    h = re.sub(r'(?i)<li\b[^>]*>', '- ', h)
    t = html.unescape(re.sub(r'<[^>]+>', '', h))
    return '\n'.join(clean(x) for x in t.split('\n') if clean(x))


def zotero_tags(args, uris_list):
    """{uri: (all tags, the tags you added yourself, collection paths, child notes as text)} read from a
    copy of Zotero's own database (the database itself is not touched)."""
    path = zotero_db_path(args)
    with zotero_db_copy(path) as con:
        try:
            q = lambda sql: con.execute(sql).fetchall()
            libs = {}
            for lid, typ in q('SELECT libraryID, type FROM libraries'):
                if typ == 'user':
                    libs['users'] = lid
            for gid, lid in q('SELECT groupID, libraryID FROM groups'):
                libs['groups/%s' % gid] = lid
            items = {(lid, key): iid for iid, lid, key in q('SELECT itemID, libraryID, key FROM items')}
            # duplicates merged in Zotero: the merged-away item goes to the trash, and the item kept has its tags,
            # collections and notes, and a "dc:replaces" relation naming the address of the one it replaced
            replaced = {}
            try:
                trashed = {r[0] for r in q('SELECT itemID FROM deletedItems')}
                for iid, obj in q("SELECT itemID, object FROM itemRelations JOIN relationPredicates USING "
                                  "(predicateID) WHERE predicate = 'dc:replaces'"):
                    replaced[obj.rstrip('/').rsplit('/', 1)[-1]] = iid
            except sqlite3.Error:
                trashed = set()
            tags = {}
            for iid, name, typ in q('SELECT itemTags.itemID, tags.name, itemTags.type FROM itemTags '
                                    'JOIN tags USING (tagID)'):
                tags.setdefault(iid, []).append((name, typ))     # type 0: added by you; 1: automatic
            deleted = set()
            try:
                deleted = {r[0] for r in q('SELECT collectionID FROM deletedCollections')}
            except sqlite3.Error:
                pass
            cols = {cid: (name, parent) for cid, name, parent in
                    q('SELECT collectionID, collectionName, parentCollectionID FROM collections')}
            def col_path(cid):
                names, seen = [], set()
                while cid in cols and cid not in seen:
                    seen.add(cid)
                    names.append(cols[cid][0])
                    cid = cols[cid][1]
                return ' > '.join(reversed(names))
            incol = {}
            for cid, iid in q('SELECT collectionID, itemID FROM collectionItems'):
                if cid not in deleted:
                    incol.setdefault(iid, []).append(col_path(cid))
            notes = {}
            if getattr(args, 'notes', False):
                try:
                    trash = {r[0] for r in q('SELECT itemID FROM deletedItems')}
                except sqlite3.Error:
                    trash = set()
                for iid, parent, note in q('SELECT itemID, parentItemID, note FROM itemNotes '
                                           'WHERE parentItemID IS NOT NULL ORDER BY itemID'):
                    if iid not in trash and note_text(note):
                        notes.setdefault(parent, []).append(note_text(note))
        except sqlite3.Error as e:
            raise Stop("无法读取 Zotero 的数据库（%s）。请关闭 Zotero 后再运行。" % e)
    out = {}
    for uris in uris_list:
        for u in uris:
            m = re.match(r'https?://zotero\.org/(users)/(?:\d+|local/[^/]+)/items/([A-Z0-9]{8})$', u) or \
                re.match(r'https?://zotero\.org/(groups/\d+)/items/([A-Z0-9]{8})$', u)
            if not m:
                continue
            iid = items.get((libs.get(m.group(1)), m.group(2)))
            if (iid is None or iid in trashed) and m.group(2) in replaced:
                iid = replaced[m.group(2)]
            if iid is not None:
                srt = lambda xs: sorted(set(xs), key=str.lower)
                out[u] = (srt(n for n, _ in tags.get(iid, [])), srt(n for n, typ in tags.get(iid, []) if not typ),
                          sorted(set(incol.get(iid, []))), notes.get(iid, []))
    return out


def preflight(doc, reader, cites, sources):
    """The document checks that writing the Word file makes (tracked changes, pictures or footnote marks inside a
    citation ...), made before the first EndNote run writes its import file: otherwise the second run would stop on
    them only after the references were imported."""
    spans = {}
    for c in cites:
        x = doc.read(c.part)
        what = "第 %d 条引文" % c.n
        if c.part not in spans:
            spans[c.part] = tracked_spans(x)
        if c.field is not None:
            a, b, _, _ = run_bounds(x, c.field, what)
            ca, cb = a, b
        else:
            a, b, _, _, _, ca, cb = sdt_cite_bounds(x, c.sdt, what)
        check_span(x, ca, cb, what)
        check_tracked(x, spans[c.part], a, b, what)
    for b in reader.bibs:
        if b.source in sources:
            bib_edit(doc.read(b.part), b, "参考文献表", '')


def no_author_note(cites, args):
    """The note for references whose temporary citation has no name, once their record numbers are known."""
    anon = []
    for c in cites:
        for it in c.items:
            g = it.work.group
            if not it.hidden and g not in anon and temp_author_missing(g):
                anon.append(g)
    if not anon or args.record_only:
        return ''
    def label(g):                       # the title and year: a sponsor or judge in the CSL data is no EndNote author
        r = g.record or {}
        t = short(plain(r.get('title') or (g.csl or {}).get('title')), 60)
        y = clean(r.get('year'))
        return ('"%s"%s' % (t, ' ' + y if y else '')) if t else g.label()
    r0 = anon[0].record or {}
    yr = clean(r0.get('year'))
    return ("%s没有作者（%s），所以%.0s临时引文的逗号前没有名字，如 {, %s#%s}。EndNote 把缺少的作者当作“Exclude Author”（EndNote Preferences > Formatting 中的“Omit Author and/or Year from formatted citation if removed from temporary citation”，默认开启）。编号样式看起来一样；用著者-出版年样式时，请在 Update Citations and Bibliography 之前关掉这个选项，否则这些引文只显示年份。" % (
                plural(len(anon), 'reference has', 'references have'),
                '; '.join(label(g) for g in anon[:3]) + ('; ...' if len(anon) > 3 else ''),
                'its' if len(anon) == 1 else 'their', yr + ' ' if yr else '', r0.get('rec') or ''))


def endnote_import_only(args, doc, groups, notes, which):
    """Write the EndNote import file for these references."""
    xml, n_records, types, n_kept = endnote_records(args, doc, groups)
    for n in notes:
        log("  注：" + n)
    if args.check:
        log("只检查（--check）：导入文件（%s）将含 %s；未写出任何文件。"
            % (which, plural(n_records, 'reference')))
        return 0
    out = free_name(base_out(args, '_EndNote_import', '.xml'))
    with open(out, 'w', encoding='utf-8') as f:
        f.write(xml)
    log("已写出：%s（%s：%s）" % (out, plural(n_records, 'reference'),
                                 ', '.join('%s %d' % (k, n) for k, n in sorted(types.items()))))
    if n_kept:
        log("  %s在其 EndNote 文献类型中没有对应字段的数据（如期刊文章的出版者）；这些数据保存在 Research Notes 中，转回 Zotero 时会恢复。" % plural(n_kept, 'reference has', 'references have'))
    final = os.path.basename(args.out or base_out(args, '_EndNote', '.docx'))
    log("尚未写出：Word 文件（%s）。它的引文需要 EndNote 导入这些文献时分配的记录号，所以在第 3 步写出。" % final)
    log("下一步：1. EndNote：File > Import > File；选这个文件；Import Option 选“EndNote generated XML”；Duplicates 选“Import All”。")
    log("      2. EndNote：File > Export；类型 XML；导出整个库（或至少本文档引用的每篇文献）。")
    log("      3. 用导出的文件再运行：to-endnote \"%s\" \"<导出的 .xml>\"（在窗口中：选为“EndNote 导出文件”）。这一步写出 %s。" % (os.path.basename(doc.path), final))
    log("      其中有些文献已在 EndNote 库中？那就跳过第 1 步（否则会重复）：做第 2、3 步，导出文件中缺少的才会写进新的导入文件。")
    write_report(base_out(args, '_EndNote_report', '.txt'), args)
    return 3


PREPRINT_DOIS = ('10.1101/', '10.48550/', '10.2139/', '10.21203/', '10.20944/', '10.22541/', '10.26434/',
                 '10.31219/', '10.31234/', '10.31235/', '10.31222/', '10.31223/', '10.32942/', '10.1002/essoar',
                 '10.5194/egusphere')
PREPRINT_WORDS = re.compile(r'rxiv|preprint|\bssrn\b|research square|authorea|essoar|egusphere', re.I)


def looks_like_preprint(d):
    doi = norm_doi(d.get('DOI')) or doi_from_url(d.get('URL') or '')
    if doi.startswith(PREPRINT_DOIS):
        return True
    return bool(PREPRINT_WORDS.search(' '.join(csl_text(d, k) for k in ('container-title', 'publisher', 'genre',
                                                                        'URL'))))


def mendeley_generic(g):
    """Is this a Mendeley Generic (or Computer Program) reference? Mendeley gives them all CSL "article", which
    Zotero would import as a preprint and EndNote file as a journal article: unless it looks like a preprint, it
    becomes a plain document (Zotero Document, EndNote Generic)."""
    return g.csl.get('type') == 'article' and all(w.source in ('mendeley-cite', 'mendeley') for w in g.works) \
        and not looks_like_preprint(g.csl)


def endnote_records(args, doc, groups, mendeley=False):
    """EndNote XML holding these references (with Zotero tags, collections and notes if asked), checked by reading
    it back: (xml, number of records, {type: count}, number with data kept in Research Notes).
    mendeley: for Mendeley Reference Manager's import (see mendeley_view)."""
    stamp = datetime.date.today().isoformat()
    records = []
    found = {}
    if any(getattr(args, k, False) for k in ('tags', 'manual_tags', 'collections', 'notes')):
        found = zotero_tags(args, [w.uris for g in groups for w in g.works])
        n = sum(1 for g in groups if any(u in found for w in g.works for u in w.uris))
        what = [x for x, on in (("所有标签 -> Keywords", getattr(args, 'tags', False)),
                                ("自己加的标签（非自动标签）-> Keywords", getattr(args, 'manual_tags', False)),
                                ('分类 -> %s' % {'label': 'Label', 'notes': 'Notes', 'keywords': 'Keywords'}[
                                    getattr(args, 'collections_field', None) or 'label'],
                                 getattr(args, 'collections', False)),
                                ("子笔记 -> Research Notes", getattr(args, 'notes', False))) if on]
        log("  Zotero 数据库：找到 %d / %d 篇文献（%s）。" % (n, len(groups), '; '.join(what)))
        if n < len(groups):
            log("  （来自 Mendeley 的文献，或已不在这个 Zotero 数据库中的条目，没有这些内容。）")
    n_kept = 0
    where = getattr(args, 'collections_field', None) or 'label'
    shortened = []
    for g in groups:
        if mendeley:
            v, _, cut = mendeley_view(g.csl, italics=not getattr(args, 'plain_titles', False))
            shortened += [(g, f) for f in cut]
        else:
            v = en_view_from_csl(g.csl, en_type='Generic' if mendeley_generic(g) else None)
        kw, cols, znotes = [k for w in g.works for k in work_keywords(w)], [], []
        for w in g.works:
            for u in w.uris:
                if u in found:
                    every, mine, c, nn = found[u]
                    kw += every if getattr(args, 'tags', False) else mine if getattr(args, 'manual_tags', False) else []
                    cols += c if getattr(args, 'collections', False) else []
                    znotes += [x for x in nn if x not in znotes]
        v['keywords'] = [k for k in dict.fromkeys(kw) if not mendeley or len(k) <= MENDELEY_KEYWORD]
        cols = list(dict.fromkeys(cols))
        if cols and where == 'keywords':
            v['keywords'] += ['Zotero collection: ' + x for x in cols]
        elif cols and where == 'notes':
            v['notes'] = '\n'.join(x for x in (v['notes'], 'Zotero collections: ' + '; '.join(cols)) if x)
        elif cols:
            v['label'] = '; '.join(cols)
        src = next((u for w in g.works for u in w.uris), '')
        note = '[%s:%s] Imported by %s %s from %s on %s.%s' % (
            TOOL, g.key, NAME, VERSION, os.path.basename(doc.path), stamp, (' Source: ' + src) if src else '')
        for x in znotes:
            note += '\n\nZotero note:\n' + KEPT_RE.sub('', x)
        if v['kept']:
            note += '\n' + KEPT_HEAD + '\n' + '\n'.join(v['kept'])
            n_kept += 1
        records.append(en_record_xml(v, note))
    xml = '<?xml version="1.0" encoding="UTF-8"?><xml><records>%s</records></xml>' % ''.join(records)
    # self-check: read the file back and compare it with the document data
    back = [en_view_from_element(r) for r in ET.fromstring(xml.encode('utf-8')).iter('record')]
    problems = []
    for g, v in zip(groups, back):
        if mendeley:
            exp, exp['_csl_type'], _ = mendeley_view(g.csl, italics=not getattr(args, 'plain_titles', False))
        else:
            exp = en_view_from_csl(g.csl, en_type='Generic' if mendeley_generic(g) else None)
            exp['_csl_type'] = g.csl.get('type', '')
        d = compare(exp, v, 'xml')
        if d or v['marker'] != g.key:
            problems.append((g, d))
    if problems:
        for g, d in problems:
            log("  内部核对未通过：%s：%s" % (g.label(), '; '.join(d)))
        raise Stop("导入文件没有通过自身核对；未写出任何文件。请报告此问题。")
    for g, f in shortened:
        log("  注：%s：它的 %s 超出 Mendeley 的长度上限（Mendeley 会丢掉整篇文献），所以导入文件把它放在备注中。" % (g.label(), f))
    if mendeley:
        theses = [g for g, v in zip(groups, back) if v['type'] == 'Thesis' and v.get('publisher')]
        if theses:
            log("  注：Mendeley 导入 EndNote XML 时会丢掉学位论文的大学；导入后请在 Mendeley 中为以下文献补上（University）：%s。" % '; '.join(g.label() for g in theses))
        rich = [g for g in groups if RICH_TAG.search(clean(g.csl.get('title') or ''))]
        if rich and getattr(args, 'plain_titles', False):
            log("  注：%s斜体或其他格式；用 --plain-titles 时会以纯文本进入 Mendeley。"
                % plural(len(rich), 'title has', 'titles have'))
        elif rich:
            log("  注：%s斜体，写成标题中的 <i>...</i>：Mendeley Cite 在 Word 中排成斜体，但 Mendeley 自己的列表会显示这些标签。--plain-titles（窗口中：取消勾选“标题：斜体写成 <i>...</i>”）则写成纯文本标题。"
                % plural(len(rich), 'title has', 'titles have'))
    types = {}
    for v in back:
        types[v['type']] = types.get(v['type'], 0) + 1
    return xml, len(records), types, n_kept


def cmd_to_zotero(args):
    doc = Docx(args.document)
    joined = (0, 0) if getattr(args, 'no_join', False) else join_word_citations(doc)
    reader = Reader(doc)
    describe_reader(reader, doc)
    log_joined(*joined)
    sources = ('endnote', 'mendeley', 'mendeley-cite', 'word', 'citavi')
    stop_on_reader_problems(reader, sources, 'zotero')
    cites, works = collect_items(reader, sources)
    if not cites:
        no_citations_stop(doc, reader, "EndNote、Mendeley、Citavi 或 Word 引文", 'zotero')
    check_work_data(works)
    works += uncited_word_works(reader, args)
    _, z_works = collect_items(reader, ('zotero',))
    groups = [g for g in group_works(works + [w for w in z_works if w.csl])
              if any(w.source in sources for w in g.works)]
    for i, g in enumerate(groups, 1):
        g.n = i
        g.zuris = []
        for w in g.works:
            if w.source == 'zotero':
                g.zuris += [u for u in w.uris if u not in g.zuris]
    log_cited(groups)
    dw = data_warnings(groups)
    if dw:
        log("文献数据中可能的错误（来自文献管理软件；请在那里更正，在 Word 中更新引文，然后再运行）：")
        for x in dw:
            log('   ' + x)
    notes = report_notes(cites)
    x = invisible_exclusions(cites)
    if x:
        notes.append(x)
    for g in groups:      # a version in EndNote's Edition field that earlier conversions wrote as "4th"
        v = g.csl.get('version')
        m = re.fullmatch(r'\s*(\d+)\s*(?:st|nd|rd|th)\s*', v) if isinstance(v, str) else None
        if m and g.csl.get('type') in ('dataset', 'software') and any(w.source == 'endnote' for w in g.works):
            g.csl['version'] = m.group(1)
            notes.append("%s：版本“%s”写成了“%s”（EndNote 把版本存在 Edition 字段中，之前的转换在那里加了后缀）。" % (g.label(), clean(v), m.group(1)))
    known = [g for g in groups if g.zuris]
    if known:
        notes.append("%s也被文档中已有的 Zotero 引文引用；转换后的引文使用同样的 Zotero 条目%.0s。" % (plural(len(known), 'reference is', 'references are'),
                                              'item' if len(known) == 1 else 'items'))
    if any(c.source == 'mendeley' for c in cites):
        notes.append("Zotero 也能直接读取 Mendeley Desktop 引文；在这里转换会保留它们的 Mendeley 链接，所以如果导入过 Mendeley 库，Zotero 会重新链接它们。")
    if any(c.source in ('endnote', 'mendeley-cite') for c in cites):
        notes.append("读取 %s是新功能；请检查转换后的文档。"
                     % '和 '.join(sorted({{'endnote': "EndNote 引文", 'mendeley-cite': 'Mendeley Cite 引文'}[c.source]
                                            for c in cites if c.source in ('endnote', 'mendeley-cite')})))
    notes += new_source_notes(reader, cites, carried=not getattr(args, 'no_uncited', False))
    linked, from_db, lib_items = 0, False, None
    if args.library:
        lib_items = read_csl_json(args.library)
        log("Zotero 导出文件：%s（%s）" % (os.path.basename(args.library), plural(len(lib_items), 'item')))
    else:
        dbp = zotero_db_path(args, required=False)
        if dbp:
            try:
                lib_items = zotero_library_items(dbp)
                from_db = True
                log("Zotero 数据库：%s（%s）" % (dbp, plural(len(lib_items), 'item')))
            except Stop as e:
                notes.append("%s 引文不会链接到 Zotero 条目。" % e)
        else:
            notes.append(NO_ZOTERO_DB)
    if lib_items is not None:
        index = Index([Ref.from_csl(d, obj=d) for d in lib_items])
        found = [(g,) + tuple(index.find(g)) for g in groups]
        lib_of = lambda r: str(r.rec).split('/items/')[0]
        clear = {}                # libraries of the references found only once: where the paper's references are
        for g, cands, how in found:
            if len(cands) == 1:
                clear[lib_of(cands[0])] = clear.get(lib_of(cands[0]), 0) + 1
        no_uri, hows = 0, {}
        for g, cands, how in found:
            if not cands:
                continue
            best, others = pick(cands)
            if best is None:
                log("  有多个 Zotero 条目可能是 %s；不链接它。" % g.label())
                continue
            if others and from_db:    # the same reference in several libraries: take the paper's usual library
                best = sorted([best] + others, key=lambda r: (-clear.get(lib_of(r), 0), str(r.rec)))[0]
            if not ZOTERO_URI_RE.match(str(best.obj.get('id', ''))):
                no_uri += 1
                g.record, g.how = best.obj, "仅数据"
                continue
            g.record, g.how, g.from_db = best.obj, how, from_db
            linked += 1
            hows[how] = hows.get(how, 0) + 1
        log("已链接到 Zotero 条目：%d / %d%s" % (linked, len(groups), "（%s）" % '，'.join(
            '%s %d 条' % (h, n) for h, n in sorted(hows.items(), key=lambda x: -x[1])) if hows else ''))
        if no_uri:
            log("  注：%s对上了导出文件中带引用键（citation key）而不是 Zotero 地址的条目%.0s，所以无法链接%.0s（使用 Zotero 的数据）。不用 Better BibTeX 导出，或删掉引用键，就能链接。" % (plural(no_uri, 'reference'), 'an item' if no_uri == 1 else 'items',
                                         'it could' if no_uri == 1 else 'they could'))
        n_diff = 0
        for g in groups:
            if g.record is None or g.from_db:     # the database view holds only what finding needs
                continue
            for w in g.works:
                if w.source not in sources:
                    continue
                exp = dict(w.en) if w.en else en_view_from_csl(w.csl)
                act = en_view_from_csl(g.record)
                exp['_csl_type'] = g.record.get('type', '')
                diffs = compare(exp, act, 'xml', ('文档', 'Zotero'))
                if diffs:
                    n_diff += 1
                    log('  %s' % w.label())
                    for d in diffs:
                        log('      ' + d)
        if any(g.record is not None and not g.from_db for g in groups):
            log('  %s' % ("文档和 Zotero 之间有 %s。" % plural(n_diff, 'reference differs',
                                                                         'references differ')
                          if n_diff else "Zotero 条目与文档数据一致。"))
            if n_diff:
                log("  可能的原因：在 Word 中最后一次更新引文之后，文献在 Zotero 或另一个文献管理软件中被修改过。点 Zotero > Refresh 之前，转换后的文档显示文档中的数据，刷新后使用 Zotero 条目。刷新前请先更正错误的一方。")
        if n_diff and args.strict:
            raise Stop("--strict：文献有不一致，所以未写出任何文件。")
    for n in notes:
        log("  注：" + n)
    for w in doc_warnings(doc, reader, 'zotero'):
        log("  注：" + w)

    edits, spans = {}, {}
    rnd = random.Random()
    new_id = lambda: ''.join(rnd.choice(string.ascii_letters + string.digits) for _ in range(8))
    has_bib = any(b.source in sources for b in reader.bibs)
    uncited, uncited_seen, cite_notes = [], set(), []
    for c in cites:
        x = doc.read(c.part)
        what = "第 %d 条引文" % c.n
        if c.part not in spans:
            spans[c.part] = tracked_spans(x)
        items, kept = [], []
        for it in c.items:
            g = it.work.group
            linked_item = g.record is not None and g.how != "仅数据"
            if linked_item:
                uri = str(g.record['id'])
                data = dict(g.csl) if g.from_db else {k: v for k, v in g.record.items() if k != 'id'}
                data.pop('id', None)
                uris = [uri] + [u for u in g.zuris if u != uri]
            else:
                data = dict(g.record) if g.record is not None else dict(g.csl)
                if data.get('type') == 'article' and mendeley_generic(g):
                    data['type'] = 'document'     # as in the import file: as "article", Nature and Chicago styles
                data.pop('id', None)              # print a Mendeley Generic as a preprint ("Preprint at (2015)")
                uris = list(g.zuris)
                for w in g.works:
                    uris += [u for u in w.uris if u not in uris]
                uris = uris or ['urn:%s:%s' % (TOOL, g.key)]
            data['id'] = '%s-%s' % (TOOL, g.key)
            if it.hidden and has_bib and (linked_item or g.zuris):
                if uris[0] not in uncited_seen:
                    uncited.append(uris)
                    uncited_seen.add(uris[0])
                cite_notes.append("第 %d 条引文中，%s 原是“只在参考文献表中显示”；现在它是 Zotero 参考文献表的未引用条目（见 Zotero > Add/Edit Bibliography）。" % (c.n, g.label()))
                continue
            ci = {'id': data['id'], 'uris': uris, 'itemData': data}
            if it.locator:
                ci['locator'] = it.locator
                ci['label'] = it.label or 'page'
            if it.prefix:
                ci['prefix'] = it.prefix
            if it.suffix:
                ci['suffix'] = it.suffix
            if it.suppress_author:
                ci['suppress-author'] = True
            if it.author_only:
                ci['author-only'] = True
            items.append(ci)
            kept.append(it)
            if it.exclude_year:
                cite_notes.append("第 %d 条引文隐藏了年份；Zotero 做不到，所以会显示年份。" % c.n)
            if it.suppress_title:
                cite_notes.append(TITLE_NOTE % (c.n, 'Zotero'))
            if it.author_year and len(c.items) > 1:
                cite_notes.append("第 %d 条引文是含多篇文献的“Author (Year)”形式；Zotero 把它显示为普通引文。" % c.n)
            if it.hidden:
                cite_notes.append("第 %d 条引文中，%s 是“只在参考文献表中显示”；Zotero 只能对库中的条目这样做，所以它变成普通引文。用 Zotero 导出文件再运行即可链接它，或删掉它并用 Zotero > Add/Edit Bibliography。"
                                  % (c.n, g.label()))
        schema = 'https://github.com/citation-style-language/schema/raw/master/csl-citation.json'
        obj = {'citationID': new_id(), 'properties': {'noteIndex': 0}, 'citationItems': items, 'schema': schema}
        if c.field is not None:
            a, b, pre, post = run_bounds(x, c.field, what)
            shown, ca, cb = result_runs(x, c.field), a, b
        else:
            a, b, pre, post, shown, ca, cb = sdt_cite_bounds(x, c.sdt, what)
        check_span(x, ca, cb, what)
        check_tracked(x, spans[c.part], a, b, what)
        shown = re.sub(r'<w:hyperlink\b[^>]*>|</w:hyperlink>', '', shown)
        shown = COMMENT_RUN.sub('', KEEP_MARKERS.sub('', shown))   # kept_markers() puts these back once
        if not visible_text(shown).strip():
            shown = ''                     # Word shows nothing; give Zotero a placeholder to replace
        if not items:                      # every reference was "show only in bibliography"
            edits.setdefault(c.part, []).append((a, b, pre + kept_markers(x, a, b) + post))
            continue
        fields = zotero_field_xml(obj, shown)
        if len(kept) == 1 and kept[0].author_year and not kept[0].suppress_author:
            # "Smith (2020)": Zotero's equivalent is an author-only citation followed by one without the author
            m = re.search(r'<w:rPr>.*?</w:rPr>', shown, re.S)
            rpr = m.group(0) if m else ''
            run = lambda t: '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (rpr, xesc(t))
            text = visible_text(shown)
            mm = re.match(r'^(.*?\S)\s*([(\[].*)$', text, re.S)
            who, when = (mm.group(1), mm.group(2)) if mm else (text, '{Citation}')
            first = dict(items[0], **{'author-only': True})
            second = dict(items[0], **{'suppress-author': True})
            second.pop('author-only', None)
            fields = (zotero_field_xml(dict(obj, citationItems=[first]), run(who)) + run(' ') +
                      zotero_field_xml(dict(obj, citationID=new_id(), citationItems=[second]), run(when)))
            cite_notes.append("第 %d 条引文（“Author (Year)”形式）变成了两条 Zotero 引文：先是作者，再是“省略作者”的年份。" % c.n)
        edits.setdefault(c.part, []).append((a, b, pre + fields + kept_markers(x, a, b) + post))
    un = [g for g in groups if g.uncited]      # sources in Word's source list that the text does not cite
    un_linked = [g for g in un if g.record is not None and g.how != "仅数据"]
    if un:
        one = lambda k: len(k) == 1
        if has_bib:
            for g in un_linked:
                uri = str(g.record['id'])
                if uri not in uncited_seen:
                    uncited.append([uri] + [u for u in g.zuris if u != uri])
                    uncited_seen.add(uri)
            if un_linked:
                cite_notes.append("Word 源列表中的 %s%.0s成为 Zotero 参考文献表的未引用条目%.0s（Zotero > Add/Edit Bibliography 会列出%.0s）。" % (
                                      plural(len(un_linked), 'uncited source'), 'is an' if one(un_linked) else 'are',
                                      'item' if one(un_linked) else 'items', 'it' if one(un_linked) else 'them'))
            if len(un_linked) < len(un):
                k = len(un) - len(un_linked)
                cite_notes.append("Word 源列表中的 %s%.0s还不在 Zotero 库中，而 Zotero 只有在库中有某条目时，才会把它作为未引用条目列入参考文献表：请导入导入文件（其中有它们%.0s），然后对原文档再运行一次。" % (
                                      plural(k, 'uncited source'), 'is' if k == 1 else 'are',
                                      'it' if k == 1 else 'them'))
        else:
            cite_notes.append("文档没有参考文献表，所以 Word 源列表中的 %s%.0s不会在任何地方列出；插入 Zotero 参考文献表后，用 Zotero > Add/Edit Bibliography 加上它们%.0s%s。" % (plural(len(un), 'uncited source'), 'is' if one(un) else 'are',
                                                  'it' if one(un) else 'them',
                                                  '' if len(un_linked) == len(un) else "（请先导入导入文件：其中有库中没有的那些）"))
    for n in cite_notes:
        log("  注：" + n)
    for b in reader.bibs:
        if b.source not in sources:
            continue
        x = doc.read(b.part)
        edits.setdefault(b.part, []).append(bib_edit(x, b, "参考文献表", zotero_bib_xml(uncited)))
        uncited = []  # only one Zotero bibliography gets the list
    new_parts = {}
    for part, ed in edits.items():
        new = unwrap_emptied_sdts(apply_edits(doc.read(part), ed))
        well_formed(new, part)
        new_parts[part] = new
    left = 0
    for part, x in new_parts.items():
        fs, _, _ = scan_fields(x)
        left += sum(1 for f in fs if classify(f.instr) in ('endnote', 'endnote-bibl', 'mendeley', 'mendeley-bibl',
                                                              'word', 'word-bibl', 'citavi', 'citavi-bibl'))
        left += sum(1 for s in scan_sdts(x) if s[2].upper().startswith('MENDELEY_'))
    if left:
        raise Stop("转换后的文档中留下了 %s；未写出任何文件。请报告此问题。"
                   % plural(left, 'EndNote/Mendeley field'))
    unlinked = [g for g in groups if (g.record is None or g.how == "仅数据") and not g.zuris]
    if any(w.source == 'endnote' for g in unlinked for w in g.works):
        log("  注：" + ENDNOTE_LEFT_OUT)
    if args.check:
        log("只检查（--check）：未写出任何文件。")
        return 0
    out = free_name(out_name(args, '_Zotero'))
    doc.write(out, new_parts)
    log("已写出：%s" % out)
    if unlinked:
        imp = free_name(base_out(args, '_Zotero_import', '.json'))
        data = []
        stamp = datetime.date.today().isoformat()
        for g in unlinked:
            d = for_zotero_import(dict(g.csl, type='document') if mendeley_generic(g) else g.csl)
            d['id'] = '%s-%s' % (TOOL, g.key)
            note = '[%s:%s] Imported by %s from %s on %s' % (TOOL, g.key, NAME, os.path.basename(doc.path), stamp)
            d['note'] = (d['note'] + '\n' + note) if isinstance(d.get('note'), str) and d.get('note') else note
            data.append(d)
        with open(imp, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=1)
        log("已写出：%s（%s，%s）" % (imp, plural(len(unlinked), 'reference'), "Zotero 库中还没有" if lib_items is not None else "没有链接到 Zotero 库"))
    if getattr(args, 'tags', False):
        write_tag_script(args, doc, groups, unlinked)
    log("下一步：在 Word 中打开新文件，点 Zotero > Refresh；被问到时选一个样式。")
    if unlinked and lib_items is not None:
        AFTER_RUN['link_zotero'] = True
        libs = {}
        for g in groups:
            if g.from_db and g.record.get('_library'):
                libs[g.record['_library']] = libs.get(g.record['_library'], 0) + 1
        where = ("“%s”（本文档的大部分文献都在其中）" % max(libs, key=libs.get) if libs else
                 "要存放它们的库")
        log("      要把这 %s加进 Zotero：先在 Zotero 左栏点 %s，因为 Zotero 会导入到选中的库；然后 文件 > 导入…，选 .json 文件。然后对同一个 Word 文件再运行一次：引文会链接到这些条目。（不做这一步，引文也能用：Zotero 使用其中存的数据。）" % (plural(len(unlinked), 'missing reference'), where))
    elif unlinked:
        log("      不链接到 Zotero 库，引文也能用（Zotero 使用其中存的数据）。要链接到 Zotero 条目，请指定 Zotero 的数据库后再运行；只为 Zotero 中没有的文献导入 .json 文件，否则会产生重复条目。")
    write_report(base_out(args, '_Zotero_report', '.txt'), args)
    return 0


NO_ZOTERO_DB = ("没有找到 Zotero 的数据库（zotero.sqlite），所以引文无法链接到 Zotero 库中已有的条目，导入文件也包含了每篇文献：导入它会重复已有的条目。请指定数据库（--zotero-db，或窗口中的“Zotero 数据库”；Zotero 在 设置 > 高级 > 文件和文件夹 中显示它的文件夹），或提供 Zotero 库的 CSL JSON 导出文件。")
ENDNOTE_LEFT_OUT = ("EndNote 不会把 Abstract、Notes 和 Research Notes 字段存进 Word 文档，所以来自 EndNote 引文的文献没有这些内容。要在 Zotero 中有它们：把 EndNote 库导出为 XML（File > Export），在 Zotero 中导入这个文件（文件 > 导入…），再运行一次：引文就会链接到这些 Zotero 条目。")


def work_keywords(w):
    """A reference's keywords as its document keeps them: an EndNote record's, or Citavi's (the CSL "keyword",
    which citavi_csl joins with commas)."""
    if w.en:
        return list(w.en.get('keywords') or [])
    if w.source == 'citavi':
        return [k for k in (clean(x) for x in csl_text(w.csl or {}, 'keyword').split(', ')) if k]
    return []


def write_tag_script(args, doc, groups, unlinked):
    """A script for Zotero's Tools > Developer > Run JavaScript that adds the keywords (EndNote's, Citavi's) as
    tags (Zotero cannot import tags from CSL JSON)."""
    tags = {}
    for g in groups:
        kw = list(dict.fromkeys(k for w in g.works for k in work_keywords(w)))
        if not kw:
            continue
        if g in unlinked:
            tags['marker:' + g.key] = kw
        elif g.record is not None and g.how != "仅数据":
            tags['uri:' + str(g.record['id'])] = kw
        elif g.zuris:
            tags['uri:' + g.zuris[0]] = kw
    if not tags:
        log("  --tags：文档中的文献没有关键词（EndNote 或 Citavi）；未写出标签脚本。")
        return
    path = free_name(base_out(args, '_Zotero_tags', '.js'))
    body = TAG_SCRIPT.replace('@VERSION@', VERSION).replace('@DOC@', os.path.basename(doc.path).replace('*/', '')) \
        .replace('@TAGS@', json.dumps(tags, ensure_ascii=False, indent=1))
    with open(path, 'w', encoding='utf-8') as f:
        f.write(body)
    log("已写出：%s（%s的关键词）" % (path, plural(len(tags), 'reference')))
    log("      要加成 Zotero 标签：%s在 Zotero 中用 工具 > 开发者 > 执行 JavaScript；粘贴整个文件；点“执行”。它只添加标签。" % ("先导入 .json 文件；然后" if unlinked else ''))


TAG_SCRIPT = "/* Citeranto @VERSION@：把“@DOC@”所引文献的关键词（EndNote 的、Citavi 的）加成 Zotero 标签。\n   在 Zotero 中：工具 > 开发者 > 执行 JavaScript。粘贴全部内容，点“执行”（如果有\n   “作为异步函数执行”复选框，请勾选）。它只改标签，运行两次也无妨。 */\nconst tags = @TAGS@;\nlet tagged = 0, missing = 0;\nconst byMarker = {};\nfor (const lib of Zotero.Libraries.getAll()) {\n    const s = new Zotero.Search();\n    s.libraryID = lib.libraryID;\n    s.addCondition('extra', 'contains', '[citeranto:');\n    for (const item of await Zotero.Items.getAsync(await s.search())) {\n        const m = (item.getField('extra') || '').match(/\\[citeranto:([0-9a-f]{12})\\]/);\n        if (m) (byMarker[m[1]] = byMarker[m[1]] || []).push(item);\n    }\n}\nfor (const [key, list] of Object.entries(tags)) {\n    let items = [];\n    if (key.startsWith('marker:')) items = byMarker[key.slice(7)] || [];\n    else {\n        const item = await Zotero.URI.getURIItem(key.slice(4));\n        if (item) items = [item];\n    }\n    if (!items.length) missing++;\n    for (const item of items) {\n        let changed = false;\n        for (const t of list) changed = item.addTag(t) || changed;\n        if (changed) await item.saveTx();\n        tagged++;\n    }\n}\nreturn '已给 ' + tagged + ' 个条目加了标签' + (missing ? '；' + missing + ' 篇文献没有找到（请先导入 Citeranto 的 .json 文件）' : '');\n"

# ============================================================================ to Mendeley (Mendeley Cite)

# Mendeley Cite keeps each citation in a content control whose tag is MENDELEY_CITATION_v3_ plus the citation's
# JSON in base64, the bibliography in a content control tagged MENDELEY_BIBLIOGRAPHY, and a copy of every
# citation in its add-in settings (a "web extension" part of the .docx). What is written here follows documents
# that Mendeley Cite itself saved.
MENDELEY_ADDIN = ('wa104382081', '1.55.1.0', 'en-US', 'OMEX')      # Office Store id, version, store, store type
MENDELEY_STYLE = {'id': 'https://www.zotero.org/styles/apa', 'title': 'APA Style 7th edition',
                  'format': 'author-date', 'defaultLocale': None, 'isLocaleCodeValid': True}
MENDELEY_ID_NS = uuid.uuid5(uuid.NAMESPACE_URL, 'citeranto:mendeley')  # ids of references not linked to a library
MENDELEY_DESKTOP_URI = re.compile(r'mendeley\.com/documents/\?uuid=\{?([0-9a-fA-F]{8}-?[0-9a-fA-F]{4}-?'
                                  r'[0-9a-fA-F]{4}-?[0-9a-fA-F]{4}-?[0-9a-fA-F]{12})')
WE_NS = 'http://schemas.microsoft.com/office/webextensions/webextension/2010/11'
WETP_NS = 'http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11'
WE_TASKPANES_REL = 'http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes'
WE_REL = 'http://schemas.microsoft.com/office/2011/relationships/webextension'
WE_CT = 'application/vnd.ms-office.webextension+xml'
WE_TASKPANES_CT = 'application/vnd.ms-office.webextensiontaskpanes+xml'
PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
OFFICE_R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'


def mendeley_json(obj):
    """JSON as Mendeley Cite writes it (JavaScript's JSON.stringify)."""
    return json.dumps(obj, ensure_ascii=False, separators=(',', ':'))


def mendeley_tag(obj):
    return 'MENDELEY_CITATION_v3_' + base64.b64encode(mendeley_json(obj).encode('utf-8')).decode('ascii')


ISBN_SHAPE = re.compile(r'^(?:97[89])?\d{9}[\dX]$')


def looks_like_isbn(x):
    """Ten or thirteen digits (the last may be X), with or without hyphens: not a report number like TR-0042."""
    return bool(ISBN_SHAPE.match(re.sub(r'[\s\-\u2010-\u2015]', '', clean(x)).upper()))


def from_mendeley_csl(d, desktop=False):
    """Mendeley's CSL in plain CSL. Mendeley puts a bill's legislative body, a patent's issuing office and a
    court in "publisher", and a statute's code (its "Source") there too (Mendeley Support Center: "How do Mendeley
    document types and fields map to their Citation Style Language (CSL) equivalents").
    Mendeley's own data also gets back the type its Mendeley type stands for: CSL "speech" is Mendeley's Hearing
    (Mendeley has no type for a talk). Own data: Mendeley Desktop's (desktop=True), or Mendeley Cite's from the
    library, which gives every reference a "container-title-short", empty if there is none; Citeranto leaves an
    empty one out of the data it writes (--keep-document-data), where "speech" is a talk."""
    t = d.get('type')
    d = dict(d)
    abbr = csl_text(d, 'container-title-short')
    same = bool(abbr) and fold(clean(abbr)) == fold(clean(csl_text(d, 'container-title')))
    own = desktop or d.get('container-title-short') == '' or same
    if same:
        d.pop('container-title-short')            # an abbreviation that is the whole title adds nothing
    if own and t == 'speech':
        t = d['type'] = 'hearing'
        if csl_text(d, 'container-title') and not csl_text(d, 'section'):
            d['section'] = d.pop('container-title')            # Zotero's Committee, EndNote's Secondary Title
    if t == 'motion_picture' and csl_text(d, 'container-title') and (csl_text(d, 'issue') or csl_text(d, 'number')):
        t = d['type'] = 'broadcast'       # a series and an episode number: a TV episode (EndNote's Film or
                                          # Broadcast came in as a Film); a video in a series has no number
    if csl_text(d, 'publisher'):
        if t in ('bill', 'patent', 'legal_case') and not csl_text(d, 'authority'):
            d['authority'] = d.pop('publisher')
        elif t == 'legislation' and not csl_text(d, 'container-title'):
            d['container-title'] = d.pop('publisher')
    # its EndNote XML, RIS and BibTeX imports put every number into the issue, and a law's or newspaper's
    # section into the chapter number (tools/mendeley_probe.py)
    if t in MENDELEY_NUMBERED and csl_text(d, 'issue') and not csl_text(d, 'number'):
        d['number'] = d.pop('issue')
    if t in ('legislation', 'bill', 'regulation', 'article-newspaper') and csl_text(d, 'chapter-number') \
            and not csl_text(d, 'section'):
        d['section'] = d.pop('chapter-number')
    # a law's, bill's or hearing's session came in as the edition (EndNote keeps it in Edition); a film's or TV
    # broadcast's directors are Mendeley's authors
    if t in ('legislation', 'bill', 'regulation', 'speech', 'hearing') and csl_text(d, 'edition') \
            and not csl_text(d, 'chapter-number'):
        d['chapter-number'] = d.pop('edition')
    if t in ('motion_picture', 'broadcast') and csl_names(d, 'author') and not csl_names(d, 'director'):
        d['director'] = d.pop('author')
    # EndNote's Report Number and Patent Number, and RIS's SN, are the ISBN field, and stay an ISBN in Mendeley:
    # styles print a number, never an ISBN
    if t in ('report', 'patent') and csl_text(d, 'ISBN') and not looks_like_isbn(csl_text(d, 'ISBN')) \
            and not csl_text(d, 'number'):
        d['number'] = d.pop('ISBN')
    # a book's Number (EndNote) or number (BibTeX) is its number in the series; Mendeley makes it the issue
    if t == 'book' and csl_text(d, 'issue') and not csl_text(d, 'collection-number'):
        d['collection-number'] = d.pop('issue')
    return d


MENDELEY_NUMBERED = {'legislation', 'bill', 'regulation', 'patent', 'report', 'legal_case', 'speech', 'hearing',
                     'motion_picture', 'broadcast'}


def mendeley_tag_obj(tag):
    """The citation in a Mendeley Cite tag, or None."""
    payload = tag.split('_v3_', 1)[1] if '_v3_' in tag else tag[len('MENDELEY_CITATION_'):]
    try:
        obj = json.loads(base64.b64decode(payload + '=' * (-len(payload) % 4)).decode('utf-8'), strict=False)
    except (ValueError, TypeError, UnicodeDecodeError):
        return None
    return obj if isinstance(obj, dict) else None


def runs_faces(runs_xml):
    """The text of Word runs with its formatting: [(faces, text)]."""
    out = []
    for m in re.finditer(r'<w:r\b[^>]*>(.*?)</w:r>', runs_xml, re.S):
        body = m.group(1)
        p = re.match(r'\s*<w:rPr\b[^>]*>(.*?)</w:rPr>', body, re.S)
        rpr = p.group(1) if p else ''
        on = lambda tag: re.search(r'<w:%s(?:\s+w:val="(?!0"|false"|off"|none")[^"]*")?\s*/>' % tag, rpr)
        faces = {f for f, tag in (('italic', 'i'), ('bold', 'b'), ('smallcaps', 'smallCaps'), ('underline', 'u'))
                 if on(tag)}
        va = re.search(r'<w:vertAlign\s+w:val="(superscript|subscript)"', rpr)
        if va:
            faces.add(va.group(1))
        text = visible_text(body)
        if text:
            out.append((frozenset(faces), text))
    return merge_runs(out)


def faces_html(runs):
    """[(faces, text)] -> HTML as citeproc-js writes it (Mendeley Cite keeps it as the citation's citeprocText)."""
    tags = (('bold', '<b>', '</b>'), ('italic', '<i>', '</i>'),
            ('smallcaps', '<span style="font-variant:small-caps;">', '</span>'),
            ('underline', '<span style="text-decoration:underline;">', '</span>'),
            ('superscript', '<sup>', '</sup>'), ('subscript', '<sub>', '</sub>'))
    out = []
    for faces, text in runs:
        on = [t for t in tags if t[0] in faces]
        esc = text.replace('&', '&#38;').replace('<', '&#60;').replace('>', '&#62;')
        out.append(''.join(t[1] for t in on) + esc + ''.join(t[2] for t in reversed(on)))
    return ''.join(out)


def rough_citation(items):
    """(Smith, 2020; Lee & Kim, 2019): text for a citation that shows nothing, until Mendeley Cite formats it."""
    parts = []
    for it in items:
        d = it.work.group.csl
        names = [display_name(n).split(',')[0] for n in (csl_names(d, 'author') or csl_names(d, 'editor'))]
        who = names[0] if names else short(plain(d.get('title')), 30)
        if len(names) == 2:
            who += ' & ' + names[1]
        elif len(names) > 2:
            who += ' et al.'
        y = csl_date(d.get('issued'))
        parts.append(', '.join(x for x in (who, str(y[0]) if y[0] else 'n.d.') if x))
    return '(%s)' % '; '.join(parts)


def mendeley_item_data(d, mid):
    """CSL item data for a Mendeley Cite citation."""
    out = {'type': d.get('type') or 'article', 'id': mid}
    for k, v in d.items():
        if k in ('id', 'type') or k.startswith('_') or v is None or v == '' or v == [] or v == {}:
            continue
        out[k] = v
    return out


# Mendeley keeps at most this many characters in these fields (the limits of its API, documented for developers);
# its import drops, without a word, a record that has more (seen with Short Titles: all those over 60 characters
# dropped, none up to 43). EndNote XML element -> limit.
MENDELEY_LIMITS = (('title', 500), ('short-title', 50), ('secondary-title', 255), ('tertiary-title', 255),
                   ('pages', 50), ('volume', 20), ('number', 255), ('edition', 20), ('section', 20),
                   ('publisher', 255), ('pub-location', 255), ('work-type', 255), ('language', 255),
                   ('abstract', 10000))
MENDELEY_KEYWORD = 300
# CSL types Mendeley has no type for, and the one that formats closest to them in Mendeley Cite (tried with Nature,
# APA, Harvard, IEEE and Chicago styles). As Generic (CSL "article"), Nature, Harvard and Chicago styles print
# a reference as a preprint ("Preprint at https://doi.org/..."). As a web page whose website is the repository and
# whose link is the DOI, Nature styles print a dataset exactly as they print data ("Zenodo https://doi.org/...").
MENDELEY_AS = {'dataset': 'webpage', 'software': 'webpage', 'post': 'webpage', 'post-weblog': 'webpage',
               'standard': 'report',
               # Mendeley's own types for these (its "CSL equivalents" page, Mendeley Support Center): a dictionary
               # entry as an Encyclopedia Article, a regulation as a Statute, a classic or pamphlet as a Book
               'entry': 'entry-encyclopedia', 'entry-dictionary': 'entry-encyclopedia', 'regulation': 'legislation',
               'classic': 'book', 'pamphlet': 'book', 'periodical': 'book',
               # no Mendeley type: Generic (CSL "article"), which is what Mendeley makes of EndNote types it does
               # not know; a preprint is a Generic too (as a Journal Article it would format as one)
               'article': 'document', 'manuscript': 'document', 'personal_communication': 'document',
               'interview': 'document'}
# pictures, maps and recordings: a web page if they have a link (as Generic, Nature prints "Preprint at <link>")
MENDELEY_MEDIA = {'graphic', 'figure', 'map', 'song', 'musical_score'}
# the CSL type Mendeley Cite gives each EndNote type once Mendeley has imported it (Mendeley's types and their
# "CSL equivalents"); an EndNote type Mendeley does not know becomes Generic, CSL "article"
MENDELEY_CSL_OF_EN = {
    'Journal Article': 'article-journal', 'Book': 'book', 'Book Section': 'chapter', 'Report': 'report',
    'Thesis': 'thesis', 'Web Page': 'webpage', 'Conference Proceedings': 'paper-conference',
    'Encyclopedia': 'entry-encyclopedia', 'Magazine Article': 'article-magazine',
    'Newspaper Article': 'article-newspaper', 'Patent': 'patent', 'Statute': 'legislation', 'Bill': 'bill',
    'Case': 'legal_case', 'Hearing': 'speech', 'Film or Broadcast': 'motion_picture', 'Generic': 'article',
    'Unpublished Work': 'report'}


def mendeley_people_and_numbers(v, d, spec, moved):
    """What Mendeley's EndNote XML import does with people and numbers (tools/mendeley_probe.py): every
    Secondary Author becomes an editor (a letter's recipient did), Tertiary Title and Tertiary Author are dropped,
    the Number becomes the issue and the ISBN stays an ISBN. So: editors as Secondary Authors, a translator as
    Subsidiary Author, everyone else and Tertiary Title into the notes; a report's or patent's number as Number
    (styles print an issue, never an ISBN); a bill's legislative body as Publisher (Mendeley's Bill keeps it
    there)."""
    def role_of(el):
        r = spec.get(el)
        r = r[0] if isinstance(r, tuple) else r
        return r.split(':', 1)[1] if isinstance(r, str) and ':' in r else None

    def note(var, people=False):
        lines = (['%s: %s' % (var, name_line(p)) for p in csl_names(d, var)] if people
                 else ['%s: %s' % (var, clean(csl_text(d, var)))] if clean(csl_text(d, var)) else [])
        moved.extend(x for x in lines if x not in moved)

    eds = [x for x in (en_name(p) for p in csl_names(d, 'editor')) if x]
    for el in ('secondary-authors', 'tertiary-authors', 'subsidiary-authors'):
        role = role_of(el)
        if v.get(el) and role not in ('editor', 'translator' if el == 'subsidiary-authors' else 'editor'):
            if role != 'author':                     # a bill's sponsors: they become its authors below
                note(role or 'contributor', people=True)
            v[el] = []
    if v['type'] != 'Book' or eds:                  # an edited book's editors are there already
        v['secondary-authors'] = eds
    if v['tertiary-authors'] and role_of('tertiary-authors') == 'editor':
        v['tertiary-authors'] = []
    if not v['authors'] and csl_names(d, 'author') and v['type'] != 'Book':
        v['authors'] = [x for x in (en_name(p) for p in csl_names(d, 'author')) if x]
    if v['type'] == 'Bill' and v.get('tertiary-title') and not v.get('publisher'):
        v['publisher'] = v['tertiary-title']
    elif v.get('tertiary-title'):
        note(spec.get('tertiary-title') if isinstance(spec.get('tertiary-title'), str) else 'collection-title')
    v['tertiary-title'] = ''
    if spec.get('isbn') == 'number' and v.get('isbn'):
        if v.get('number'):                          # a patent's application number
            note(spec.get('number') if isinstance(spec.get('number'), str) else 'call-number')
        v['number'] = v['isbn']
        v['isbn'] = clean(csl_text(d, 'ISBN') or csl_text(d, 'ISSN'))
    if v['type'] == 'Patent' and not v.get('publisher') and csl_text(d, 'authority'):
        v['publisher'] = clean(csl_text(d, 'authority'))       # Mendeley's "Issuer"
    if v['type'] == 'Film or Broadcast' and not v.get('number') and csl_text(d, 'number'):
        v['number'] = clean(csl_text(d, 'number'))     # an episode number: Mendeley prints it ("Number 12")
    if v.get('pages') and not csl_text(d, 'page'):     # a running time or a number of pages: not its pages
        note('dimensions' if spec.get('pages') == 'dimensions' else 'number-of-pages')
        v['pages'] = ''


def mendeley_view(d, italics=True):
    """For Mendeley Reference Manager's EndNote XML import: (EndNote record view, the CSL type Mendeley Cite will
    give it, the fields moved to the notes because they are too long). italics: write a title's italics as
    <i>...</i> typed into it (False: a plain title; see --plain-titles). What Mendeley does with EndNote XML (seen in
    its imports, in the data Mendeley Cite then has, and with tools/mendeley_probe.py):
    - EndNote types it does not know (Dataset, Edited Book, Personal Communication, Map, Music, Dictionary,
      Conference Paper, Artwork ...) become Generic, CSL "article"; Computer Program is "article" too: data and
      software are written as web pages instead (MENDELEY_AS), with what a web page has no field for (version,
      DOI, publisher) in the notes;
    - the Access Date field is dropped (EndNote keeps a Web Page's access date in its Volume and Number, which
      Mendeley takes as volume and issue: Nature styles then print "vol. 2026"): no access date is written;
    - Secondary Title and Number become the source and the issue whatever the type, so a book's series showed as
      if it were a journal; Tertiary Title is dropped: a series goes into the notes;
    - Secondary Authors become editors whatever the type, and Tertiary Authors are dropped
      (mendeley_people_and_numbers);
    - EndNote's italics are dropped, but <i> typed into a title is kept;
    - a record with a field longer than MENDELEY_LIMITS is dropped: such a field goes into the notes."""
    d = dict(d)
    t = d.get('type') or 'document'
    moved = []
    as_type = MENDELEY_AS.get(t)
    if t in MENDELEY_MEDIA:
        as_type = 'webpage' if clean(d.get('URL')) or clean(d.get('DOI')) else 'document'
    if as_type == 'webpage':
        site = csl_text(d, 'container-title') or csl_text(d, 'publisher')
        doi = clean(d.get('DOI'))
        url = 'https://doi.org/' + doi if doi else clean(d.get('URL'))
        moved.append('type: %s' % t)
        if doi:
            moved.append('DOI: %s' % doi)
            if clean(d.get('URL')) and clean(d.get('URL')) != url:
                moved.append('URL: %s' % clean(d['URL']))
        for var in ('version', 'publisher', 'publisher-place', 'medium', 'genre', 'number', 'collection-title'):
            x = clean(csl_text(d, var))
            if x and not (var == 'publisher' and x == site):
                moved.append('%s: %s' % (var, x))
        stays = ('id', 'author', 'title', 'title-short', 'issued', 'language', 'abstract', 'note', 'editor', 'keyword')
        done = stays + ('version', 'publisher', 'publisher-place', 'medium', 'genre', 'number', 'collection-title',
                        'container-title', 'DOI', 'URL')
        for var in CSL_NAME_VARS:                 # the rest a web page has no field for: into the notes too
            if var not in done:
                moved += ['%s: %s' % (var, name_line(p)) for p in csl_names(d, var)]
        for var in CSL_TEXT_VARS:
            if var not in done and var not in CSL_NOT_KEPT and clean(csl_text(d, var)):
                moved.append('%s: %s' % (var, clean(csl_text(d, var))))
        for var in CSL_DATES:
            if var not in ('issued', 'accessed') and d.get(var) and date_text(d[var]):
                moved.append('%s: %s' % (var, date_text(d[var])))
        d = {k: x for k, x in d.items() if k in stays}
        d['type'] = 'webpage'
        if site:
            d['container-title'] = site
        if url:
            d['URL'] = url
    elif as_type:
        moved.append('type: %s' % t)
        d['type'] = as_type
    if d.get('type') == 'document' and not csl_names(d, 'author'):
        for role in ('director', 'composer'):         # its maker as the Generic's author
            if csl_names(d, role):
                d['author'] = csl_names(d, role)
                break
    # Mendeley has one conference type, Conference Proceedings, where a talk (CSL speech) goes too; an EndNote
    # type it does not know (Audiovisual Material, Classical Work ...) would become Generic anyway
    en = 'Conference Proceedings' if t in ('paper-conference', 'speech') else en_type_for(d)
    if en not in MENDELEY_CSL_OF_EN and en != 'Edited Book':
        en = 'Generic'
    v = en_view_from_csl(d, en_type=en)
    # fields Mendeley has no place for (its "Source" is the journal): into the notes
    if v.get('remote-database-name'):
        moved.append('source: %s' % v['remote-database-name'])
    for el in ('remote-database-provider', 'translated-title', 'translated-authors'):
        for x in (v.get(el) if isinstance(v.get(el), list) else [v.get(el)]):
            if clean(x):
                moved.append('%s%s: %s' % (EN_KEPT_PREFIX, EN_FIELD_NAME[el], clean(x)))
    v['remote-database-name'] = v['remote-database-provider'] = v['translated-title'] = ''
    v['translated-authors'] = []
    if v['type'] == 'Edited Book':
        v['type'], v['secondary-authors'], v['authors'] = 'Book', v['authors'], []
    if v['type'] == 'Web Page':
        v['volume'] = v['number'] = ''
    if v['type'] == 'Film or Broadcast' and d.get('type') == 'motion_picture' and v['secondary-title'] \
            and not csl_text(d, 'container-title'):
        moved.append('collection-title: %s' % v['secondary-title'])  # a film's or video's series: as Mendeley's
        v['secondary-title'] = ''                       # Source it would come back as a TV series (from_mendeley_csl)
    spec = en_spec(v['type'])
    if spec.get('secondary-title') == 'collection-title' and v['secondary-title']:
        if not v['tertiary-title']:
            v['tertiary-title'] = v['secondary-title']
        moved.append('collection-title: %s' % v['secondary-title'])
        v['secondary-title'] = v['alt-title'] = ''
    if spec.get('number') == 'collection-number' and v['number']:
        moved.append('collection-number: %s' % v['number'])
        v['number'] = ''
    v['access-date'] = ''
    if v['type'] in DATE_IS_ACCESSED:
        y, m, dd, _ = csl_date(d.get('issued'))
        v['date'] = (MONTHS[m - 1] + (' %d' % dd if dd else '')) if m else ''
    mendeley_people_and_numbers(v, d, spec, moved)
    # Mendeley keeps <i>, <b>, <sup>, <sub> typed into a title, and Mendeley Cite formats them; EndNote's own
    # styles in the XML are dropped (tools/mendeley_probe.py, cases 1 and 10)
    rich = clean(d.get('title') or '')
    if italics and RICH_TAG.search(rich) and v['title_runs'] and plain(rich) == v['title']:
        v['title'] = rich
        v['title_runs'] = [(frozenset(), rich)]
    cut = []
    for el, n in MENDELEY_LIMITS:
        x = v.get(el) or ''
        if len(x) <= n:
            continue
        cut.append(EN_FIELD_NAME.get(el, el))
        moved.append('%s: %s' % (EN_FIELD_NAME.get(el, el), x))
        if el == 'title':
            v['title'] = x[:n - 1].rstrip() + '\u2026'
            v['title_runs'] = [(frozenset(), v['title'])]
        else:
            v[el] = ''
    v['kept'] = moved + [k for k in v['kept'] if k not in moved]
    return v, MENDELEY_CSL_OF_EN.get(v['type'], 'article'), cut


MENDELEY_SHOWS = {
    'preprint': "Mendeley 中它是 Generic 或 Computer Program（CSL \"article\"），Nature、Harvard 和 Chicago 样式会把它印成预印本（“Preprint at https://...”）；请在 Mendeley 中改为 Web Page（数据、软件）或 Book",
    'volume': "它在 Mendeley 中的 Volume 和 Issue 存的是访问日期（EndNote 把网页的访问日期存在 Volume 和 Number 中，Mendeley 照此导入）；Nature 样式会印出“vol. 年份”。请在 Mendeley 中清空这两个字段",
    'italic': "Mendeley 中的标题丢了斜体",
    'abbr': "Mendeley 中没有它的期刊缩写，所以缩写期刊名的样式会印出全名"}
MENDELEY_SHOWS_SHORT = {'abbr': "期刊全名", 'italic': "没有斜体的标题",
                        'preprint': "“Preprint at”（Mendeley 中为 Generic）", 'volume': "“vol. 年份”（访问日期）"}
MONTH_DAY = re.compile(r'(?:%s)(?: \d{1,2})?' % '|'.join(MONTHS), re.I)


def mendeley_shows(doc, m):
    """Keys of MENDELEY_SHOWS: how Mendeley's data m for a reference will look wrong next to the document's doc."""
    out = []
    if m.get('type') == 'article' and (doc.get('type') or 'article') != 'article':
        out.append('preprint')
    if m.get('type') == 'webpage' and re.fullmatch(r'(?:1[89]|20)\d\d', clean(m.get('volume'))) and (
            not clean(m.get('issue')) or MONTH_DAY.fullmatch(clean(m.get('issue')))) and not clean(doc.get('volume')):
        out.append('volume')
    if re.search(r'<i>', doc.get('title') or '', re.I) and not re.search(r'<i>', m.get('title') or '', re.I):
        out.append('italic')
    abbr = clean(doc.get('container-title-short') or doc.get('journalAbbreviation'))
    if m.get('type') == 'article-journal' and abbr and not clean(m.get('container-title-short')) \
            and fold(abbr) != fold(clean(doc.get('container-title'))):     # a one-word journal is its own abbreviation
        out.append('abbr')
    return out


def mendeley_cite_library(path):
    """The references of the Mendeley Cite citations in a Word file, each with its Mendeley id (CSL items)."""
    doc = Docx(path)
    reader = Reader(doc)
    out, seen, ours = [], set(), 0
    for w in reader.works:
        if w.source == 'mendeley-cite' and w.ident and w.csl and w.ident[1] not in seen:
            seen.add(w.ident[1])
            try:
                mine = uuid.UUID(w.ident[1]).version == 5      # made by this program, for an unlinked reference
            except ValueError:
                mine = False
            if mine:
                ours += 1
                continue
            out.append(dict(w.csl, id=w.ident[1]))
    if ours:
        log("  注：%s（在 %s 中）的 id 是本程序而不是 Mendeley 生成的%.0s（是本程序写出的文件？）；不使用%.0s。"
            % (plural(ours, 'reference'), os.path.basename(path), 'has an id made' if ours == 1 else 'have ids made',
               'it is' if ours == 1 else 'they are'))
    if not out:
        raise Stop("%s 中没有 Mendeley Cite 引文，所以提供不了 Mendeley id。请提供一个用 Mendeley Cite 插入过文献的 Word 文件（引用 > Mendeley Cite）。" % path)
    return out


def strip_field_codes(s):
    """Word XML without the codes of its fields: what each field shows stays, as plain text."""
    s = re.sub(r'<w:fldSimple\b[^>]*/>|<w:fldSimple\b[^>]*>|</w:fldSimple>', '', s)
    return re.sub(r'<w:r\b[^>]*>(?:(?!</w:r>).)*?<w:(?:fldChar|instrText|delInstrText)\b(?:(?!</w:r>).)*?</w:r>',
                  '', s, flags=re.S)


def mendeley_cite_xml(tag, sdt_id, runs):
    return ('<w:sdt><w:sdtPr><w:tag w:val="%s"/><w:id w:val="%d"/></w:sdtPr><w:sdtContent>%s</w:sdtContent>'
            '</w:sdt>') % (xattr(tag), sdt_id, runs)


def mendeley_bib_xml(paras, sdt_id):
    return ('<w:sdt><w:sdtPr><w:tag w:val="MENDELEY_BIBLIOGRAPHY"/><w:id w:val="%d"/></w:sdtPr><w:sdtContent>%s'
            '</w:sdtContent></w:sdt>') % (sdt_id, paras)


PARAGRAPH = re.compile(r'<w:p(?=[\s>/])[^>]*/>|<w:p(?=[\s>])[^>]*>.*?</w:p>', re.S)


def paragraphs_of(s, what):
    """The paragraphs of a stretch of body XML. Bookmarks between paragraphs go into the next one (the last ones
    into the last paragraph). Stops on anything else between or inside them (a table, a text box), which would
    otherwise be lost."""
    paras, gaps, pos = [], [], 0
    for m in PARAGRAPH.finditer(s):
        gaps.append(s[pos:m.start()])
        p = m.group(0)
        paras.append(p[:-2].rstrip() + '></w:p>' if p.endswith('/>') else p)
        pos = m.end()
    gaps.append(s[pos:])
    if any(KEEP_MARKERS.sub('', g).strip() for g in gaps) or any(PARA_OPEN.search(p, 1) for p in paras):
        raise Stop("%s中有段落以外的内容（表格、文本框或内容控件）。请在 Word 中把它移出参考文献表，保存后再运行。" % what)
    out, carry = [], ''
    for p, g in zip(paras, gaps):
        carry += ''.join(KEEP_MARKERS.findall(g))
        if carry:
            q = _P_OPEN.match(p)
            p, carry = p[:q.end()] + carry + p[q.end():], ''
        out.append(p)
    carry = ''.join(KEEP_MARKERS.findall(gaps[-1]))
    if carry and out:
        out[-1] = out[-1][:-len('</w:p>')] + carry + '</w:p>'
    return out


def mendeley_bib_edit(x, b, what, sdt_id, wrap=None):
    """Replace a bibliography with a Mendeley Cite bibliography: a content control around the paragraphs it shows,
    without field codes, so the document reads the same until Mendeley Cite writes it anew. sdt_id None: keep
    the paragraphs as plain text instead. wrap: what to put around the paragraphs instead (Word's bibliography).
    -> (start, end, new XML)."""
    wrap = wrap or (lambda body: mendeley_bib_xml(body, sdt_id))
    f, inner = b.field, None
    if f is not None:
        a, z = para_bounds(x, f.start, f.end_end, what)
        head = tail = ''
    else:
        s0, e0, _, c0, c1 = b.sdt
        if PARA_OPEN.search(x, c0, c1):
            a, z = s0, e0
            f = next((g for g in scan_fields(x)[0] if c0 <= g.start and g.end_end <= c1
                      and classify(g.instr) in ('citavi-bibl', 'word-bibl')), None)
            inner = (c0, c1)
        else:
            a, z = para_bounds(x, s0, e0, what)
    s = x[a:z]
    if any(t in s for t in TRACKED):
        raise Stop("%s中有修订。请在 Word 中接受或拒绝所有修订，保存后再运行。" % what)
    check_tracked(x, tracked_spans(x), a, z, what)
    if '<w:commentReference' in s:
        raise Stop("%s中有批注。请在 Word 中移走或删除批注，保存后再运行。" % what)
    for t in ('tbl', 'tc', 'hyperlink', 'sdt'):
        if s.count('<w:%s>' % t) + len(re.findall(r'<w:%s\s' % t, s)) != s.count('</w:%s>' % t):
            raise Stop("%s有一部分在表格、超链接或内容控件中。请在 Word 中把它移出后再运行。" % what)
    if f is None:                          # nothing readable to keep: an empty Mendeley bibliography
        new = '<w:p>%s</w:p>' % kept_markers(x, a, z)
        return a, z, wrap(new) if sdt_id is not None else new
    pa = max(x.rfind('<w:p>', a, f.start), x.rfind('<w:p ', a, f.start))
    pz = x.find('</w:p>', f.end_end)
    if pa < a or pz < 0 or pz + 6 > z:
        raise Stop("%s：文档结构不寻常。" % what)
    pz += 6
    m0 = _P_OPEN.match(x, pa)
    before = after = ''
    if inner:
        # a content control (Citavi, Word): paragraphs before the field's (a heading) stay outside; everything
        # from the field's paragraph to the end of the content control is the bibliography
        head, tail = x[inner[0]:pa], ''
        paras = paragraphs_of(x[pa:inner[1]], what)
    else:
        if f.simple:
            before, result, after = x[m0.end():f.start], x[f.begin_end:f.end] if f.end > f.begin_end else '', \
                x[f.end_end:pz - 6]
        else:
            before = x[m0.end():run_start(x, f.start, pa)]
            result = x[x.find('</w:r>', f.sep_end) + 6:run_start(x, f.end, pa)] if f.sep is not None else ''
            after = x[x.find('</w:r>', f.end_end) + 6:pz - 6]
        paras = paragraphs_of(m0.group(0) + result + '</w:p>', what)
    paras = [strip_field_codes(p) for p in paras]
    # empty paragraphs at either end, and headings, stay outside: Mendeley Cite writes only the entries
    empty = lambda p: not visible_text(p).strip() and not re.search(r'<w:(?:drawing|pict|object)\b', p)
    lead, trail = [], []
    while len(paras) > 1 and (empty(paras[0]) or re.search(
            r'<w:pStyle w:val="[^"]*(?:[Hh]eading|[Tt]itle|berschrift)', paras[0])):
        lead.append(paras.pop(0))
    while len(paras) > 1 and empty(paras[-1]):
        trail.insert(0, paras.pop())
    for p in paras[:-1] if not trail else paras:
        if '<w:sectPr' in (_P_OPEN.match(p).group(1) or ''):
            raise Stop("%s中有分节符。请在 Word 中把分节符移出参考文献表（或删除），保存后再运行。" % what)
    before_p = after_p = ''
    if lead:                                   # text before the field goes back into its own paragraph
        q = _P_OPEN.match(lead[0])
        lead[0] = lead[0][:q.end()] + before + lead[0][q.end():]
    elif re.search(r'<w:t\b', before):
        before_p = '<w:p>%s%s</w:p>' % (_SECT.sub('', m0.group(1) or ''), before)
    elif KEEP_MARKERS.search(before):          # only bookmarks: they go into the first entry
        q = _P_OPEN.match(paras[0])
        paras[0] = paras[0][:q.end()] + ''.join(KEEP_MARKERS.findall(before)) + paras[0][q.end():]
    if trail:                                  # text after the field, likewise
        trail[-1] = trail[-1][:-len('</w:p>')] + after + '</w:p>'
    else:
        last_ppr = _P_OPEN.match(paras[-1]).group(1) or ''
        if '<w:sectPr' in last_ppr:            # the section break stays outside the Mendeley bibliography
            q = _P_OPEN.match(paras[-1])
            paras[-1] = paras[-1][:q.start(1)] + _SECT.sub('', last_ppr) + paras[-1][q.end(1):]
            after_p = '<w:p>%s%s</w:p>' % (last_ppr, after if re.search(r'<w:t\b', after) else '')
        elif re.search(r'<w:t\b', after):
            after_p = '<w:p>%s%s</w:p>' % (last_ppr, after)
    body = ''.join(paras)
    new = (strip_field_codes(head) + before_p + ''.join(lead) +
           (wrap(body) if sdt_id is not None else body) +
           ''.join(trail) + after_p + strip_field_codes(tail))
    return a, z, new


def rels_name(part):
    folder, name = part.rsplit('/', 1) if '/' in part else ('', part)
    return (folder + '/' if folder else '') + '_rels/' + name + '.rels'


def add_relationship(rels, rtype, target):
    """-> (relationships XML with one more, its id)."""
    if not rels:
        rels = XML_HEAD + '<Relationships xmlns="%s"></Relationships>' % PKG_REL_NS
    taken = set(re.findall(r'\bId="([^"]*)"', rels))
    n = 1
    while 'rId%d' % n in taken:
        n += 1
    rid = 'rId%d' % n
    rel = '<Relationship Id="%s" Type="%s" Target="%s"/>' % (rid, rtype, xattr(target))
    i = rels.rfind('</Relationships>')
    if i < 0:
        rels = re.sub(r'<Relationships\b([^>]*?)\s*/>', lambda m: '<Relationships%s>%s</Relationships>'
                      % (m.group(1), rel), rels, count=1)
    else:
        rels = rels[:i] + rel + rels[i:]
    return rels, rid


def add_override(types, part, ctype):
    if re.search(r'PartName="/%s"' % re.escape(part), types, re.I):
        return types
    i = types.rfind('</Types>')
    return types[:i] + '<Override PartName="/%s" ContentType="%s"/>' % (xattr(part), ctype) + types[i:]


def we_properties(x, props):
    """A web extension part with these add-in settings (name -> JSON text) set; the others kept; sorted by name,
    as Word writes them."""
    p = re.search(r'<(\w+):webextension\b', x)
    p = p.group(1) if p else 'we'
    m = re.search(r'<%s:properties\s*/>|<%s:properties\s*>(.*?)</%s:properties>' % (p, p, p), x, re.S)
    have = {}
    for q in re.findall(r'<%s:property\b[^>]*/>' % p, m.group(1) or '') if m else []:
        n, v = re.search(r'\bname="([^"]*)"', q), re.search(r'\bvalue="([^"]*)"', q)
        if n:
            have[html.unescape(n.group(1))] = html.unescape(v.group(1)) if v else ''
    have.update(props)
    body = '<%s:properties>%s</%s:properties>' % (p, ''.join(
        '<%s:property name="%s" value="%s"/>' % (p, xattr(k), xattr(v)) for k, v in sorted(have.items())), p)
    if m:
        return x[:m.start()] + body + x[m.end():]
    i = x.find('<%s:bindings' % p)
    i = i if i >= 0 else x.rfind('</%s:webextension>' % p)
    return x[:i] + body + x[i:]


def mendeley_webextension(doc):
    """The part that holds Mendeley Cite's settings in this document, or None."""
    for n in doc.names:
        if '/webextensions/' in '/' + n.lower() and n.lower().endswith('.xml') and '_rels/' not in n:
            x = doc.read(n)
            if re.search(r'<\w+:reference\b[^>]*\bid="%s"' % MENDELEY_ADDIN[0], x, re.I) and \
                    re.search(r'<\w+:webextension\b', x):
                return n
    return None


def mendeley_style_title(doc):
    """The style Mendeley Cite is set to in this document ('' if none)."""
    n = mendeley_webextension(doc)
    m = re.search(r'\bname="MENDELEY_CITATIONS_STYLE"\s+value="([^"]*)"', doc.read(n)) if n else None
    try:
        d = json.loads(html.unescape(m.group(1))) if m else {}
    except ValueError:
        d = {}
    return clean((d.get('title') or d.get('id') or '') if isinstance(d, dict) else '')


def mendeley_settings_parts(doc, new_parts):
    """The package parts that hold Mendeley Cite's settings for the converted document: its list of citations
    (as they are in the converted text, in order), and its bibliography marked for updating."""
    cites = []
    for part, _ in doc.story_parts():
        x = new_parts.get(part) or doc.read(part)
        if 'MENDELEY_CITATION' not in x:
            continue
        for s in scan_sdts(x):
            obj = mendeley_tag_obj(s[2]) if s[2].upper().startswith('MENDELEY_CITATION') else None
            if obj is None:
                continue
            entry = {}
            for k, v in obj.items():
                if k == 'citationItems':
                    entry['citationTag'] = s[2]
                entry[k] = v
            entry.setdefault('citationTag', s[2])
            cites.append(entry)
    stamp = str(int((datetime.datetime.now(datetime.timezone.utc) -
                     datetime.datetime(1970, 1, 1, tzinfo=datetime.timezone.utc)).total_seconds() * 1000))
    props = {'MENDELEY_BIBLIOGRAPHY_IS_DIRTY': 'true', 'MENDELEY_BIBLIOGRAPHY_LAST_MODIFIED': stamp,
             'MENDELEY_CITATIONS': mendeley_json(cites)}
    out = {}
    n = mendeley_webextension(doc)
    if n:
        x = doc.read(n)
        if 'MENDELEY_CITATIONS_STYLE' not in x:
            props['MENDELEY_CITATIONS_STYLE'] = mendeley_json(MENDELEY_STYLE)
        out[n] = we_properties(x, props)
        return out
    props['MENDELEY_CITATIONS_STYLE'] = mendeley_json(MENDELEY_STYLE)
    ref = '<we:reference id="%s" version="%s" store="%s" storeType="%s"/>' % MENDELEY_ADDIN
    we = (XML_HEAD + '<we:webextension xmlns:we="%s" id="{%s}">%s<we:alternateReferences>%s</we:alternateReferences>'
          '<we:properties/><we:bindings/><we:snapshot xmlns:r="%s"/></we:webextension>') % (
        WE_NS, str(uuid.uuid4()).upper(), ref, ref, OFFICE_R_NS)
    root = doc.read('_rels/.rels')
    m = re.search(r'<Relationship\b(?=[^>]*\bType="%s")[^>]*\bTarget="([^"]+)"' % re.escape(WE_TASKPANES_REL), root)
    panes = m.group(1).lstrip('/') if m else 'word/webextensions/taskpanes.xml'
    folder = panes.rsplit('/', 1)[0] + '/' if '/' in panes else ''
    n = 1
    while '%swebextension%d.xml' % (folder, n) in doc.names:
        n += 1
    we_name = '%swebextension%d.xml' % (folder, n)
    out[we_name] = we_properties(we, props)
    prels = doc.read(rels_name(panes)) if rels_name(panes) in doc.names else ''
    prels, rid = add_relationship(prels, WE_REL, we_name[len(folder):])
    out[rels_name(panes)] = prels
    pane = ('<wetp:taskpane dockstate="right" visibility="0" width="350" row="0"><wetp:webextensionref '
            'xmlns:r="%s" r:id="%s"/></wetp:taskpane>') % (OFFICE_R_NS, rid)
    if panes in doc.names:
        tp = doc.read(panes)
        pf = re.search(r'<(\w+):taskpanes\b', tp)
        pf = pf.group(1) if pf else 'wetp'
        empty = re.search(r'<%s:taskpanes\b([^>]*?)\s*/>' % pf, tp)    # an add-in list left empty
        if empty:
            tp = tp[:empty.start()] + '<%s:taskpanes%s></%s:taskpanes>' % (pf, empty.group(1), pf) + tp[empty.end():]
        i = tp.rfind('</%s:taskpanes>' % pf)
        if i < 0:
            raise Stop("文档的加载项列表（%s）形式不寻常；未写出任何文件。" % panes)
        out[panes] = tp[:i] + pane.replace('wetp:', pf + ':') + tp[i:]
    else:
        out[panes] = XML_HEAD + '<wetp:taskpanes xmlns:wetp="%s">%s</wetp:taskpanes>' % (WETP_NS, pane)
        if not m:
            out['_rels/.rels'] = add_relationship(root, WE_TASKPANES_REL, panes)[0]
    types = new_parts.get('[Content_Types].xml') or doc.read('[Content_Types].xml')
    types = add_override(types, panes, WE_TASKPANES_CT)
    out['[Content_Types].xml'] = add_override(types, we_name, WE_CT)
    return out


def doc_style_name(doc):
    """The citation style the document was in, as far as it says: (name, is it APA)."""
    st = zotero_doc_state(doc)
    if st['style']:
        name = st['style'].rstrip('/').rsplit('/', 1)[-1]
        return name, name == 'apa'
    try:
        x = doc.read('word/settings.xml')
    except KeyError:
        x = ''
    m = re.search(r'<w:docVar w:name="EN\.Layout" w:val="([^"]*)"', x)
    if m:
        s = re.search(r'<Style>(.*?)</Style>', html.unescape(m.group(1)), re.S)
        if s:
            name = html.unescape(s.group(1)).strip()
            return name, bool(re.match(r'APA\s*7', name, re.I))
    try:
        c = doc.read('docProps/custom.xml')
    except KeyError:
        c = ''
    m = re.search(r'name="Mendeley Citation Style_1"[^>]*>\s*<vt:lpwstr>(.*?)</vt:lpwstr>', c, re.S)
    if m:
        name = html.unescape(m.group(1)).rstrip('/').rsplit('/', 1)[-1]
        return name, name == 'apa'
    for n in doc.names:                   # Word's own: <b:Sources SelectedStyle="\APA.XSL" StyleName="APA" Version="6">
        if re.match(r'customXml/item\d*\.xml$', n):
            head = xml_text_from_bytes(doc.zip.read(n))[:3000]
            m = re.search(r'<(?:\w+:)?Sources\b[^>]*>', head)
            if m and any(ns in head for ns in B_NAMESPACES):
                sn = re.search(r'\bStyleName="([^"]+)"', m.group(0))
                ver = re.search(r'\bVersion="(\d+)"', m.group(0))
                if sn:
                    name = html.unescape(sn.group(1)).strip() + (' %s' % ver.group(1) if ver else '')
                    return name, bool(re.match(r'APA 7$', name))
    return '', False


def cmd_to_mendeley(args):
    export = getattr(args, 'mendeley_export', None)
    if args.library and not args.library.lower().endswith(WORD_EXT):
        if export:
            raise Stop("请只提供一个 Mendeley 导出文件，不要两个（%s 和 %s）。" % (args.library, export))
        export, args.library = args.library, None
    if export and export.lower().endswith('.bib'):
        raise Stop("无法读取 BibTeX 导出文件。请在 Mendeley Reference Manager 中改为把库导出为 EndNote XML（或 RIS）：File > Export All。")
    doc = Docx(args.document)
    joined = (0, 0) if getattr(args, 'no_join', False) else join_word_citations(doc)
    reader = Reader(doc)
    describe_reader(reader, doc)
    log_joined(*joined)
    st = zotero_doc_state(doc)
    sources = MODE_SOURCES['to-mendeley']
    if st['transfer']:
        raise Stop("文档是 Zotero 的转移格式。请在 Word 中打开它，点 Zotero > Refresh，保存后再运行。")
    stop_on_reader_problems(reader, sources, 'mendeley')
    cites, works = collect_items(reader, sources)
    if not cites:
        if st['bookmarks']:
            raise Stop("Zotero 引文存成了书签。在 Word 中点 Zotero > Document Preferences，取消勾选“引注存储为书签”，保存后再运行。")
        if any(c.source == 'mendeley-cite' for c in reader.cites):
            raise Stop("这些引文已经是 Mendeley Cite 引文：没有可转换的。")
        no_citations_stop(doc, reader, "Zotero、EndNote、Mendeley Desktop、Citavi 或 Word 引文", 'mendeley')
    check_work_data(works)
    works += uncited_word_works(reader, args)
    _, mc_works = collect_items(reader, ('mendeley-cite',))
    groups = [g for g in group_works(works + [w for w in mc_works if w.csl])
              if any(w.source in sources for w in g.works)]
    for i, g in enumerate(groups, 1):
        g.n = i
        mc = [w for w in g.works if w.source == 'mendeley-cite' and w.ident]
        g.mid, g.mdata, g.how = (mc[0].ident[1], mc[0].csl, "来自文档中已有的 Mendeley Cite 引文") if mc else ('', None, '')
        g.in_doc = bool(mc)
    log_cited(groups)
    keep = getattr(args, 'keep_document_data', False)
    dw = data_warnings(groups)
    if dw:
        log("文献数据中可能的错误（来自文献管理软件；请在那里更正，在 Word 中更新引文，然后再运行）：")
        for x in dw:
            log('   ' + x)
    notes = []
    x = invisible_exclusions(cites)
    if x:
        notes.append(x)
    for c in cites:
        if c.props.get('dontUpdate'):
            notes.append("第 %d 条引文被手动修改过（“%s”）；它以 Mendeley Cite 的“manual override”保留这段文字，所以 Mendeley Cite 不会改它。"
                         % (c.n, short(plain(c.props.get('plainCitation', '')), 50)))
    notes += new_source_notes(reader, cites, carried=not getattr(args, 'no_uncited', False))
    un = sum(1 for g in groups if g.uncited)
    if un:
        notes.append("Mendeley Cite 不能列出正文中没有引用的文献，所以 Word 源列表中的 %s%.0s不在新的参考文献表中；导入文件中有它们%.0s（除非 Mendeley 库中已有%.0s）。要让它们%.0s出现在参考文献表中，请在正文中引用%.0s。" % (
                         plural(un, 'uncited source'), 'is' if un == 1 else 'are', 'it' if un == 1 else 'them',
                         'it' if un == 1 else 'them', 'it' if un == 1 else 'them', 'it' if un == 1 else 'them'))
    for b in reader.bibs:
        d = (b.data or {}) if b.source in sources else {}
        n = {k: len(d.get(k) or []) for k in ('uncited', 'custom', 'omitted')}
        one = lambda k, a, b: a if n[k] == 1 else b
        if n['uncited']:
            notes.append("Zotero 参考文献表中有 %s%.0s在正文中未被引用；Mendeley Cite 只列出被引用的文献，所以更新参考文献表时会去掉它们%.0s。" % (
                             plural(n['uncited'], 'entry', 'entries'), one('uncited', 'is', 'are'),
                             one('uncited', 'it drops', 'they drop')))
        if n['custom']:
            notes.append("Zotero 参考文献表中有 %s%.0s被手动修改过；Mendeley Cite 更新参考文献表时会重写它们%.0s。" % (plural(n['custom'], 'entry', 'entries'),
                                                        one('custom', 'was', 'were'), one('custom', 'it', 'them')))
        if n['omitted']:
            notes.append("从 Zotero 参考文献表中手动去掉的 %s会在 Mendeley Cite 更新时回来%.0s。"
                         % (plural(n['omitted'], 'entry', 'entries'), one('omitted', 'comes', 'come')))
    if any(c.source == 'mendeley-cite' for c in reader.cites):
        notes.append("文档中已有的 Mendeley Cite 引文保持不变。")
    name, is_apa = doc_style_name(doc)
    kept_style = mendeley_style_title(doc)
    if kept_style:
        notes.append("Mendeley Cite 保留本文档的样式“%s”。" % kept_style)
    elif not is_apa:
        notes.append("新文件中 Mendeley Cite 设为“APA 7th edition”%s。想要别的样式，请在 Mendeley Cite > Citation Settings 中选择；这会重新排版每条引文和参考文献表。" % ("（文档原来用的是“%s”）" % name if name else ''))
    for g in groups:                      # Mendeley Desktop citations carry their Mendeley document id
        if not g.mid:
            for u in (u for w in g.works if w.source == 'mendeley' for u in w.uris):
                m = MENDELEY_DESKTOP_URI.search(u)
                if m:
                    g.mid, g.how = str(uuid.UUID(m.group(1))), "来自 Mendeley Desktop 引文中的链接"
                    break
    n_diff = 0
    if args.library:
        lib = mendeley_cite_library(args.library)
        log("%s 中的 Mendeley Cite 引文：%s" % (os.path.basename(args.library), plural(len(lib), 'reference')))
        index = Index([Ref.from_csl(d, obj=d) for d in lib])
        twice = []
        for g in groups:
            if g.mdata is not None:
                continue
            cands, how = index.find(g)
            if not cands:
                continue
            best, others = pick(cands)
            if best is None:
                log("  有多篇 Mendeley 文献可能是 %s；不链接它。" % g.label())
                continue
            if others:
                twice.append(g)
            g.mid, g.mdata, g.how = best.obj['id'], best.obj, "在 %s 中找到（%s）" % (
                os.path.basename(args.library), how)
        if twice:
            log("  注：%s在 Mendeley 库中出现了不止一次（%s）；引文各用其中一条。如果在 Mendeley 中合并这些重复文献，它会保留一条、删掉其余的：合并后请把这些文献重新插入 %s，再运行一次，以免引文指向被 Mendeley 删掉的文献。" % (plural(len(twice), 'reference is', 'references are'),
                                       '; '.join(g.label() for g in twice[:5]) + ('; ...' if len(twice) > 5 else ''),
                                       os.path.basename(args.library)))
    seen = {}
    for g in groups:
        if g.mid and g.mid in seen:
            log("  注：%s 和 %s 都对上同一篇 Mendeley 文献；第二篇不链接。"
                % (seen[g.mid].label(), g.label()))
            g.mid, g.mdata, g.how = '', None, ''
        elif g.mid:
            seen[g.mid] = g
    linked = [g for g in groups if g.mid]
    hows = {}
    for g in linked:
        hows[g.how] = hows.get(g.how, 0) + 1
    log("%s：%d / %d%s" % ("在 Mendeley 库中找到" if keep else "已链接到 Mendeley 文献",
                            len(linked), len(groups), "（%s）" % '；'.join(
        '%s %d 条' % (h, n) for h, n in sorted(hows.items(), key=lambda x: -x[1])) if hows else ''))
    shows = {}
    for g in groups:
        if g.mdata is None or g.in_doc:
            continue
        for w in g.works:
            if w.source not in sources:
                continue
            exp = dict(w.en) if w.en else en_view_from_csl(w.csl)
            exp['_csl_type'] = g.mdata.get('type', '')
            diffs = compare(exp, en_view_from_csl(g.mdata), 'xml', ('文档', 'Mendeley'))
            seen = mendeley_shows(g.csl, g.mdata)
            for k in seen:
                shows.setdefault(k, []).append(g)
            if diffs or seen:
                n_diff += 1
                log('  %s' % w.label())
                for d in diffs:
                    log('      ' + d)
                for k in seen:
                    log("      %s：%s" % ("在 Mendeley 中" if keep else "在参考文献表中", MENDELEY_SHOWS[k]))
            break
    if any(g.mdata is not None and not g.in_doc for g in groups):
        log('  %s' % ("文档和 Mendeley 之间有 %s。%s" % (
            plural(n_diff, 'reference differs', 'references differ'),
            "转换后的引文保留文档中的数据（--keep-document-data）。" if keep else
            "转换后的引文像 Mendeley Cite 那样使用 Mendeley 的数据；请更正错误的一方。") if n_diff else "Mendeley 文献与文档数据一致。"))
    if shows and not keep:
        log("  用 Mendeley 的数据，参考文献表会显示：%s。" % '；'.join(
            '%s（%s）' % (MENDELEY_SHOWS_SHORT[k], plural(len(v), 'reference'))
            for k, v in sorted(shows.items(), key=lambda kv: -len(kv[1]))))
        log("  避免的办法：在 Mendeley 中更正这些文献（在 Mendeley Cite 中点 Refresh References 会带入更正）；或在 Mendeley 中删除它们，对文档运行本程序但不给第二个文件（导入文件就会包含每篇文献，并按让 Mendeley 保留更多数据的方式写出），导入这个文件，在 Mendeley Cite 文件中重新插入它们，再运行；或改为保留本文档的数据（--keep-document-data，或窗口中的“本文档的，不链接”）。")
    if n_diff and args.strict:
        raise Stop("--strict：文献有不一致，所以未写出任何文件。")
    g_in = []                              # in the library (by its export), but not linked
    if export:
        recs, fmt = read_endnote_export(export)
        if not recs:
            raise Stop("%s 中没有找到任何文献。" % export)
        log("Mendeley 导出文件：%s（%s，%s）" % (os.path.basename(export), 'EndNote XML' if fmt == 'xml' else 'RIS',
                                              plural(len(recs), 'reference')))
        index = Index([Ref.from_en(r) for r in recs])
        hows = {}
        for g in groups:
            if g.mid:
                continue
            cands, how = index.find(g)
            if cands:
                g_in.append(g)
                hows[how] = hows.get(how, 0) + 1
        missing = [g for g in groups if not g.mid and g not in g_in]
        log("已在 Mendeley 库中：%d / %d%s；不在库中：%d" % (
            len(groups) - len(missing), len(groups), "（%d 条已链接，%d 条在导出文件中找到：%s）" % (
                sum(1 for g in groups if g.mid), len(g_in), '，'.join('%s %d 条' % (h, n) for h, n in sorted(
                    hows.items(), key=lambda x: -x[1]))) if g_in else '', len(missing)))
        if missing:
            log("不在 Mendeley 库中：")
            for g in missing[:60]:
                log('   %s' % g.label())
            if len(missing) > 60:
                log('   …')
    for g in groups:
        found = bool(g.mid)
        if keep and found and not g.in_doc:
            g.mid, g.mdata = '', None        # --keep-document-data: in the library, but not linked to it
        g.linked = bool(g.mid)
        g.in_library = found or g in g_in
        if not g.mid:
            g.mid = str(uuid.uuid5(MENDELEY_ID_NS, g.ident))      # the same on every run
    for n in notes:
        log("  注：" + n)
    for w in doc_warnings(doc, reader, 'mendeley'):
        log("  注：" + w)

    taken = set()
    for part, _ in doc.story_parts():
        taken.update(int(v) for v in re.findall(r'<w:id w:val="(-?\d+)"', doc.read(part)))
    rnd = random.Random()

    def new_sdt_id():
        while True:
            v = rnd.randint(-2 ** 31, 2 ** 31 - 1)
            if v not in taken and v:
                taken.add(v)
                return v

    in_full = {id(it.work.group) for c in cites for it in c.items if not it.author_only}
    edits, spans, cite_notes, written = {}, {}, [], 0
    for c in cites:
        x = doc.read(c.part)
        what = "第 %d 条引文" % c.n
        if c.part not in spans:
            spans[c.part] = tracked_spans(x)
        if c.field is not None:
            a, b, pre, post = run_bounds(x, c.field, what)
            shown, ca, cb = result_runs(x, c.field), a, b
        else:
            a, b, pre, post, shown, ca, cb = sdt_cite_bounds(x, c.sdt, what)
        check_span(x, ca, cb, what)
        check_tracked(x, spans[c.part], a, b, what)
        markers = kept_markers(x, a, b)
        shown = re.sub(r'<w:hyperlink\b[^>]*>|</w:hyperlink>', '', shown)
        shown = strip_field_codes(COMMENT_RUN.sub('', KEEP_MARKERS.sub('', shown)))
        if all(it.author_only for it in c.items) and all(id(it.work.group) in in_full for it in c.items):
            # "Smith" before "(2020)": Mendeley Cite has no author-only citation, so the name stays as text
            edits.setdefault(c.part, []).append((a, b, pre + shown + markers + post))
            cite_notes.append("第 %d 条引文只显示作者（“%s”）；Mendeley Cite 没有这种引文，所以它保留为纯文本。" % (c.n, short(clean(visible_text(shown)), 40)))
            continue
        items = []
        for it in c.items:
            g = it.work.group
            ci = {'id': g.mid, 'itemData': mendeley_item_data(g.mdata if g.mdata is not None else g.csl, g.mid),
                  'isTemporary': False}
            if it.locator:
                ci['locator'], ci['label'] = it.locator, it.label or 'page'
            if it.prefix:
                ci['prefix'] = it.prefix
            if it.suffix:
                ci['suffix'] = it.suffix
            if it.suppress_author:
                ci['suppress-author'] = True
            if it.author_only:
                ci['author-only'] = True
                cite_notes.append("第 %d 条引文只显示 %s 的作者；Mendeley Cite 更新它时可能会显示整条引文。" % (c.n, g.label()))
            if it.hidden:
                cite_notes.append("第 %d 条引文中，%s 原是“只在参考文献表中显示”；Mendeley Cite 没有这个选项，所以它现在在正文中被引用（不需要就在正文中删掉它；它也会随之离开参考文献表）。" % (c.n, g.label()))
            if it.exclude_year:
                cite_notes.append("第 %d 条引文隐藏了年份；Mendeley Cite 做不到，所以会显示年份。" % c.n)
            if it.suppress_title:
                cite_notes.append(TITLE_NOTE % (c.n, 'Mendeley Cite'))
            items.append(ci)
        if not visible_text(shown).strip():
            shown = '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % xesc(rough_citation(c.items))
            cite_notes.append("第 %d 条引文原来没有文字；在 Mendeley Cite 排版之前，它显示“%s”。"
                              % (c.n, short(visible_text(shown), 50)))
        lead = ''
        if len(c.items) == 1 and c.items[0].author_year and not c.items[0].suppress_author:
            # EndNote's "Smith (2020)": in Mendeley Cite, the name as text and a citation without the author
            text = visible_text(shown)
            mm = re.match(r'^(.*?\S)\s*([(\[].*)$', text, re.S)
            if mm:
                rpr = citation_rpr(shown)
                lead = '<w:r>%s<w:t xml:space="preserve">%s </w:t></w:r>' % (rpr, xesc(mm.group(1)))
                shown = '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (rpr, xesc(mm.group(2)))
                items[0]['suppress-author'] = True
                cite_notes.append("第 %d 条引文（“Author (Year)”形式）：姓名现在是普通文字，后面跟一条不显示作者的引文。" % c.n)
        # One plain run, as Mendeley Cite writes: it puts its own text into the content control, and text it writes
        # into runs that carry the old formatting (a numbered style's superscript, say) came out garbled.
        text = clean(visible_text(shown))
        shown = '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (citation_rpr(shown), xesc(text))
        manual = bool(c.props.get('dontUpdate'))
        ni = c.props.get('noteIndex')
        obj = {'citationID': 'MENDELEY_CITATION_%s' % uuid.uuid4(),
               'properties': {'noteIndex': ni if type(ni) is int else 0},
               'isEdited': False,
               'manualOverride': {'isManuallyOverridden': manual, 'citeprocText': faces_html(runs_faces(shown)),
                                  'manualOverrideText': clean(visible_text(shown)) if manual else ''},
               'citationItems': items}
        edits.setdefault(c.part, []).append(
            (a, b, pre + lead + mendeley_cite_xml(mendeley_tag(obj), new_sdt_id(), shown) + markers + post))
        written += 1
    for n in cite_notes:
        log("  注：" + n)
    has_mc_bib = any(b.source == 'mendeley-cite' for b in reader.bibs)
    first = True
    for b in reader.bibs:
        if b.source not in sources:
            continue
        x = doc.read(b.part)
        if first and not has_mc_bib:
            edits.setdefault(b.part, []).append(mendeley_bib_edit(x, b, "参考文献表", new_sdt_id()))
            first = False
        else:
            edits.setdefault(b.part, []).append(mendeley_bib_edit(x, b, 'A bibliography', None))
            log("  注：文档%s；旧的 %s 参考文献表保留为纯文本。请在 Word 中删除它。"
                % ("已有一个 Mendeley Cite 参考文献表" if has_mc_bib else "有不止一个参考文献表",
                   MANAGER_NAME.get(b.source, 'Word')))
    new_parts = {}
    for part, ed in edits.items():
        new = unwrap_emptied_sdts(apply_edits(doc.read(part), ed))
        well_formed(new, part)
        new_parts[part] = new
    left, found = 0, 0
    for part, _ in doc.story_parts():
        x = new_parts.get(part) or doc.read(part)
        fs, _, _ = scan_fields(x)
        left += sum(1 for f in fs if classify(f.instr) in ('zotero', 'zotero-bibl', 'mendeley', 'mendeley-bibl',
                                                              'endnote', 'endnote-bibl', 'word', 'word-bibl',
                                                              'citavi', 'citavi-bibl'))
        for s in scan_sdts(x) if 'MENDELEY_' in x else []:
            if s[2].upper().startswith('MENDELEY_CITATION'):
                obj = mendeley_tag_obj(s[2])
                if obj is None or not obj.get('citationItems'):
                    raise Stop("有一条转换后的引文读不回来；未写出任何文件。请报告此问题。")
                found += 1
    want = written + sum(1 for c in reader.cites if c.source == 'mendeley-cite')
    if left or found != want:
        raise Stop("转换后的文档没有通过自身核对（剩下 %d 个旧引文域；Mendeley Cite 引文 %d / %d）；未写出任何文件。请报告此问题。" % (left, found, want))
    new_parts.update(mendeley_settings_parts(doc, new_parts))
    for part in new_parts:
        if part.endswith('.xml') or part.endswith('.rels'):
            well_formed(new_parts[part], part)
    todo = [g for g in groups if not g.in_library]
    unlinked = [g for g in groups if not g.linked]
    if any(w.source == 'endnote' for g in todo for w in g.works):
        log("  注：" + ENDNOTE_LEFT_OUT_MENDELEY)
    if args.check:
        log("只检查（--check）：未写出任何文件。")
        return 0
    out = free_name(out_name(args, '_Mendeley'))
    doc.write(out, new_parts)
    log("已写出：%s（%s）" % (out, plural(written, "Mendeley Cite 引文")))
    imp = None
    if todo:
        args.collections_field = 'keywords'          # Mendeley keeps EndNote keywords; it has no Label field
        xml, n_rec, types, _ = endnote_records(args, doc, todo, mendeley=True)
        imp = free_name(base_out(args, '_Mendeley_import', '.xml'))
        with open(imp, 'w', encoding='utf-8') as f:
            f.write(xml)
        log("已写出：%s（%s，%s；EndNote XML 格式：%s）" % (
            imp, plural(n_rec, 'reference'), "Mendeley 库中没有" if export else
            "在 %s 中没有找到" % os.path.basename(args.library) if args.library else
            "没有链接到 Mendeley 库", ', '.join('%s %d' % (k, n) for k, n in sorted(types.items()))))
    elif export:
        log("不需要导入：Mendeley 库中已有每一篇文献。")
    log("下一步：1. Word：打开 %s；引用 > Mendeley Cite（登录）。点一条引文：Mendeley Cite 会显示它的文献。要重新排版全部内容，在 Citation Settings 中选样式，或点 More > Refresh References。" % os.path.basename(out))
    step = 2
    if todo and export:
        log("      %d. Mendeley Reference Manager：+ Add references > Import library > EndNote XML；选 %s。其中只有库中没有的 %s，所以不会重复。"
            % (step, os.path.basename(imp), plural(len(todo), 'reference')))
        step += 1
    elif todo:
        log("      %d. 如果 Mendeley 库中还没有这些文献：Mendeley Reference Manager：+ Add references > Import library > EndNote XML；选 %s。库中已有的文献不要导入，否则会重复。要让这个文件只含缺少的文献，请导出 Mendeley 库（File > Export All > EndNote XML），并一起提供这个文件（--mendeley-export，或窗口中的“Mendeley 导出文件”）。Mendeley 不能读取 .json 文件。" % (step, os.path.basename(imp)))
        step += 1
    if unlinked and keep:
        log("      引文保留本文档的数据（--keep-document-data）：Mendeley Cite 据此排版，Refresh References 不会改变它们。如果从库中再次引用其中某篇文献，Mendeley Cite 会在参考文献表中把它列第二次。")
    elif unlinked:
        AFTER_RUN['link_mendeley'] = True
        them = 'it' if len(unlinked) == 1 else 'them'
        log("      %s没有链接到 Mendeley 库；Mendeley Cite 用文档中存的数据排版它们%.0s。" % (plural(len(unlinked), 'reference is', 'references are'), them))
        log("      %d. 要把它们%.0s链接到 Mendeley 库中的文献（可选）%s：在一个新的 Word 文档中用 Mendeley Cite 插入它们%.0s（勾选它们%.0s，点 Insert citation），保存，再把这个文件作为第二个文件运行一次。" % (step, them, "，待库中有了它们%.0s" % them if todo else '',
                       'it' if len(unlinked) == 1 else 'them all', them))
    write_report(base_out(args, '_Mendeley_report', '.txt'), args)
    return 0


ENDNOTE_LEFT_OUT_MENDELEY = ("EndNote 不会把 Abstract、Notes 和 Research Notes 字段存进 Word 文档，所以来自 EndNote 引文的文献没有这些内容。要在 Mendeley 中有它们：把 EndNote 库导出为 XML（File > Export），在 Mendeley 中导入这个文件，而不是这里写出的导入文件。")


# ============================================================================ to Word's own citations

WORD_STYLE = ('\\APASixthEditionOfficeOnline.xsl', 'APA', '6')      # what Word 2013 to Microsoft 365 write
CUSTOMXML_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml'
CUSTOMXML_PROPS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps'
CUSTOMXML_PROPS_CT = 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml'
DS_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/customXml'
# CSL type -> Word's source type (Word has 17, References > Manage Sources); the other types become Misc
WORD_TYPE_OUT = {
    'article-journal': 'JournalArticle', 'review': 'JournalArticle', 'review-book': 'JournalArticle',
    'article-magazine': 'ArticleInAPeriodical', 'article-newspaper': 'ArticleInAPeriodical', 'book': 'Book',
    'classic': 'Book', 'chapter': 'BookSection', 'entry': 'BookSection', 'entry-dictionary': 'BookSection',
    'entry-encyclopedia': 'BookSection', 'paper-conference': 'ConferenceProceedings', 'report': 'Report',
    'thesis': 'Report', 'song': 'SoundRecording', 'motion_picture': 'Film', 'broadcast': 'Film',
    'interview': 'Interview', 'patent': 'Patent', 'webpage': 'DocumentFromInternetSite',
    'post': 'DocumentFromInternetSite', 'post-weblog': 'DocumentFromInternetSite', 'legal_case': 'Case',
    'graphic': 'Art', 'map': 'Art', 'figure': 'Art', 'performance': 'Performance', 'software': 'ElectronicSource',
    'dataset': 'ElectronicSource'}
WORD_EXACT_TYPES = {'article-journal', 'article-magazine', 'article-newspaper', 'book', 'chapter',
                    'paper-conference', 'report', 'song', 'motion_picture', 'interview', 'patent', 'webpage',
                    'legal_case', 'graphic', 'performance'}
WORD_CONTAINER_OUT = {'JournalArticle': 'JournalName', 'ArticleInAPeriodical': 'PeriodicalTitle',
                      'BookSection': 'BookTitle', 'ConferenceProceedings': 'ConferenceName',
                      'DocumentFromInternetSite': 'InternetSiteTitle', 'SoundRecording': 'AlbumTitle',
                      'Case': 'Reporter', 'Interview': 'BroadcastTitle', 'Misc': 'PublicationTitle',
                      'ElectronicSource': 'PublicationTitle', 'Art': 'PublicationTitle'}
WORD_PUBLISHER_OUT = {'Film': 'ProductionCompany', 'SoundRecording': 'ProductionCompany', 'Interview': 'Broadcaster',
                      'Performance': 'Theater', 'Art': 'Institution'}
WORD_AUTHOR_ROLE = {'Art': 'Artist', 'Interview': 'Interviewee', 'Patent': 'Inventor', 'SoundRecording': 'Performer',
                    'Performance': 'Writer'}
WORD_ROLES_OUT = (('editor', 'Editor'), ('translator', 'Translator'), ('container-author', 'BookAuthor'),
                  ('composer', 'Composer'), ('director', 'Director'), ('performer', 'Performer'),
                  ('producer', 'ProducerName'), ('script-writer', 'Writer'), ('interviewer', 'Interviewer'),
                  ('compiler', 'Compiler'))
# what a left-out CSL variable is called in the report
WORD_VAR_NAMES = {'abstract': 'abstract', 'keyword': 'keywords', 'collection-title': 'series',
                  'collection-number': 'number in a series', 'container-title-short': 'journal abbreviation',
                  'number-of-pages': 'number of pages', 'event-title': 'event', 'event-place': 'event place',
                  'event-date': 'event date', 'original-date': 'original date', 'original-title': 'original title',
                  'archive': 'archive', 'archive_location': 'place in the archive', 'call-number': 'call number',
                  'source': 'library catalogue', 'PMID': 'PMID', 'PMCID': 'PMCID', 'ISSN': 'ISSN', 'section': 'section',
                  'part-number': 'part', 'supplement-number': 'supplement', 'jurisdiction': 'jurisdiction',
                  'authority': 'authority', 'number': 'number', 'genre': 'type of work', 'dimensions': 'size',
                  'scale': 'scale', 'references': 'references', 'status': 'status', 'license': 'rights',
                  'publisher': 'publisher', 'publisher-place': 'place',
                  'container-title': 'title of the journal, book or series',
                  'version': 'version', 'medium': 'medium', 'edition': 'edition', 'issue': 'issue', 'volume': 'volume',
                  'page': 'pages', 'note': 'note', 'title-short': 'short title', 'ISBN': 'ISBN', 'URL': 'URL',
                  'DOI': 'DOI', 'accessed': "访问日期", 'issued': 'date', 'chapter-number': 'chapter number',
                  'number-of-volumes': 'number of volumes', 'title': 'title', 'collection-editor': "丛书编者",
                  'reviewed-author': 'reviewed author', 'reviewed-title': 'reviewed title',
                  'executive-producer': 'executive producer', 'series-creator': 'series creator',
                  'original-author': 'original author', 'original-publisher': 'original publisher',
                  'original-publisher-place': 'original place', 'part-title': 'part title',
                  'submitted': 'date submitted', 'container-author': 'book author', 'editorial-director':
                  'editorial director', 'volume-title': 'volume title', 'archive-place': 'archive place'}
WORD_SILENT_VARS = {'id', 'type', 'citation-key', 'language', 'citation-label', 'year-suffix', 'citation-number',
                    'first-reference-note-number', 'locator', 'label', 'categories', 'custom', 'system_id',
                    '_csl_type'}
# CSL types, as the report names them
WORD_TYPE_NAMES = {'article': 'preprint or generic reference', 'personal_communication': 'letter or e-mail',
                   'legal_case': 'court case', 'legislation': 'law', 'motion_picture': 'film',
                   'post-weblog': 'blog post', 'post': 'forum post', 'entry-dictionary': 'dictionary entry',
                   'entry-encyclopedia': 'encyclopedia entry', 'paper-conference': 'conference paper',
                   'article-newspaper': 'newspaper article', 'article-magazine': 'magazine article',
                   'speech': 'talk', 'song': 'recording', 'graphic': 'picture', 'software': 'software',
                   'broadcast': 'broadcast', 'webpage': 'web page', 'review-book': 'book review'}
WORD_LCID_OTHER = {'zh': 2052, 'zh-hans': 2052, 'zh-cn': 2052, 'chinese': 2052, '中文': 2052, '汉语': 2052, 'zho': 2052,
                   'chi': 2052, 'zh-hant': 1028, 'zh-tw': 1028, 'ja': 1041, 'japanese': 1041, '日本語': 1041,
                   'jpn': 1041, 'ko': 1042, 'korean': 1042, '한국어': 1042, 'kor': 1042, 'english': 1033, 'eng': 1033,
                   '英文': 1033, '英语': 1033, 'german': 1031, 'deutsch': 1031, 'ger': 1031, 'deu': 1031,
                   'french': 1036, 'français': 1036, 'fre': 1036, 'fra': 1036, 'spanish': 3082, 'español': 3082,
                   'spa': 3082, 'es': 3082, 'italian': 1040, 'ita': 1040, 'portuguese': 1046, 'por': 1046,
                   'russian': 1049, 'rus': 1049, 'dutch': 1043, 'nld': 1043, 'dut': 1043}


def word_lcid(lang):
    """A language ("zh-CN", "Chinese", "en", "de-DE") -> Windows language id for Word's source list (0: unknown, so
    Word's default). A bare language is Windows' main locale of it ("en" en-US, "zh" zh-CN, "pt" pt-BR)."""
    t = clean(lang).lower().replace('_', '-')
    if not t:
        return 0
    if t in WORD_LCID_OTHER:
        return WORD_LCID_OTHER[t]
    if not hasattr(word_lcid, 'table'):
        table = {}
        for k, v in sorted(locale.windows_locale.items()):
            if re.fullmatch(r'[a-z]{2,3}_[A-Z]{2}', v):
                table.setdefault(v.lower().replace('_', '-'), k)
                if 0x0400 <= k <= 0x04ff:        # a language's main locale ("en" -> en-US): the sublanguage 1
                    table.setdefault(v.split('_')[0], k)
        word_lcid.table = table
    return word_lcid.table.get(t, 0)


def word_tag(d, taken):
    """Word's kind of source tag, "Kra06": the first author's first letters and the year's last two digits (made
    unique, case ignored, as Word does with a number)."""
    names = csl_names(d, 'author') or csl_names(d, 'editor') or csl_names(d, 'director') or csl_names(d, 'composer')
    base = (names[0].get('family') or names[0].get('literal') or '') if names else ''
    base = ''.join(ch for ch in unicodedata.normalize('NFKD', base or plain(d.get('title')))
                   if ch.isascii() and ch.isalnum())[:3]
    if not base or not base[0].isalpha():
        base = 'Ref' + base
    y = csl_date(d.get('issued'))[0]
    tag = base + ('%02d' % (y % 100) if isinstance(y, int) and y >= 0 else '')
    out, n = tag, 1
    while out.lower() in taken:
        out, n = '%s%d' % (tag, n), n + 1
    taken.add(out.lower())
    return out


def word_person_xml(n):
    if n.get('literal'):
        return '<b:Person><b:Last>%s</b:Last></b:Person>' % xesc(n['literal'])
    last = ' '.join(x for x in (n.get('non-dropping-particle'), n.get('family'), n.get('suffix')) if x)
    giv = ' '.join(x for x in (n.get('given'), n.get('dropping-particle')) if x).split(' ', 1)
    return '<b:Person>%s%s%s</b:Person>' % (
        '<b:Last>%s</b:Last>' % xesc(last) if last else '', '<b:First>%s</b:First>' % xesc(giv[0]) if giv[0] else '',
        '<b:Middle>%s</b:Middle>' % xesc(giv[1]) if len(giv) > 1 and giv[1] else '')


def word_role_xml(role, names):
    if len(names) == 1 and names[0].get('literal'):
        return '<b:%s><b:Corporate>%s</b:Corporate></b:%s>' % (role, xesc(names[0]['literal']), role)
    return '<b:%s><b:NameList>%s</b:NameList></b:%s>' % (role, ''.join(word_person_xml(n) for n in names), role)


def word_source_xml(tag, d, order):
    """One CSL item -> Word's <b:Source> (Word keeps plain text: italics inside a title are lost).
    -> (XML, Word's source type, the CSL variables with no place)."""
    t = d.get('type') or 'document'
    st = WORD_TYPE_OUT.get(t, 'Misc')
    if t == 'article':                       # a preprint: in its server, or on its own
        st = 'JournalArticle' if csl_text(d, 'container-title') else 'ElectronicSource'
    f, used = [], set(WORD_SILENT_VARS)

    def put(el, var, text=None):
        v = clean(text) if text is not None else csl_text(d, var)
        if v:
            f.append((el, v))
            used.add(var)
    put('Title', 'title')
    put('ShortTitle', 'title-short', csl_text(d, 'title-short') or csl_text(d, 'shortTitle'))
    if 'title-short' in used:
        used.add('shortTitle')
    if WORD_CONTAINER_OUT.get(st):
        put(WORD_CONTAINER_OUT[st], 'container-title')
        if st == 'ConferenceProceedings' and not csl_text(d, 'container-title'):
            put('ConferenceName', 'event-title', csl_text(d, 'event-title') or csl_text(d, 'event'))
    for el, var in (('Volume', 'volume'), ('Issue', 'issue'), ('Pages', 'page'), ('Edition', 'edition'),
                    ('NumberVolumes', 'number-of-volumes'), ('ChapterNumber', 'chapter-number'), ('Medium', 'medium'),
                    ('Version', 'version'), ('URL', 'URL'), ('DOI', 'DOI'), ('Comments', 'note')):
        put(el, var)
    if csl_text(d, 'ISBN'):
        put('StandardNumber', 'ISBN')
    elif st in ('JournalArticle', 'ArticleInAPeriodical'):
        put('StandardNumber', 'ISSN')
    place = csl_text(d, 'publisher-place')
    if place:
        put('City', 'publisher-place')
    elif st in ('ConferenceProceedings', 'Performance') and csl_text(d, 'event-place'):
        put('City', 'event-place')
    genre, number = csl_text(d, 'genre'), csl_text(d, 'number')
    if st == 'Report':
        put('Institution' if t == 'thesis' else 'Publisher', 'publisher')
        kind = ' '.join(x for x in (genre or ('Thesis' if t == 'thesis' else ''), number) if x)
        if kind:                             # the reader takes a thesis by its type ("PhD thesis")
            f.append(('ThesisType', kind))
            used.update(('genre', 'number'))
    elif st == 'Case':
        put('Court', 'authority')
        put('CaseNumber', 'number')
    elif st == 'Patent':
        put('PatentNumber', 'number')
        put('CountryRegion', 'jurisdiction', csl_text(d, 'jurisdiction') or csl_text(d, 'authority'))
        if 'jurisdiction' in used and csl_text(d, 'authority') and not csl_text(d, 'jurisdiction'):
            used.add('authority')
        put('Type', 'genre')
    else:
        put(WORD_PUBLISHER_OUT.get(st, 'Publisher'), 'publisher')
        if st == 'SoundRecording':
            put('RecordingNumber', 'number')
        put('Type', 'genre')
    for var, (ey, em, ed) in (('issued', ('Year', 'Month', 'Day')),
                              ('accessed', ('YearAccessed', 'MonthAccessed', 'DayAccessed'))):
        y, m, dd, lit = csl_date(d.get(var))
        if y is not None:
            f.append((ey, str(y)))
            if m:
                f.append((em, MONTHS[m - 1]))
                if dd:
                    f.append((ed, str(dd)))
            used.add(var)
        elif lit:
            f.append((ey, lit))
            used.add(var)
    roles = []
    authors = csl_names(d, 'author')
    if authors:
        role = WORD_AUTHOR_ROLE.get(st, 'Author')
        if st == 'Film' and not csl_names(d, 'director'):
            role = 'Director'                # Word's films have no Author
        roles.append(word_role_xml(role, authors))
        used.add('author')
    for var, role in WORD_ROLES_OUT:
        names = csl_names(d, var)
        if names and not any(r.startswith('<b:%s>' % role) for r in roles):     # a role holds one list
            roles.append(word_role_xml(role, names))
            used.add(var)
    lcid = word_lcid(d.get('language'))
    xml = ('<b:Source><b:Tag>%s</b:Tag><b:SourceType>%s</b:SourceType><b:Guid>{%s}</b:Guid>%s%s%s'
           '<b:RefOrder>%d</b:RefOrder></b:Source>') % (
        xesc(tag), st, str(uuid.uuid4()).upper(), '<b:LCID>%d</b:LCID>' % lcid if lcid else '',
        '<b:Author>%s</b:Author>' % ''.join(roles) if roles else '',
        ''.join('<b:%s>%s</b:%s>' % (el, xesc(v), el) for el, v in f), order)
    left = {'container-title-short' if k == 'journalAbbreviation' else k for k, v in d.items()
            if k not in used and v not in (None, '', [], {}) and not (isinstance(v, str) and not clean(v))}
    return xml, st, sorted(left)


def word_cite_arg(s, quote=False):
    """A switch's argument: in quotes when it has spaces (a straight quote inside would end it)."""
    parts = clean(s).split('"')
    s = ''.join(p + ('\u201c' if i % 2 == 0 else '\u201d') for i, p in enumerate(parts[:-1])) + parts[-1]
    return '"%s"' % s if quote or re.search(r'\s', s) or not s else s


# Word puts a prefix and a suffix right next to the citation ("seeSmith, 2020"), so the space is written with them:
# not after an opening bracket or quote, a dash or a slash, not before closing punctuation, and not beside CJK text.
_WORD_TIGHT = '\u2e80-\u9fff\uf900-\ufaff\uff00-\uffef\u2010-\u2015/\\-'
WORD_PREFIX_TIGHT = re.compile('[%s(\\[{\u201c\u2018\u00ab]$' % _WORD_TIGHT)
WORD_SUFFIX_TIGHT = re.compile('^[%s,.;:!?)\\]}\u201d\u2019\u00bb%%]' % _WORD_TIGHT)


# Word reads at most 10 switches in a field (its limits: "Number of field-specific switches in a field"), and \m is
# one: in Word, a citation of more shows only the first ones. So it is written as several, side by side.
WORD_FIELD_SWITCHES = 10


def word_source_switches(it):
    """The switches (with their arguments) that follow one source's tag in a CITATION field: [(switch, argument)]."""
    out = []
    loc, lab = clean(it.locator), (it.label or 'page').lower()
    suffix = clean(it.suffix)
    if loc:
        vp = re.match(r'^(.+?),\s*pp?\.\s*(.+)$', loc) if lab == 'volume' else None
        if lab == 'page':
            out.append(('\\p', word_cite_arg(loc)))
        elif vp:                             # "vol. 3, p. 25", as read from Word's \v 3 \p 25
            out += [('\\v', word_cite_arg(vp.group(1))), ('\\p', word_cite_arg(vp.group(2)))]
        elif lab == 'volume':
            out.append(('\\v', word_cite_arg(loc)))
        else:                                # Word knows only pages and volumes: the rest as text after it
            ab = LABEL_ABBR.get(lab, lab)
            suffix = ' '.join(x for x in ((ab + ' ' if ab else '') + loc, suffix) if x)
    if clean(it.prefix):
        prefix = word_cite_arg(it.prefix, quote=True)
        out.append(('\\f', prefix if WORD_PREFIX_TIGHT.search(clean(it.prefix)) else prefix[:-1] + ' "'))
    if suffix:
        suffix = word_cite_arg(suffix, quote=True)
        out.append(('\\s', suffix if WORD_SUFFIX_TIGHT.match(suffix[1:]) else '" ' + suffix[1:]))
    # Without the author Word shows the title in its place, so the title is left out too: "(2018)"
    no_title = it.suppress_title or (it.suppress_author and not it.exclude_year)
    for flag, sw in ((it.suppress_author, '\\n'), (it.exclude_year, '\\y'), (no_title, '\\t')):
        if flag:
            out.append((sw, ''))
    return out


def word_citation_instrs(parts):
    """[(tag, Item)] -> the CITATION field codes for one citation: CITATION Kra06 \\p 25 \\m Lee19 \\n (switches after
    each source apply to it). Usually one; more when the sources need more switches than Word reads in a field."""
    groups, cur, used = [], [], 0
    for tag, it in parts:
        sw = word_source_switches(it)
        cost = len(sw) + (1 if cur else 0)            # its own switches, and \m unless it comes first
        if cur and used + cost > WORD_FIELD_SWITCHES:
            groups.append(cur)
            cur, used, cost = [], 0, len(sw)
        cur.append((tag, sw))
        used += cost
    if cur:
        groups.append(cur)
    out = []
    for g in groups:
        words = ['CITATION']
        for i, (tag, sw) in enumerate(g):
            words += (['\\m'] if i else []) + [tag] + [x for pair in sw for x in pair if x]
        out.append(' '.join(words))
    return out


def word_cite_xml(instr, sdt_id, runs):
    return ('<w:sdt><w:sdtPr><w:id w:val="%d"/><w:citation/></w:sdtPr><w:sdtContent>'
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> %s </w:instrText>'
            '</w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>%s<w:r><w:fldChar w:fldCharType="end"/></w:r>'
            '</w:sdtContent></w:sdt>') % (sdt_id, xesc(instr), runs)


def word_bib_xml(paras, outer_id, inner_id):
    """Word's bibliography: its building block (a content control) around the one with the BIBLIOGRAPHY field, whose
    result is the old bibliography's paragraphs until Word writes it anew."""
    begin = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> BIBLIOGRAPHY '
             '</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>')
    end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    m = _P_OPEN.match(paras)
    if not m:
        paras = '<w:p></w:p>'
        m = _P_OPEN.match(paras)
    body = paras[:m.end()] + begin + paras[m.end():]
    i = body.rfind('</w:p>')
    body = body[:i] + end + body[i:]
    return ('<w:sdt><w:sdtPr><w:id w:val="%d"/><w:docPartObj><w:docPartGallery w:val="Bibliographies"/>'
            '<w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent><w:sdt><w:sdtPr><w:id w:val="%d"/>'
            '<w:bibliography/></w:sdtPr><w:sdtContent>%s</w:sdtContent></w:sdt></w:sdtContent></w:sdt>') % (
        outer_id, inner_id, body)


def word_sources_part(doc):
    """(part name, its text without the XML declaration) of the document's source list, or (None, None)."""
    for n in doc.names:
        if re.match(r'customXml/item\d*\.xml$', n):
            text = xml_text_from_bytes(doc.zip.read(n))
            if re.search(r'<(?:\w+:)?Sources\b', text[:3000]) and any(ns in text[:3000] for ns in B_NAMESPACES):
                return n, text
    return None, None


def word_sources_parts(doc, sources_xml, new_parts):
    """The package parts that hold the new sources: added to the document's source list, or a new one (with its
    properties part, its relationships and content type)."""
    out = {}
    name, text = word_sources_part(doc)
    if name:
        m = re.search(r'<(\w+:)?Sources\b[^>]*?(/?)>', text)
        pfx = m.group(1) or ''
        body = sources_xml.replace('<b:', '<' + pfx).replace('</b:', '</' + pfx)
        if m.group(2):                       # an empty list: <b:Sources .../>
            text = text[:m.start()] + text[m.start():m.end() - 2].rstrip() + '></%sSources>' % pfx + text[m.end():]
        i = text.rfind('</%sSources>' % pfx)
        if i < 0:
            raise Stop("文档的源列表（%s）形式不寻常；未写出任何文件。" % name)
        out[name] = text[:i] + body + text[i:]
        return out
    n = 1
    while 'customXml/item%d.xml' % n in doc.names or 'customXml/itemProps%d.xml' % n in doc.names:
        n += 1
    item, props = 'customXml/item%d.xml' % n, 'customXml/itemProps%d.xml' % n
    b = B_NAMESPACES[0]
    out[item] = ('<b:Sources SelectedStyle="%s" StyleName="%s" Version="%s" xmlns:b="%s" xmlns="%s">%s</b:Sources>'
                 % (xattr(WORD_STYLE[0]), WORD_STYLE[1], WORD_STYLE[2], b, b, sources_xml))
    out[props] = ('<?xml version="1.0" encoding="UTF-8" standalone="no"?><ds:datastoreItem ds:itemID="{%s}" '
                  'xmlns:ds="%s"><ds:schemaRefs><ds:schemaRef ds:uri="%s"/></ds:schemaRefs></ds:datastoreItem>'
                  % (str(uuid.uuid4()).upper(), DS_NS, b))
    out[rels_name(item)] = add_relationship('', CUSTOMXML_PROPS_REL, 'itemProps%d.xml' % n)[0]
    drels = rels_name(doc.main)
    rels = new_parts.get(drels) or (doc.read(drels) if drels in doc.names else '')
    out[drels] = add_relationship(rels, CUSTOMXML_REL, '../' + item)[0]
    types = new_parts.get('[Content_Types].xml') or doc.read('[Content_Types].xml')
    out['[Content_Types].xml'] = add_override(types, props, CUSTOMXML_PROPS_CT)
    return out


# ============================================================================ compare

def para_texts(xml):
    """Visible text of each paragraph (or paragraph piece) in a stretch of document XML."""
    out = []
    for piece in re.split(r'</w:p>', xml):
        piece = re.sub(r'<w:tab\b[^>]*/>', '<w:t>\t</w:t>', piece)
        piece = re.sub(r'<w:(?:br|cr)\b[^>]*/>', '<w:t> </w:t>', piece)
        piece = re.sub(r'<w:instrText\b.*?</w:instrText>', '', piece, flags=re.S)
        t = clean(visible_text(piece).replace('\t', ' '))
        if t:
            out.append(t)
    return out


def doc_bibliography(doc, reader):
    """The entries of the document's bibliography: from its citation-manager field, or else from paragraphs
    in Word's Bibliography / EndNote Bibliography styles."""
    entries = []
    for b in reader.bibs:
        x = doc.read(b.part)
        if b.field is not None:
            f = b.field
            entries += para_texts(x[f.sep_end if f.sep_end else f.begin_end:f.end] if not f.simple
                                  else x[f.begin_end:f.end])
        elif b.sdt is not None:
            entries += para_texts(x[b.sdt[3]:b.sdt[4]])
    if not entries:
        x = doc.read(doc.main)
        for m in re.finditer(r'<w:p\b[^>]*>(?:(?!</w:p>).)*?<w:pStyle w:val="(?:Bibliography|EndNoteBibliography)"'
                             r'(?:(?!</w:p>).)*</w:p>', x, re.S):
            entries += para_texts(m.group(0))
    return entries


def doc_citations(doc, reader):
    out = []
    for c in reader.cites:
        x = doc.read(c.part)
        if c.field is not None:
            out.append(clean(visible_text(result_runs(x, c.field))))
        elif c.sdt is not None:
            out.append(clean(visible_text(x[c.sdt[3]:c.sdt[4]])))
    return out


_NUMBERING = re.compile(r'^\s*(?:\[\d+\]|\(\d+\)|\d+\.(?!\d)|\d+\)|\d+(?=\s))\s*')
_QUOTES = dict.fromkeys(map(ord, '\u201c\u201d\u201e\u00ab\u00bb'), '"')
_QUOTES.update(dict.fromkeys(map(ord, '\u2018\u2019\u201a'), "'"))


def norm_entry(t):
    t = _NUMBERING.sub('', t.replace('\u00a0', ' ').translate(_DASHES).translate(_QUOTES))
    t = re.sub(r'https?://(?:dx\.)?doi\.org/', 'doi:', t, flags=re.I)
    t = re.sub(r'\bdoi:\s*', 'doi:', t, flags=re.I)
    return clean(t)


def entry_words(t):
    return re.findall(r'\w+', fold(norm_entry(t)))


def similarity(a, b):
    wa, wb = entry_words(a), entry_words(b)
    if not wa and not wb:
        return 1.0
    ca, cb = {}, {}
    for w in wa:
        ca[w] = ca.get(w, 0) + 1
    for w in wb:
        cb[w] = cb.get(w, 0) + 1
    common = sum(min(n, cb.get(w, 0)) for w, n in ca.items())
    return 2.0 * common / (len(wa) + len(wb))


def word_diff(a, b):
    """Words only in a, words only in b (as multisets, case and punctuation ignored)."""
    wa, wb = entry_words(a), entry_words(b)
    ra, rb = list(wa), list(wb)
    for w in wa:
        if w in rb:
            rb.remove(w)
            ra.remove(w)
    return ra, rb


def pair_entries(A, B):
    """[(i, j)] pairs of matching entries; unmatched ones have None."""
    if len(A) == len(B) and all(similarity(a, b) >= 0.5 for a, b in zip(A, B)):
        return [(i, i) for i in range(len(A))]
    cands = sorted(((similarity(a, b), i, j) for i, a in enumerate(A) for j, b in enumerate(B)), reverse=True)
    used_a, used_b, pairs = set(), set(), []
    for sc, i, j in cands:
        if sc < 0.5:
            break
        if i not in used_a and j not in used_b:
            used_a.add(i)
            used_b.add(j)
            pairs.append((i, j))
    pairs += [(i, None) for i in range(len(A)) if i not in used_a]
    pairs += [(None, j) for j in range(len(B)) if j not in used_b]
    return sorted(pairs, key=lambda p: (p[0] if p[0] is not None else 10 ** 6 + p[1]))



WORD_LIMITS = ("Word 在文档中保存每篇文献的副本（引用 > 管理源）：它不链接 Zotero、EndNote 或 Mendeley，所以在那里的更正不会同步过来。")


def cmd_to_word(args):
    doc = Docx(args.document)
    reader = Reader(doc)
    describe_reader(reader, doc)
    st = zotero_doc_state(doc)
    sources = MODE_SOURCES['to-word']
    if st['transfer']:
        raise Stop("文档是 Zotero 的转移格式。请在 Word 中打开它，点 Zotero > Refresh，保存后再运行。")
    stop_on_reader_problems(reader, sources, 'word')
    cites, works = collect_items(reader, sources)
    if not cites:
        if st['bookmarks']:
            raise Stop("Zotero 引文存成了书签。在 Word 中点 Zotero > Document Preferences，取消勾选“引注存储为书签”，保存后再运行。")
        if any(c.source == 'word' for c in reader.cites):
            raise Stop("这些引文已经是 Word 自带引文：没有可转换的。")
        no_citations_stop(doc, reader, "Zotero、EndNote、Mendeley 或 Citavi 引文", 'word')
    check_work_data(works)
    groups = group_works(works)
    keep_hidden = not getattr(args, 'no_uncited', False)
    shown = {id(it.work.group) for c in cites for it in c.items if not it.hidden}
    hidden_only = [g for g in groups if id(g) not in shown]
    for i, g in enumerate(groups, 1):
        g.n = i
    log("  引用了 %s" % plural(len(groups) - len(hidden_only), 'different reference'))
    if hidden_only:
        log("  %s只在参考文献表中显示%s" % (plural(len(hidden_only), 'reference'),
                                                 '' if keep_hidden else "（不带：--no-uncited）"))
    dw = data_warnings(groups)
    if dw:
        log("文献数据中可能的错误（来自文献管理软件；请在那里更正，在 Word 中更新引文，然后再运行）：")
        for x in dw:
            log('   ' + x)
    notes = []
    x = invisible_exclusions(cites)
    if x:
        notes.append(x)
    for c in cites:
        if c.props.get('dontUpdate'):
            notes.append("第 %d 条引文被手动修改过（“%s”）；Word 更新引文时会重写它，如果仍需要这处修改，请重做。" % (c.n, short(plain(c.props.get('plainCitation',
                                                                                               '')), 50)))
    for b in reader.bibs:
        d = (b.data or {}) if b.source in sources else {}
        n = {k: len(d.get(k) or []) for k in ('uncited', 'custom', 'omitted')}
        if n['uncited']:
            notes.append("Zotero 参考文献表中有 %s%.0s在正文中未被引用；文档只存了它们%.0s的 Zotero 地址，没有它们%.0s的数据，所以它们%.0s不在 Word 的源列表中（请在 Word 中加上%.0s：引用 > 管理源）。" % (
                             plural(n['uncited'], 'entry', 'entries'), 'is' if n['uncited'] == 1 else 'are',
                             'its' if n['uncited'] == 1 else 'their', 'its' if n['uncited'] == 1 else 'their',
                             'it is' if n['uncited'] == 1 else 'they are', 'it' if n['uncited'] == 1 else 'them'))
        if n['custom']:
            notes.append("Zotero 参考文献表中有 %s%.0s被手动修改过；Word 会重写参考文献表。"
                         % (plural(n['custom'], 'entry', 'entries'), 'was' if n['custom'] == 1 else 'were'))
        if n['omitted']:
            notes.append("从 Zotero 参考文献表中手动去掉的 %s会回到 Word 的参考文献表中%.0s。"
                         % (plural(n['omitted'], 'entry', 'entries'), 'comes' if n['omitted'] == 1 else 'come'))
    if hidden_only and keep_hidden:
        notes.append("%s只在参考文献表中显示（%s），它们进入 Word 的源列表但没有引文%.0s：Word 的参考文献表会列出该列表中的每个源。" % (
                         plural(len(hidden_only), 'reference shown', 'references shown'),
                         '; '.join(g.label() for g in hidden_only[:3]) + ('; ...' if len(hidden_only) > 3 else ''),
                         'goes' if len(hidden_only) == 1 else 'go'))
    if any(c.source == 'word' for c in reader.cites):
        notes.append("文档中原有的 Word 引文保持不变。")
    # references already in the document's source list keep their source (and tag)
    existing = read_word_sources(doc)
    taken = {t.lower() for t in existing}
    index = Index([Ref.from_csl(d, obj=tag) for tag, d in existing.items()]) if existing else None
    order = {}
    for c in cites:
        for it in c.items:
            order.setdefault(id(it.work.group), len(order) + 1)
    sources_xml, types, left, italics, reused = [], {}, {}, 0, 0
    for g in sorted(groups, key=lambda g: order.get(id(g), 1 << 30)):
        g.wtag = None
        if index is not None:
            cands, _ = index.find(g)
            best, _ = pick(cands) if cands else (None, None)
            if best is not None:
                g.wtag = best.obj
                reused += 1
                continue
        if g in hidden_only and not keep_hidden:
            continue
        g.wtag = word_tag(g.csl, taken)
        xml, wtype, gone = word_source_xml(g.wtag, g.csl, order.get(id(g), len(order) + 1))
        sources_xml.append(xml)
        t = g.csl.get('type') or 'document'
        if t not in WORD_EXACT_TYPES:
            types.setdefault((t, wtype), []).append(g)
        for k in gone:
            left.setdefault(k, []).append(g)
        title = g.csl.get('title')
        if isinstance(title, str) and RICH_TAG.search(title):
            italics += 1
    if reused:
        notes.append("%s已在文档的源列表中；相应的引文使用它们%.0s%.0s。" % (
            plural(reused, 'reference is', 'references are'), 'its' if reused == 1 else 'their',
            'it' if reused == 1 else 'them'))
    if types:
        names = {'JournalArticle': '期刊文章', 'ArticleInAPeriodical': '期刊中的文章（Article in a Periodical）',
                 'BookSection': '书籍部分', 'ConferenceProceedings': '会议记录（Conference Proceedings）',
                 'DocumentFromInternetSite': '网站上的文档（Document From Internet Site）',
                 'ElectronicSource': '电子源（Electronic Source）', 'SoundRecording': '录音', 'Misc': '杂项',
                 'Book': '书籍', 'Report': '报告', 'InternetSite': '网站', 'Film': '电影（Film）', 'Patent': '专利',
                 'Case': '案例（Case）', 'Art': '艺术（Art）', 'Performance': '表演（Performance）',
                 'Interview': '采访（Interview）'}
        notes.append("Word 没有这些文献自己的源类型，所以用最接近的：%s。" % '；'.join(
            '%s（%s 篇）作为“%s”%s' % (WORD_TYPE_NAMES.get(t, t.replace('_', ' ').replace('-', ' ')), len(gs),
                                   names.get(w, w),
                                   "，其类型（“PhD thesis”）表明它是学位论文"
                                   if t == 'thesis' else '')
            for (t, w), gs in sorted(types.items(), key=lambda kv: (-len(kv[1]), kv[0]))))
    if left:
        notes.append("Word 的源列表中没有这些内容的位置，所以不带：%s。" % '；'.join(
            '%s（%s）' % (WORD_VAR_NAMES.get(k, k), plural(len(gs), 'reference'))
            for k, gs in sorted(left.items(), key=lambda kv: (-len(kv[1]), kv[0]))))
    if italics:
        notes.append("Word 把标题保存为纯文本，所以 %s中的斜体会丢失；整个标题是否斜体由 Word 的样式决定。" % plural(italics, 'title'))
    notes.append(WORD_LIMITS)
    for n in notes:
        log("  注：" + n)
    for w in doc_warnings(doc, reader, 'word'):
        log("  注：" + w)

    taken_ids = set()
    for part, _ in doc.story_parts():
        taken_ids.update(int(v) for v in re.findall(r'<w:id w:val="(-?\d+)"', doc.read(part)))
    rnd = random.Random()

    def new_sdt_id():
        while True:
            v = rnd.randint(-2 ** 31, 2 ** 31 - 1)
            if v not in taken_ids and v:
                taken_ids.add(v)
                return v

    in_full = {id(it.work.group) for c in cites for it in c.items if not it.author_only and not it.hidden}
    edits, spans, cite_notes, written = {}, {}, [], 0
    for c in cites:
        x = doc.read(c.part)
        what = "第 %d 条引文" % c.n
        if c.part not in spans:
            spans[c.part] = tracked_spans(x)
        if c.field is not None:
            a, b, pre, post = run_bounds(x, c.field, what)
            shown_runs, ca, cb = result_runs(x, c.field), a, b
        else:
            a, b, pre, post, shown_runs, ca, cb = sdt_cite_bounds(x, c.sdt, what)
        check_span(x, ca, cb, what)
        check_tracked(x, spans[c.part], a, b, what)
        markers = kept_markers(x, a, b)
        shown_runs = re.sub(r'<w:hyperlink\b[^>]*>|</w:hyperlink>', '', shown_runs)
        shown_runs = strip_field_codes(COMMENT_RUN.sub('', KEEP_MARKERS.sub('', shown_runs)))
        vis = [it for it in c.items if not it.hidden and it.work.group.wtag]
        if not vis:                          # every reference only in the bibliography
            edits.setdefault(c.part, []).append((a, b, pre + markers + post))
            continue
        if all(it.author_only for it in vis) and all(id(it.work.group) in in_full for it in vis):
            # "Smith" before "(2020)": Word has no author-only citation, so the name stays as text
            edits.setdefault(c.part, []).append((a, b, pre + shown_runs + markers + post))
            cite_notes.append("第 %d 条引文只显示作者（“%s”）；Word 没有这种引文，所以它保留为纯文本。" % (c.n, short(clean(visible_text(shown_runs)), 40)))
            continue
        for it in vis:
            if it.author_only:
                cite_notes.append("第 %d 条引文只显示 %s 的作者；Word 没有这种引文，所以它是普通引文。" % (c.n, it.work.group.label()))
        rpr = citation_rpr(shown_runs)
        text = clean(visible_text(shown_runs))
        if not text:
            text = rough_citation(vis)
            cite_notes.append("第 %d 条引文原来没有文字；在 Word 更新之前，它显示“%s”。"
                              % (c.n, short(text, 50)))
        lead = ''
        if len(vis) == 1 and vis[0].author_year and not vis[0].suppress_author:
            # EndNote's "Smith (2020)": the name as text, and a citation without the author
            mm = re.match(r'^(.*?\S)\s*([(\[].*)$', text, re.S)
            if mm:
                lead = '<w:r>%s<w:t xml:space="preserve">%s </w:t></w:r>' % (rpr, xesc(mm.group(1)))
                text = mm.group(2)
                vis[0].suppress_author = True
                cite_notes.append("第 %d 条引文（“Author (Year)”形式）：姓名现在是普通文字，后面跟一条不显示作者的引文。" % c.n)
        instrs = word_citation_instrs([(it.work.group.wtag, it) for it in vis])
        run = '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (rpr, xesc(text))
        space = '<w:r>%s<w:t xml:space="preserve"> </w:t></w:r>' % rpr
        # more sources than one Word citation holds: several side by side; the first keeps the old text until
        # Word updates them all
        cites_xml = space.join(word_cite_xml(instr, new_sdt_id(), run if i == 0 else '')
                               for i, instr in enumerate(instrs))
        if len(instrs) > 1:
            cite_notes.append("第 %d 条引文有 %d 篇文献，多于一个 Word 引文能容纳的数量（Word 的一个域只读 10 个开关，第一篇之后的每篇文献都要占一个）：它现在是 %d 个相邻的 Word 引文，Word 依次排成“(...) (...)”。"
                              % (c.n, len(vis), len(instrs)))
        edits.setdefault(c.part, []).append((a, b, pre + lead + cites_xml + markers + post))
        written += len(instrs)
    for n in cite_notes:
        log("  注：" + n)
    has_word_bib = any(b.source == 'word' for b in reader.bibs)
    first = True
    for b in reader.bibs:
        if b.source not in sources:
            continue
        x = doc.read(b.part)
        if first and not has_word_bib:
            ids = (new_sdt_id(), new_sdt_id())
            edits.setdefault(b.part, []).append(mendeley_bib_edit(x, b, "参考文献表", ids[0],
                                                                  wrap=lambda body: word_bib_xml(body, *ids)))
            first = False
        else:
            edits.setdefault(b.part, []).append(mendeley_bib_edit(x, b, 'A bibliography', None))
            log("  注：文档%s；旧的 %s 参考文献表保留为纯文本。请在 Word 中删除它。" % (
                "已有一个 Word 参考文献表，它也会列出新的源" if has_word_bib else
                "有不止一个参考文献表", MANAGER_NAME.get(b.source, 'Word')))
    if first and not has_word_bib:
        log("  注：文档没有参考文献表：请在 Word 中需要的位置插入一个（引用 > 书目）。")
    new_parts = {}
    for part, ed in edits.items():
        new = unwrap_emptied_sdts(apply_edits(doc.read(part), ed))
        well_formed(new, part)
        new_parts[part] = new
    left_fields = 0
    for part, _ in doc.story_parts():
        x = new_parts.get(part) or doc.read(part)
        fs, _, _ = scan_fields(x)
        left_fields += sum(1 for f in fs if classify(f.instr) in ('zotero', 'zotero-bibl', 'mendeley', 'mendeley-bibl',
                                                                 'endnote', 'endnote-bibl', 'citavi',
                                                                 'citavi-bibl'))
        left_fields += sum(1 for s in scan_sdts(x) if s[2].upper().startswith('MENDELEY_')) if 'MENDELEY_' in x else 0
    if left_fields:
        raise Stop("转换后的文档中留下了 %s；未写出任何文件。请报告此问题。"
                   % plural(left_fields, 'old citation field'))
    if sources_xml:
        new_parts.update(word_sources_parts(doc, ''.join(sources_xml), new_parts))
    for part in new_parts:
        if part.endswith('.xml') or part.endswith('.rels'):
            well_formed(new_parts[part], part)
    if args.check:
        log("只检查（--check）：未写出任何文件。")
        return 0
    out = free_name(out_name(args, '_Word'))
    doc.write(out, new_parts)
    # read the new file back: every converted citation must be a Word citation whose sources are in its list
    try:
        back = Reader(Docx(out))
        n_word = sum(1 for c in back.cites if c.source == 'word')
        bad = [m for src, m in back.problems if src == 'word']
    except Stop as e:
        n_word, bad = -1, [str(e)]
    want = written + sum(1 for c in reader.cites if c.source == 'word')
    if n_word != want or bad:
        try:
            os.remove(out)
        except OSError:
            pass
        raise Stop("转换后的文档读回时出错（Word 引文 %d / %d%s）；未写出任何文件。请报告此问题。" % (max(n_word, 0), want, '; ' + bad[0] if bad else ''))
    log("已写出：%s（%s；源列表中有 %s）" % (
        out, plural(written, 'Word citation'), plural(len(sources_xml), 'new source')))
    log("下一步：在 Word 中打开 %s。引用 > 样式：选择样式；Word 随即排版其中的每条引文和参考文献表（如果已选中该样式，按 Ctrl+A 再按 F9 更新）。这些文献在 引用 > 管理源（当前列表）中；把它们复制到那里的主列表，在其他文档中也能引用。" % os.path.basename(out))
    write_report(base_out(args, '_Word_report', '.txt'), args)
    return 0

def cmd_compare(args):
    docs = [Docx(p) for p in (args.document, args.other)]
    readers = [Reader(d) for d in docs]
    names = [os.path.basename(d.path) for d in docs]
    if names[0] == names[1]:
        names = [args.document, args.other]
    A, B = (doc_bibliography(d, r) for d, r in zip(docs, readers))
    lines = []
    say = lambda t='': lines.append(t)
    say("比较：A = %s" % names[0])
    say("      B = %s" % names[1])
    if not A or not B:
        say("%s 中没有找到参考文献表。请让文献管理软件更新引文和参考文献表，保存后再比较。" % ' 或 '.join(n for n, e in zip(names, (A, B)) if not e))
    else:
        pairs = pair_entries(A, B)
        say("参考文献表：A 有 %s，B 有 %s。" % (plural(len(A), 'entry', 'entries'), plural(len(B), 'entry', 'entries')))
        moved = [(i, j) for i, j in pairs if i is not None and j is not None and i != j]
        only_a = [i for i, j in pairs if j is None]
        only_b = [j for i, j in pairs if i is None]
        same = punct = order = words = 0
        details = []
        for i, j in pairs:
            if i is None or j is None:
                continue
            a, b = A[i], B[j]
            if norm_entry(a) == norm_entry(b):
                same += 1
            elif entry_words(a) == entry_words(b):
                punct += 1
            elif sorted(entry_words(a)) == sorted(entry_words(b)):
                order += 1
            else:
                words += 1
                ra, rb = word_diff(a, b)
                details.append((i, j, ra, rb))
        say("  %d 条完全相同；%d 条只有大小写、标点或空格不同；%d 条字词相同但顺序不同；%d 条字词不同。" % (same, punct, order, words))
        if moved:
            say("  顺序：%s在 B 中的位置不同（第一处：A %d = B %d）。"
                % (plural(len(moved), 'entry is', 'entries are'), moved[0][0] + 1, moved[0][1] + 1))
        else:
            say("  顺序：相同。")
        for i in only_a:
            say("  只在 A 中：%d. %s" % (i + 1, short(norm_entry(A[i]), 160)))
        for j in only_b:
            say("  只在 B 中：%d. %s" % (j + 1, short(norm_entry(B[j]), 160)))
        if details:
            say("字词不同（样式差异也会显示在这里，如“et al.”或写成链接的 DOI）：")
            for i, j, ra, rb in details:
                say("  A %d / B %d：%s" % (i + 1, j + 1, short(norm_entry(A[i]), 110)))
                say("      只在 A 中：%s" % (' '.join(ra) or '-'))
                say("      只在 B 中：%s" % (' '.join(rb) or '-'))
    CA, CB = (doc_citations(d, r) for d, r in zip(docs, readers))
    say("正文中的引文：A 有 %d 条，B 有 %d 条。" % (len(CA), len(CB)))
    if CA and CB:
        nc = lambda t: re.sub(r'\s+', '', t.translate(_DASHES)).lower()
        diff = [(k, a, b) for k, (a, b) in enumerate(zip(CA, CB), 1) if nc(a) != nc(b)]
        if not diff and len(CA) == len(CB):
            say("  它们完全相同。")
        for k, a, b in diff[:40]:
            say("  %d：A“%s”  B“%s”" % (k, short(a, 60), short(b, 60)))
        if len(diff) > 40:
            say("  …… 还有 %d 条" % (len(diff) - 40))
    for t in lines[:60] if not args.all else lines:
        log(t)
    if len(lines) > 60 and not args.all:
        log("  ……（报告中还有 %d 行；或用 --all 运行）" % (len(lines) - 60))
    path = os.path.splitext(args.document)[0] + '_compare.txt'
    try:
        with open(path, 'w', encoding='utf-8') as f:
            f.write('%s %s compare\n%s\n' % (NAME, VERSION, '\n'.join(lines)))
        log("报告已保存：%s" % path)
    except OSError as e:
        log("  （无法保存报告：%s）" % (e.strerror or e))
    return 0


# ============================================================================ window

GUI_MODES = (
    ('to-endnote', "转成 EndNote  -  来自 Zotero、Mendeley、Citavi（试验性）或 Word 自带引文"),
    ('to-zotero', "转成 Zotero  -  来自 EndNote、Mendeley、Citavi（试验性）或 Word 自带引文"),
    ('to-mendeley', "转成 Mendeley  -  来自 Zotero、EndNote、Mendeley Desktop、Citavi（试验性）或 Word 自带引文"),
    ('to-word', "转成 Word 自带引文  -  来自 Zotero、EndNote、Mendeley 或 Citavi（试验性）"),
    ('compare', "比较两个 Word 文件的参考文献表"),
    ('inspect', "逐篇列出 Word 文件中的文献"),
)
GUI_MODE_TIPS = {
    'to-endnote': "写出 EndNote 的临时引文 {Smith, 2020 #12}（EndNote 可按任何样式排版），第一次运行时还写出一个导入 EndNote 的文件。可读取 Zotero、Mendeley（Desktop 和 Cite）、Citavi 和 Word 自带引文（在 Word 中用“引用 > 插入引文”插入的）。",
    'to-zotero': "写出 Zotero 引文，链接到 Zotero 库中已有的条目，并写出一个导入其余文献的文件。可读取 EndNote（已由 EndNote 排版）、Mendeley、Citavi 和 Word 自带引文。",
    'to-mendeley': "写出供 Mendeley Cite（Word 中的“引用 > Mendeley Cite”）使用的引文，以及一个导入 Mendeley Reference Manager 的文件。可读取 Zotero、EndNote、Mendeley Desktop、Citavi 和 Word 自带引文。",
    'to-word': "写出 Word 自带引文（引用 > 插入引文），并把文献放进文档的源列表（引用 > 管理源），由 Word 自己排版：之后不再需要文献管理软件。\n限制：Word 只有 17 种源类型，所以法规、数据集、软件、信件等会变成“杂项”或“电子源（Electronic Source）”；源列表中没有摘要、关键词、丛书和期刊缩写的位置；标题在那里是纯文本（标题中没有斜体）；Word 自带十来种样式（APA 第 6 版、Chicago、GB7714-2005、IEEE、MLA 第 7 版……）；文献是文档中的副本，不再链接 Zotero、EndNote 或 Mendeley。运行时会列出每篇文献丢失的内容。",
    'compare': "逐条比较两个 Word 文件的参考文献表和引文：例如原文件和转换后的文件。",
    'inspect': "逐篇列出 Word 文件中的引文和文献。不做任何修改。"}
GUI_TIPS = {
    'link': "每条引文都链接到 Mendeley 库中的文献，就像用 Mendeley Cite 插入的一样：显示 Mendeley 的数据，More > Refresh References 会带入以后的更正。\n限制：Mendeley 存不下的内容会从引文中消失。Mendeley 没有 Dataset 或 Software 类型（作为 Generic，Nature 类样式会印成预印本），它的导入会丢掉访问日期和其他一些字段；标题中的斜体只能存成 <i>...</i> 标签（见下面的选项）。运行时会逐篇列出 Mendeley 的数据会改变什么。\n需要含 Mendeley Cite 引文的 Word 文件（上面）；在其中找不到的文献不链接。",
    'keep': "引文保留本文档的文献数据（类型、访问日期、斜体……）。Mendeley Cite 据此排版，仍可以换样式。\n限制：Refresh References 不会更新它们；如果从库中再次引用其中某篇文献，Mendeley Cite 会把它当作另一篇，在参考文献表中列两次。",
    'italics': "Mendeley 只能把标题中的斜体存成标题里的 <i>...</i>。Mendeley Cite 在 Word 中排成斜体，但 Mendeley 自己的列表会显示这些标签。\n取消勾选则导入纯文本标题：Mendeley 中列表整洁，但这些标题在 Word 中没有斜体。",
    'mexp': "可选。Mendeley 库的导出文件（Mendeley Reference Manager：File > Export All > EndNote XML，或 RIS）。有了它，导入文件只含库中没有的文献，不会重复。",
    'record_only': "写 {#12} 而不是 {Smith, 2020 #12}。在著者-出版年样式中 EndNote 会在正文里什么也不显示，所以只在编号样式中使用。",
    'place_bib': "在原参考文献表处留一个空的 EndNote 参考文献表域，EndNote 就会把参考文献表放在那里，而不是文档末尾。",
    'strict': "只要有文献在文档和库之间不一致，就不写转换后的文件；运行时仍会列出差异。",
    'check': "读取文档并报告会做什么，但不写任何文件。",
    'uncited': "Word 的参考文献表列出文档源列表（引用 > 管理源）中的每个源，无论是否被引用。勾选时，未引用的也一并带过去：到 EndNote 只在参考文献表中显示；到 Zotero，一旦 Zotero 库有它们，就作为参考文献表的未引用条目（其余的在导入文件中）；到 Mendeley 写进导入文件，但 Mendeley Cite 不能列出未被引用的文献。\n不勾选则不带。",
    'join': "相邻、之间只有空格的 Word 自带引文，如“(Smith, 2020) (Lee, 2019)”。勾选时合成一条含多个文献的引文“(Smith, 2020; Lee, 2019)”，与其他文献管理软件保存这种引文的方式一致；“转成 Word 自带引文”会拆开一个 Word 引文容纳不下的引文，这里会把它重新合成一条。不勾选则保持分开。",
    'uncited_word': "文档中只在参考文献表中显示的文献（EndNote 的“Show Only in Bibliography”、Citavi 的“bibliography only”）。勾选时放进 Word 的源列表但不生成引文，Word 的参考文献表会列出它们。不勾选则不带。"}
GUI_SECOND = {'to-endnote': ("EndNote 导出文件 (.xml) - 第一次留空", 'EndNote XML', '*.xml',
                             "第一次运行会写出一个导入 EndNote 的文件。在 EndNote 中导入它，把 EndNote 库导出为 XML（File > Export），在这里选这个文件，再运行。"),
              'to-zotero': ("Zotero 导出文件 (CSL JSON) - 可选", 'CSL JSON', '*.json',
                            "通常留空：引文会通过 Zotero 的数据库链接到 Zotero 库中已有的条目。只有数据库用不了时，才需要 Zotero 库的 CSL JSON 导出文件。"),
              'to-mendeley': ("含 Mendeley Cite 引文的 Word 文件 - 可选", 'Word', '*.docx *.docm',
                              "要把引文链接到 Mendeley 库中的文献，请提供一个用 Mendeley Cite 插入过它们的 Word 文件。要只导入库中缺少的文献，请在“选项”中提供库的导出文件（Mendeley：File > Export All > EndNote XML）。"),
              'to-word': None,
              'compare': ("第二个 Word 文件", 'Word', '*.docx *.docm', ''),
              'inspect': None}
GUI_COLOURS = {'ok': '#1a7f37', 'note': '#9a6700', 'stop': '#cf222e', 'wait': '#57606a'}


def gui(initial=None):
    """A window: choose the files and options, click Run. False if there is no window system or tkinter.
    initial: a Word file to open the window with (one dropped onto citeranto.exe or citeranto.py)."""
    ok = window(initial)
    if ok:
        import gc
        gc.collect()        # free the closed window's Tk objects here: Tk must not be touched from other threads
    return ok


# Where a note may break its lines: at spaces, as Tk does, and between Chinese characters. Tk itself breaks a line
# only at a space, so in a long run of Chinese it cut wherever the line was full, even inside a word ("Mendele|y").
# Closing punctuation stays with what it closes, opening punctuation with what follows.
WRAP_CJK = '\u2e80-\u2fff\u3000-\u30ff\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\uff00-\uffef'
WRAP_TOKEN = re.compile('[\uff08\u201c\u2018\u300a\u3008\u3010\u300c\u300e]*(?:[%s]|[^\\s%s]+)'
                        '[\uff09\u201d\u2019\u300b\u3009\u3011\u300d\u300f\u3001\u3002\uff0c\uff1b\uff1a'
                        '\uff01\uff1f\u2026]*' % (WRAP_CJK, WRAP_CJK))


def wrap_text(text, measure, width):
    """text with line breaks, so that no line is wider than width; measure(s) gives the width of s. A word longer
    than a line keeps its own line (Tk then cuts it)."""
    out = []
    for para in text.split('\n'):
        line, end = '', 0
        for m in WRAP_TOKEN.finditer(para):
            sep, end = para[end:m.start()], m.end()
            if not line:
                line = sep + m.group()
            elif measure(line + sep + m.group()) <= width:
                line += sep + m.group()
            else:
                out.append(line)
                line = m.group()
        out.append(line + para[end:])
    return '\n'.join(out)


class Tip:
    """A note that shows while the mouse is over a widget, like a tooltip on a web page, so that it takes no room in
    the window. A click on the widget shows it at once (for touch screens). widget.tip_text holds the text."""

    def __init__(self, widget, text):
        self.w, self.text, self.win, self.job = widget, text, None, None
        widget.tip_text = text
        widget.bind('<Enter>', lambda e: self.later(), add='+')
        widget.bind('<Leave>', lambda e: self.hide(), add='+')
        widget.bind('<Destroy>', lambda e: self.hide(), add='+')

    def later(self):
        self.cancel()
        self.job = self.w.after(400, self.show)

    def cancel(self):
        if self.job:
            try:
                self.w.after_cancel(self.job)
            except Exception:
                pass
            self.job = None

    def show(self):
        import tkinter as tk
        import tkinter.font as tkfont
        self.job = None
        if self.win is not None or not self.text:
            return
        try:
            win = self.win = tk.Toplevel(self.w)
            win.wm_overrideredirect(True)
            label = tk.Label(win, justify='left', wraplength=440, background='#ffffe1', foreground='#000000',
                             relief='solid', borderwidth=1, padx=6, pady=4)
            label.configure(text=wrap_text(self.text, tkfont.Font(font=label.cget('font')).measure, 440))
            label.tip_text = self.text
            label.pack()
            win.update_idletasks()
            x, y = self.w.winfo_rootx() + 12, self.w.winfo_rooty() + self.w.winfo_height() + 4
            sw, sh = self.w.winfo_screenwidth(), self.w.winfo_screenheight()
            if x + win.winfo_reqwidth() > sw - 8:
                x = max(0, sw - 8 - win.winfo_reqwidth())
            if y + win.winfo_reqheight() > sh - 8:
                y = max(0, self.w.winfo_rooty() - win.winfo_reqheight() - 4)
            win.wm_geometry('+%d+%d' % (x, y))
        except Exception:
            self.win = None

    def hide(self):
        self.cancel()
        if self.win is not None:
            try:
                self.win.destroy()
            except Exception:
                pass
            self.win = None


def window(initial):
    try:
        import queue
        import subprocess
        import threading
        import tkinter as tk
        from tkinter import filedialog, ttk
        from tkinter.scrolledtext import ScrolledText
    except ImportError:
        return False
    if os.name == 'nt':
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)      # sharp text on high-resolution screens
        except Exception:
            pass
    try:
        root = tk.Tk()
    except tk.TclError:
        return False
    root.title('%s %s' % (NAME, VERSION))

    def help_mark(parent, text):
        """A small (?) that shows text while the mouse is over it, or when it is clicked."""
        w = ttk.Label(parent, text='(?)', foreground='#0969da', cursor='hand2')
        w.tip = Tip(w, text)
        w.bind('<Button-1>', lambda e: w.tip.show(), add='+')
        return w
    root.minsize(760, 620)
    pad = {'padx': 8, 'pady': 3}
    mode, doc1, zdb, mexp = tk.StringVar(value='to-endnote'), tk.StringVar(), tk.StringVar(), tk.StringVar()
    mdata = tk.StringVar(value='link')
    mital = tk.BooleanVar(value=True)
    seconds = {m: tk.StringVar() for m, _ in GUI_MODES}     # each task has its own second file
    tags, cols, colfield = tk.StringVar(value='none'), tk.BooleanVar(), tk.StringVar(value='label')
    check, strict, record_only, place_bib = tk.BooleanVar(), tk.BooleanVar(), tk.BooleanVar(), tk.BooleanVar()
    zotags, show_all, znotes = tk.BooleanVar(), tk.BooleanVar(), tk.BooleanVar()
    uncited = tk.BooleanVar(value=True)
    join = tk.BooleanVar(value=True)
    lines, looks = queue.Queue(), queue.Queue()
    state = {'busy': False, 'folder': '', 'after': None, 'seq': 0, 'switched': '', 'uncited': 0, 'join': 0}

    top = ttk.LabelFrame(root, text="要做什么")
    top.pack(fill='x', **pad)
    for key, text in GUI_MODES:
        b = ttk.Radiobutton(top, text=text, value=key, variable=mode, command=lambda: changed_mode())
        b.pack(anchor='w', padx=8)
        Tip(b, GUI_MODE_TIPS[key])

    files = ttk.Frame(root)
    files.pack(fill='x', **pad)
    files.columnconfigure(1, weight=1)

    def browse(var, kind, pattern):
        p = filedialog.askopenfilename(parent=root, filetypes=[(kind, pattern), ("所有文件", '*.*')],
                                       initialdir=state['folder'] or None)
        if p:
            var.set(os.path.normpath(p))
            state['folder'] = os.path.dirname(p)

    ttk.Label(files, text="Word 文件").grid(row=0, column=0, sticky='w')
    ttk.Entry(files, textvariable=doc1).grid(row=0, column=1, sticky='ew', padx=6)
    ttk.Button(files, text="浏览…", command=lambda: browse(doc1, 'Word', '*.docx *.docm *.dotx *.dotm')
               ).grid(row=0, column=2)
    info = ttk.Label(files, text='', justify='left')        # what the chosen file holds (see check_file)
    info.grid(row=1, column=0, columnspan=3, sticky='w', pady=(2, 0))
    second_label = ttk.Label(files, text='')
    second_label.grid(row=2, column=0, sticky='w')
    second_entry = ttk.Entry(files, textvariable=seconds['to-endnote'])
    second_entry.grid(row=2, column=1, sticky='ew', padx=6, pady=3)
    second_button = ttk.Button(files, text="浏览…", command=lambda: browse(
        seconds[mode.get()], GUI_SECOND[mode.get()][1], GUI_SECOND[mode.get()][2]))
    second_button.grid(row=2, column=2)
    second_mark = help_mark(files, '')
    second_mark.grid(row=2, column=3, padx=(4, 0))
    second_tip = Tip(second_label, '')
    files.bind('<Configure>', lambda e: info.configure(wraplength=max(300, e.width - 8)))

    opts = ttk.LabelFrame(root, text="选项")
    opts.pack(fill='x', **pad)
    en = ttk.Frame(opts)
    zot_title = ttk.Label(en, text="对 Zotero 引文：")
    zot_title.pack(anchor='w')
    zot = ttk.Frame(en)                     # options that only Zotero citations use
    zot.pack(anchor='w', fill='x', padx=(16, 0))
    row = ttk.Frame(zot)
    row.pack(anchor='w')
    ttk.Label(row, text="Zotero 标签  ->  EndNote Keywords：").pack(side='left')
    for value, text in (('none', '无'), ('all', "所有标签"), ('mine', "只要自己加的标签")):
        ttk.Radiobutton(row, text=text, value=value, variable=tags).pack(side='left', padx=4)
    row = ttk.Frame(zot)
    row.pack(anchor='w')
    ttk.Checkbutton(row, text="Zotero 分类  ->  EndNote", variable=cols).pack(side='left')
    ttk.Combobox(row, textvariable=colfield, values=('label', 'notes', 'keywords'), width=9,
                 state='readonly').pack(side='left', padx=4)
    ttk.Label(row, text="字段").pack(side='left')
    ttk.Checkbutton(zot, text="Zotero 笔记（子笔记）  ->  EndNote Research Notes", variable=znotes).pack(
        anchor='w')
    b = ttk.Checkbutton(en, text="只写记录号 {#12}（仅用于编号样式）", variable=record_only)
    b.pack(anchor='w')
    Tip(b, GUI_TIPS['record_only'])
    b = ttk.Checkbutton(en, text="在原参考文献表处留一个空的 EndNote 参考文献表", variable=place_bib)
    b.pack(anchor='w')
    Tip(b, GUI_TIPS['place_bib'])
    zo = ttk.Frame(opts)
    ttk.Checkbutton(zo, text="另写一个脚本，把关键词（EndNote、Citavi）加成 Zotero 标签",
                    variable=zotags).pack(anchor='w')
    me = ttk.Frame(opts)                    # Convert to Mendeley: linking, and what goes into its import file
    ttk.Label(me, text="引文中的文献数据：").pack(anchor='w')
    for value, text in (('link', "Mendeley 的，链接到文献库（推荐）"),
                        ('keep', "本文档的，不链接")):
        row = ttk.Frame(me)
        row.pack(anchor='w', padx=(16, 0))
        b = ttk.Radiobutton(row, text=text, value=value, variable=mdata)
        b.pack(side='left')
        Tip(b, GUI_TIPS[value])
        help_mark(row, GUI_TIPS[value]).pack(side='left', padx=(4, 0))
    row = ttk.Frame(me)
    row.pack(anchor='w', fill='x')
    ttk.Label(row, text="Mendeley 导出文件（文献库，.xml 或 .ris）：").pack(side='left')
    ttk.Entry(row, textvariable=mexp, width=24).pack(side='left', padx=4, fill='x', expand=True)
    ttk.Button(row, text="浏览…", command=lambda: browse(mexp, "EndNote XML 或 RIS", '*.xml *.ris')).pack(
        side='left')
    help_mark(row, GUI_TIPS['mexp']).pack(side='left', padx=(4, 0))
    row = ttk.Frame(me)
    row.pack(anchor='w')
    b = ttk.Checkbutton(row, text="标题：斜体写成 <i>...</i>（Mendeley Cite 排成斜体）",
                        variable=mital)
    b.pack(side='left')
    Tip(b, GUI_TIPS['italics'])
    help_mark(row, GUI_TIPS['italics']).pack(side='left', padx=(4, 0))
    me_title = ttk.Label(me, text="对 Zotero 引文（写进 Mendeley 导入文件）：")
    me_title.pack(anchor='w')
    mez = ttk.Frame(me)
    mez.pack(anchor='w', fill='x', padx=(16, 0))
    row = ttk.Frame(mez)
    row.pack(anchor='w')
    ttk.Label(row, text="Zotero 标签  ->  关键词：").pack(side='left')
    for value, text in (('none', '无'), ('all', "所有标签"), ('mine', "只要自己加的标签")):
        ttk.Radiobutton(row, text=text, value=value, variable=tags).pack(side='left', padx=4)
    ttk.Checkbutton(mez, text="Zotero 分类  ->  关键词（“Zotero collection: A > B”）",
                    variable=cols).pack(anchor='w')
    common = ttk.Frame(opts)
    unc = ttk.Frame(common)                 # shown only when the chosen file has uncited sources (see checked)
    unc_box = ttk.Checkbutton(unc, text='', variable=uncited)
    unc_box.pack(side='left')
    unc_tip = Tip(unc_box, GUI_TIPS['uncited'])
    unc_mark = help_mark(unc, GUI_TIPS['uncited'])
    unc_mark.pack(side='left', padx=(4, 0))
    jn = ttk.Frame(common)                  # shown only when the chosen file has Word citations side by side
    jn_box = ttk.Checkbutton(jn, text="相邻的 Word 引文合成一条", variable=join)
    jn_box.pack(side='left')
    Tip(jn_box, GUI_TIPS['join'])
    help_mark(jn, GUI_TIPS['join']).pack(side='left', padx=(4, 0))
    dbrow = ttk.Frame(common)
    ttk.Label(dbrow, text="Zotero 数据库（zotero.sqlite），仅在找不到时指定：").pack(side='left')
    ttk.Entry(dbrow, textvariable=zdb, width=30).pack(side='left', padx=4, fill='x', expand=True)
    ttk.Button(dbrow, text="浏览…", command=lambda: browse(zdb, 'zotero.sqlite', '*.sqlite')).pack(side='left')
    chk = ttk.Checkbutton(common, text="只检查（不写任何文件）", variable=check)
    Tip(chk, GUI_TIPS['check'])
    strict_box = ttk.Checkbutton(common, text="有文献与库不一致时不写任何文件",
                                 variable=strict)
    Tip(strict_box, GUI_TIPS['strict'])
    cmp_ = ttk.Frame(opts)
    ttk.Checkbutton(cmp_, text="显示全部差异", variable=show_all).pack(anchor='w')

    bar = ttk.Frame(root)
    bar.pack(fill='x', **pad)
    status = ttk.Label(bar, text="选择一个 Word 文件，然后点“运行”。")
    status.pack(side='left')
    run_button = ttk.Button(bar, text="运行", command=lambda: start())
    run_button.pack(side='right')
    folder_button = ttk.Button(bar, text="打开文件夹", command=lambda: open_folder())
    folder_button.pack(side='right', padx=6)
    out = ScrolledText(root, height=14, wrap='word', font=('Consolas', 10) if os.name == 'nt' else None)
    out.pack(fill='both', expand=True, **pad)
    out.configure(state='disabled')

    def refresh():
        m = mode.get()
        sec = GUI_SECOND[m]
        for w in (second_label, second_entry, second_button):
            if sec:
                w.grid()
            else:
                w.grid_remove()
        if sec:
            second_label.configure(text=sec[0])
            second_entry.configure(textvariable=seconds[m])
        txt = sec[3] if sec else ''
        second_tip.text = second_mark.tip.text = second_label.tip_text = second_mark.tip_text = txt
        if sec and sec[3]:
            second_mark.grid()
        else:
            second_mark.grid_remove()
        frames = ((en, m == 'to-endnote'), (zo, m == 'to-zotero'), (me, m == 'to-mendeley'),
                  (common, m in MODE_SOURCES), (cmp_, m == 'compare'))
        for frame, _ in frames:
            frame.pack_forget()
        for frame, show in frames:              # packed again in this order
            if show:
                frame.pack(anchor='w', fill='x', padx=8, pady=2)
        tip = GUI_TIPS['uncited_word' if m == 'to-word' else 'uncited']
        unc_box.configure(text="只在参考文献表中显示的文献：一并带过去" if m == 'to-word' else
                          "Word 源列表中未引用的源：一并带过去")
        unc_tip.text = unc_mark.tip.text = tip
        rows = ((unc, state['uncited'] > 0), (jn, state['join'] > 0 and m != 'to-word'), (dbrow, m != 'to-word'),
                (chk, True), (strict_box, m != 'to-word'))
        for w, _ in rows:
            w.pack_forget()
        for w, show in rows:
            if show:
                w.pack(anchor='w', fill='x' if w is dbrow else None)

    def zotero_options(on):
        """Grey out the Zotero options when the chosen file has no Zotero citations (on=False)."""
        def walk(w):
            for c in w.winfo_children():
                if isinstance(c, ttk.Combobox):
                    c.configure(state='readonly' if on else 'disabled')
                elif isinstance(c, (ttk.Radiobutton, ttk.Checkbutton, ttk.Entry, ttk.Button, ttk.Label)):
                    c.state(['!disabled'] if on else ['disabled'])
                walk(c)
        walk(zot)
        walk(mez)
        zot_title.configure(text="对 Zotero 引文：" if on else
                            "对 Zotero 引文（此文件没有，所以不使用）：")
        me_title.configure(text="对 Zotero 引文（写进 Mendeley 导入文件）：" if on else
                           "对 Zotero 引文（此文件没有，所以不使用）：")

    def say(t):
        out.configure(state='normal')
        out.insert('end', t)
        out.see('end')
        out.configure(state='disabled')

    def clear():
        out.configure(state='normal')
        out.delete('1.0', 'end')
        out.configure(state='disabled')

    def show_info(text, level):
        info.configure(text=text, foreground=GUI_COLOURS.get(level, GUI_COLOURS['wait']))

    def changed_mode():
        refresh()
        state['switched'] = ''
        check_file(auto=False)

    def check_later(auto):
        """Check the file once typing has stopped; auto: the Word file changed, so the task may be switched."""
        if state['after']:
            root.after_cancel(state['after'])
        state['after'] = root.after(400, lambda: check_file(auto=auto))

    def check_file(auto):
        """Look into the chosen Word file in the background; auto: a new file, so the task may be switched."""
        state['after'] = None
        state['seq'] += 1
        p = doc1.get().strip().strip('"')
        problem = ('' if not p else "找不到文件：%s" % p if not os.path.isfile(p) else
                   "这不是 Word 文件（.docx）。请选择含引文的 .docx 文件。"
                   if not p.lower().endswith(WORD_EXT) else None)
        if problem is not None:
            show_info(problem, 'stop')
            zotero_options(True)
            if not state['busy']:
                clear()
                status.configure(text="选择一个 Word 文件，然后点“运行”。")
            return
        seq, m = state['seq'], mode.get()
        show_info("正在检查文件…", 'wait')

        db = zdb.get().strip().strip('"')

        def work():
            try:
                r = quick_look(p, m, db)
            except Exception as e:
                r = {'level': 'stop', 'summary': "无法检查此文件：%s：%s" % (type(e).__name__, e),
                     'lines': [], 'counts': {}, 'suggest': None}
            looks.put((seq, m, auto, r))
        threading.Thread(target=work, daemon=True).start()

    def checked(seq, m, auto, r):
        if seq != state['seq'] or m != mode.get():
            return                                  # an older check, or the task was changed meanwhile
        if auto and r['suggest'] and m in MODE_SOURCES:
            mode.set(r['suggest'])
            refresh()
            state['switched'] = "已切换到“%s”，它适合这个文件。" % MODE_NAME[r['suggest']]
            check_file(auto=False)
            return
        show_info(state['switched'] + r['summary'], r['level'])
        state['switched'] = ''
        if (state['uncited'], state['join']) != (r.get('uncited', 0), r.get('join', 0)):
            state['uncited'], state['join'] = r.get('uncited', 0), r.get('join', 0)
            refresh()
        zotero_options(bool(r['counts'].get('zotero')) or not r['counts'])
        if not state['busy']:
            clear()
            say('\n'.join(r['lines']) + ('\n' if r['lines'] else ''))
            status.configure(text={'ok': "点“运行”。", 'note': "点“运行”，或先看看注意事项。"}.get(
                r['level'], "还不能运行：见下面的说明。"))

    def open_folder():
        folder = os.path.dirname(doc1.get()) if doc1.get() else state['folder']
        if not folder or not os.path.isdir(folder):
            return
        if os.name == 'nt':
            os.startfile(folder)
        else:
            subprocess.Popen(['open' if sys.platform == 'darwin' else 'xdg-open', folder])

    class Pipe:
        def write(self, t):
            lines.put(t)

        def flush(self):
            pass

    def start():
        if state['busy']:
            return
        m = mode.get()
        if not doc1.get().strip():
            status.configure(text="请先选择一个 Word 文件。")
            return
        argv = [m, doc1.get().strip().strip('"')]
        if GUI_SECOND[m] and seconds[m].get().strip():
            argv.append(seconds[m].get().strip().strip('"'))
        elif m == 'compare':
            status.configure(text="请选择第二个 Word 文件。")
            return
        if m == 'to-mendeley':
            argv += {'all': ['--tags'], 'mine': ['--manual-tags']}.get(tags.get(), [])
            argv += ['--collections'] * cols.get()
            if mexp.get().strip():
                argv += ['--mendeley-export', mexp.get().strip().strip('"')]
            argv += ['--keep-document-data'] * (mdata.get() == 'keep')
            argv += ['--plain-titles'] * (not mital.get())
        if m == 'to-endnote':
            argv += {'all': ['--tags'], 'mine': ['--manual-tags']}.get(tags.get(), [])
            if cols.get():
                argv += ['--collections', '--collections-field', colfield.get()]
            argv += ['--notes'] * znotes.get()
            argv += ['--record-only'] * record_only.get() + ['--place-bibliography'] * place_bib.get()
        if m in MODE_SOURCES and m != 'to-word' and zdb.get().strip():
            argv += ['--zotero-db', zdb.get().strip().strip('"')]
        if m == 'to-zotero' and zotags.get():
            argv.append('--tags')
        if m in MODE_SOURCES:
            argv += ['--check'] * check.get() + ['--strict'] * (strict.get() and m != 'to-word')
            argv += ['--no-uncited'] * (state['uncited'] > 0 and not uncited.get())
            argv += ['--no-join'] * (state['join'] > 0 and m != 'to-word' and not join.get())
        if m == 'compare' and show_all.get():
            argv.append('--all')
        state['busy'] = True
        run_button.configure(state='disabled')
        status.configure(text="正在运行…")
        clear()
        state['folder'] = os.path.dirname(os.path.abspath(argv[1]))

        def work():
            old = sys.stdout, sys.stderr
            sys.stdout = sys.stderr = Pipe()   # stderr too: argparse writes its complaints there
            code = 1
            AFTER_RUN.clear()
            try:
                code = main(argv)
            except BaseException as e:      # an argparse exit, or --debug: the window must not stay "Working..."
                if not isinstance(e, SystemExit):
                    print("意外错误：%s：%s" % (type(e).__name__, e))
            finally:
                sys.stdout, sys.stderr = old
                lines.put((code, dict(AFTER_RUN)))
        threading.Thread(target=work, daemon=True).start()

    def poll():
        try:
            while True:
                t = lines.get_nowait()
                if isinstance(t, tuple):
                    state['busy'] = False
                    run_button.configure(state='normal')
                    done = ("完成。要让引文链接到 Zotero 条目：把 .json 文件导入 Zotero 后，再点一次“运行”。" if t[1].get('link_zotero') else
                            "完成。要让引文链接到 Mendeley 文献：等这些文献进了 Mendeley 库，在一个新的 Word 文档中用 Mendeley Cite 插入它们并保存，把它选作第二个文件，再点一次“运行”。" if t[1].get('link_mendeley') else "完成。")
                    status.configure(text={0: done, 3: "Word 文件还没有写出：先做上面“下一步”中的步骤，再运行。"}.get(
                        t[0], "已停止：见上面的信息。"))
                else:
                    say(t)
        except queue.Empty:
            pass
        try:
            while True:
                checked(*looks.get_nowait())
        except queue.Empty:
            pass
        state['poll'] = root.after(100, poll)

    def closed(e):
        if e.widget is root:                        # stop polling once the window is gone
            for k in ('poll', 'after'):
                if state.get(k):
                    root.after_cancel(state[k])
                    state[k] = None

    root.bind('<Destroy>', closed)
    refresh()
    show_info('', 'wait')
    doc1.trace_add('write', lambda *_: check_later(True))
    zdb.trace_add('write', lambda *_: check_later(False))
    if initial:
        doc1.set(os.path.normpath(os.path.abspath(initial)))
        state['folder'] = os.path.dirname(os.path.abspath(initial))
    poll()
    root.mainloop()
    return True


# ============================================================================ main

def interactive():
    print("%s %s - 转换 Word 文件中的引文\n" % (NAME, VERSION))
    print("  1  转成 EndNote            （来自 Zotero、Mendeley、Citavi 或 Word 自带引文）")
    print("  2  转成 Zotero             （来自 EndNote、Mendeley、Citavi 或 Word 自带引文）")
    print("  3  转成 Mendeley           （来自 Zotero、EndNote、Mendeley Desktop、Citavi 或 Word 自带引文）")
    print("  4  转成 Word 自带引文      （来自 Zotero、EndNote、Mendeley 或 Citavi）")
    print("  5  显示文档中的内容")
    print("  6  比较两个 Word 文件的参考文献表")
    choice = input("\n输入 1 到 6 之间的数字，按回车：").strip()
    cmd = {'1': 'to-endnote', '2': 'to-zotero', '3': 'to-mendeley', '4': 'to-word', '5': 'inspect',
           '6': 'compare'}.get(choice)
    if not cmd:
        return ['--help']
    def ask(q):
        s = input(q).strip()
        if len(s) >= 2 and s[0] == s[-1] and s[0] in '"\'':
            return s[1:-1]
        if os.name != 'nt' and '\\' in s and not os.path.exists(s):
            try:
                parts = shlex.split(s)          # macOS Terminal: My\ Thesis/Draft\ \(1\).docx
                if len(parts) == 1:
                    return parts[0]
            except ValueError:
                pass
        return s
    docx = ask("把 Word 文件拖进这个窗口，然后按回车：")
    argv = [cmd, docx]
    if cmd == 'compare':
        return argv + [ask("把第二个 Word 文件拖进这个窗口，然后按回车：")]
    if cmd == 'to-mendeley':
        lib = ask("要把引文链接到 Mendeley 库中已有的文献，请把一个用 Mendeley Cite 插入过它们的 Word 文件拖到这里；否则直接按回车：")
        if lib:
            argv.append(lib)
        if input("引文是否保留本文档的文献数据，而不链接到 Mendeley 库中的文献？（链接时显示 Mendeley 的数据，可能缺类型、访问日期和斜体；保留时 Refresh References 不会更新它们。）输入 k 保留，或直接按回车链接："
                 ).strip().lower().startswith('k'):
            argv.append('--keep-document-data')
        a = input("把 Zotero 标签写进 Mendeley 导入文件的关键词？输入 a（所有标签）或 m（只要自己加的），或直接按回车表示不要：").strip().lower()
        argv += ['--tags'] if a.startswith('a') else ['--manual-tags'] if a.startswith('m') else []
        if input("也把 Zotero 分类写进这些关键词？输入 y 并按回车，或直接按回车表示不要：").strip().lower().startswith('y'):
            argv.append('--collections')
        exp = ask("要让导入文件只含 Mendeley 库缺少的文献，请把库的导出文件拖到这里（Mendeley：File > Export All > EndNote XML）；否则直接按回车：")
        if exp:
            argv += ['--mendeley-export', exp]
    elif cmd not in ('inspect', 'to-word'):
        lib = ask("如果有库的导出文件（EndNote .xml，或 Zotero CSL JSON .json），请拖到这里；否则直接按回车：")
        if lib:
            argv.append(lib)
        if cmd == 'to-endnote' and not lib:
            a = input("把 Zotero 标签写进 EndNote Keywords？输入 a（所有标签）或 m（只要自己加的），或直接按回车表示不要：").strip().lower()
            if a.startswith('a'):
                argv.append('--tags')
            elif a.startswith('m'):
                argv.append('--manual-tags')
            if input("把 Zotero 分类写进 EndNote 的 Label 字段？输入 y 并按回车，或直接按回车表示不要：").strip().lower().startswith('y'):
                argv.append('--collections')
            if input("把 Zotero 笔记写进 EndNote Research Notes？输入 y 并按回车，或直接按回车表示不要：").strip().lower().startswith('y'):
                argv.append('--notes')
        if cmd == 'to-zotero':
            if input("另写一个脚本，把关键词（EndNote、Citavi）加成 Zotero 标签？输入 y 并按回车，或直接按回车表示不要：").strip().lower().startswith('y'):
                argv.append('--tags')
    return argv


def build_parser():
    p = argparse.ArgumentParser(prog=TOOL, description="在文献管理软件之间转移 Word 引文。",
                                epilog="不带参数运行会打开窗口（或用 --console 逐步提问）。某个命令的帮助：citeranto_zh.py to-endnote --help")
    p.add_argument('--version', action='version', version='%s %s' % (NAME, VERSION),
                   help="显示版本号并退出")
    sub = p.add_subparsers(dest='command', metavar='command')
    debug = "出现意外错误时显示完整的 Python 错误信息（报告问题时用）"
    for name, cmd_help, doc_help, lib_help in (
            ('to-endnote', "Zotero、Mendeley、Citavi 或 Word 引文 -> EndNote",
             "含 Zotero、Mendeley、Citavi 或 Word 自带引文的 Word 文件",
             "EndNote 库的 XML 导出文件（第一次不用给）"),
            ('to-zotero', "EndNote、Mendeley、Citavi 或 Word 引文 -> Zotero",
             "含 EndNote（已由 EndNote 排版）、Mendeley、Citavi 或 Word 自带引文的 Word 文件",
             "Zotero 库或某个分类的“CSL JSON”导出文件（可选；不给则使用 Zotero 的数据库）"),
            ('to-mendeley', "Zotero、EndNote、Mendeley Desktop、Citavi 或 Word 引文 -> Mendeley Cite",
             "含 Zotero、EndNote（已由 EndNote 排版）、Mendeley Desktop、Citavi 或 Word 自带引文的 Word 文件",
             "可选：一个含这些文献的 Mendeley Cite 引文的 Word 文件，用于把引文链接到它们；或 Mendeley 库的导出文件（EndNote XML 或 RIS），只导入库中缺少的")):
        s = sub.add_parser(name, help=cmd_help, description=cmd_help)
        s.add_argument('document', help=doc_help)
        s.add_argument('library', nargs='?', help=lib_help)
        s.add_argument('--out', help="转换后文档的文件名")
        s.add_argument('--check', action='store_true', help="只检查；不写任何文件")
        s.add_argument('--strict', action='store_true',
                       help="只要有文献与库不一致，就不写文档")
        s.add_argument('--no-uncited', action='store_true',
                       help="不带 Word 源列表中正文未引用的源。默认会带过去（Word 的参考文献表列出了它们）：%s" % {
                                'to-endnote': "作为只在参考文献表中显示的引文",
                                'to-zotero': "作为 Zotero 参考文献表的未引用条目（Zotero 库有它们之后）",
                                'to-mendeley': "写进 Mendeley 导入文件（Mendeley Cite 不能列出未被引用的文献）"}[name])
        s.add_argument('--no-join', action='store_true',
                       help="相邻的 Word 自带引文（之间只有空格）分开保留。默认读作一条含多个文献的引文，与其他文献管理软件保存这种引文的方式一致（to-word 会拆开一个 Word 引文容纳不下的引文）")
        s.add_argument('--debug', action='store_true', help=debug)
        if name == 'to-zotero':
            s.add_argument('--tags', action='store_true',
                           help="另写一个脚本，把关键词（EndNote、Citavi）加成 Zotero 标签")
            s.add_argument('--zotero-db', help="Zotero 的 zotero.sqlite，用于把引文链接到库中已有的条目（默认：在 Zotero 存放它的位置查找）")
        if name == 'to-mendeley':
            t = s.add_mutually_exclusive_group()
            t.add_argument('--tags', action='store_true',
                           help="把每篇文献的 Zotero 标签（全部）写进 Mendeley 导入文件的关键词")
            t.add_argument('--manual-tags', action='store_true',
                           help="同上，但只要自己加的标签，不要自动标签")
            s.add_argument('--collections', action='store_true',
                           help="把每篇文献的 Zotero 分类写进 Mendeley 导入文件的关键词，形如“Zotero collection: A > B”")
            s.add_argument('--zotero-db', help="Zotero 的 zotero.sqlite，用于 --tags 和 --collections（默认：在 Zotero 存放它的位置查找）")
            s.add_argument('--keep-document-data', action='store_true',
                           help="不把引文链接到 Mendeley 库中的文献：它们保留本文档的文献数据（类型、访问日期、斜体），Mendeley Cite 据此排版，但 Refresh References 不会更新它们，从库中再次引用其中某篇会列两次")
            s.add_argument('--mendeley-export', metavar='FILE',
                           help="Mendeley 库的导出文件（EndNote XML 或 RIS）：导入文件就只含库中没有的文献。也可以作为第二个文件给出。")
            s.add_argument('--plain-titles', action='store_true',
                           help="Mendeley 导入文件中的标题不带斜体。默认把斜体写成标题中的 <i>...</i>，这是 Mendeley 保留斜体的唯一方式：Mendeley Cite 排成斜体，但 Mendeley 自己的列表会显示这些标签")
        if name == 'to-endnote':
            s.add_argument('--record-only', action='store_true',
                           help="写 {#12} 而不是 {Smith, 2020 #12}（仅用于编号样式）")
            s.add_argument('--place-bibliography', action='store_true',
                           help="在原参考文献表处留一个空的 EndNote 参考文献表域")
            t = s.add_mutually_exclusive_group()
            t.add_argument('--tags', action='store_true',
                           help="把每篇文献的 Zotero 标签（全部）写进 EndNote 的 Keywords 字段")
            t.add_argument('--manual-tags', action='store_true',
                           help="同上，但只要自己加的标签，不要自动标签")
            s.add_argument('--collections', action='store_true',
                           help="把每篇文献的 Zotero 分类（“A > B”）写进一个 EndNote 字段（见 --collections-field）")
            s.add_argument('--collections-field', choices=('label', 'notes', 'keywords'), default='label',
                           help="--collections 写到哪里：label（默认）、notes 或 keywords（形如“Zotero collection: A > B”）")
            s.add_argument('--notes', action='store_true',
                           help="把每篇文献的 Zotero 笔记（子笔记，纯文本）写进 Research Notes")
            s.add_argument('--zotero-db', help="Zotero 的 zotero.sqlite，用于 --tags、--collections 和 --notes（默认：在 Zotero 存放它的位置查找）")
    c = "Zotero、EndNote、Mendeley 或 Citavi 引文 -> Word 自带引文（引用 > 插入引文）"
    s = sub.add_parser('to-word', help=c, description=c + "。之后由 Word 按自己的样式排版；文献是文档中的副本，不再链接文献管理软件。")
    s.add_argument('document', help="含 Zotero、EndNote（已由 EndNote 排版）、Mendeley 或 Citavi 引文的 Word 文件")
    s.add_argument('--out', help="转换后文档的文件名")
    s.add_argument('--check', action='store_true', help="只检查；不写任何文件")
    s.add_argument('--no-uncited', action='store_true',
                   help="不带只在参考文献表中显示的文献（EndNote 的“Show Only in Bibliography”、Citavi 的“bibliography only”）。默认放进 Word 的源列表，Word 的参考文献表会列出该列表中的源")
    s.add_argument('--debug', action='store_true', help=debug)
    s = sub.add_parser('inspect', help="显示 Word 文件中的引文和文献；不做任何修改",
                       description="显示 Word 文件中的引文和文献；不做任何修改。")
    s.add_argument('document', help="Word 文件")
    s.add_argument('--debug', action='store_true', help=debug)
    c = "比较两个 Word 文件的参考文献表和引文"
    s = sub.add_parser('compare', help=c, description=c[0].upper() + c[1:] + '.')
    s.add_argument('document', help="第一个 Word 文件，例如原文件")
    s.add_argument('other', help="第二个 Word 文件，例如转换后的文件")
    s.add_argument('--all', action='store_true', help="显示全部差异，而不只是前面几处")
    s.add_argument('--debug', action='store_true', help=debug)
    return p


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors='replace')
        except (AttributeError, ValueError):
            pass
    argv = sys.argv[1:] if argv is None else argv
    log.lines = []
    pause = False
    if not argv and gui():
        return 0
    if len(argv) == 1 and argv[0].lower().endswith(WORD_EXT) and os.path.isfile(argv[0]):
        if gui(argv[0]):                 # a Word file dropped onto citeranto.py: open the window with it
            return 0
        argv = ['inspect', argv[0]]
    if (not argv or argv == ['--console']) and sys.stdin and sys.stdin.isatty():
        argv, pause = interactive(), True
    elif argv == ['--console']:
        argv = []
    args = build_parser().parse_args(argv)
    if not args.command:
        build_parser().print_help()
        return 2
    code = 1
    try:
        for p in [args.document] + [getattr(args, k) for k in ('library', 'other', 'mendeley_export')
                                    if getattr(args, k, None)]:
            if not os.path.isfile(p):
                raise Stop("找不到文件：%s" % p)
        log('%s %s - %s' % (NAME, VERSION, args.command))
        code = {'inspect': cmd_inspect, 'to-endnote': cmd_to_endnote, 'to-zotero': cmd_to_zotero,
                'to-mendeley': cmd_to_mendeley, 'to-word': cmd_to_word, 'compare': cmd_compare}[args.command](args)
    except Stop as e:
        log("已停止：" + str(e) if '\n' not in str(e) else "已停止：\n" + str(e))
        code = e.code
    except KeyboardInterrupt:
        print("\n已取消。")
        code = 1
    except Exception as e:  # pragma: no cover - last resort, keep the message short
        if getattr(args, 'debug', False):
            raise
        log("意外错误：%s：%s" % (type(e).__name__, e))
        log("未写出任何文件。请加 --debug 再运行，并报告输出。")
        code = 1
    if pause:
        input("\n按回车关闭。")
    return code



# ---------------------------------------------------------------------------- Chinese (from tools/zh/overrides.py)
# The functions and tables below replace those above that build English grammar or name things in English.
# They change only what is shown, never what is written into documents or libraries.

# plural(): the counting word and the noun for each English noun that the program counts
ZH_NOUNS = {
    'citation': ('条', '引文'), 'citation is': ('条', '引文'), 'citation field': ('个', '引文域'),
    'old citation field': ('个', '旧引文域'), 'EndNote citation': ('条', ' EndNote 引文'),
    'EndNote temporary citation': ('条', ' EndNote 临时引文'), 'Mendeley Cite citation': ('条', ' Mendeley Cite 引文'),
    'Word citation': ('条', ' Word 引文'), 'Zotero/Mendeley field': ('个', ' Zotero/Mendeley 域'),
    'EndNote/Mendeley field': ('个', ' EndNote/Mendeley 域'), 'bibliography': ('个', '参考文献表'),
    'different reference': ('篇', '不同的文献'), 'entry': ('条', ''), 'entry is': ('条', ''),
    'item': ('个', '条目'), 'library item': ('个', '库条目'), 'journal': ('个', '期刊'), 'link': ('个', '链接'),
    'missing reference': ('篇', '缺少的文献'), 'new source': ('个', '新源'), 'paragraph': ('个', '段落'),
    'record': ('条', '记录'), 'reference': ('篇', '文献'), 'reference differs': ('篇', '文献不一致'),
    'reference has': ('篇', '文献'), 'reference is': ('篇', '文献'), 'reference shown': ('篇', '文献'),
    'source': ('个', '源'), 'title has': ('个', '标题含有'), 'title': ('个', '标题'),
    'uncited source': ('个', '未引用的源'),
}
_ZH_CITATION_OF = re.compile(r'^(.+) citation$')


def plural(n, word, many=None):
    if word in ZH_NOUNS:
        m, w = ZH_NOUNS[word]
    elif re.search(r'[\u4e00-\u9fff]', word):     # a text already in Chinese (zh_CN.json translated it)
        m, w = '条', ' ' + word
    else:
        x = _ZH_CITATION_OF.match(word)            # '%s citation' % a manager's name
        m, w = ('条', ' %s 引文' % x.group(1)) if x else ('', ' ' + (word if n == 1 else (many or word + 's')))
    return ('%d %s%s' % (n, m, w)).replace('  ', ' ').rstrip()


def citation_counts_text(counts):
    names = {'zotero': 'Zotero', 'mendeley': 'Mendeley Desktop', 'mendeley-cite': 'Mendeley Cite',
             'endnote': 'EndNote', 'word': 'Word', 'citavi': 'Citavi'}
    parts = [plural(n, '%s citation' % names.get(k, k)) for k, n in sorted(counts.items()) if n]
    return '、'.join(parts[:-1]) + '和 ' + parts[-1] if len(parts) > 1 else ''.join(parts)


# names of the reference data, as the reports show them
WORD_VAR_NAMES = dict(WORD_VAR_NAMES, **{
    'abstract': '摘要', 'keyword': '关键词', 'collection-title': '丛书', 'collection-number': '丛书编号',
    'container-title-short': '期刊缩写', 'number-of-pages': '页数', 'event-title': '会议或活动',
    'event-place': '会议地点', 'event-date': '会议日期', 'original-date': '原始日期', 'original-title': '原标题',
    'archive': '档案馆', 'archive_location': '档案馆中的位置', 'call-number': '索书号', 'source': '图书馆目录',
    'section': '部分', 'part-number': '部分编号', 'supplement-number': '增刊', 'jurisdiction': '司法辖区',
    'authority': '发布机构', 'number': '编号', 'genre': '作品类型', 'dimensions': '尺寸', 'scale': '比例尺',
    'references': '参照', 'status': '状态', 'license': '版权', 'publisher': '出版者', 'publisher-place': '出版地',
    'container-title': '期刊、书或丛书名', 'version': '版本', 'medium': '媒介', 'edition': '版次', 'issue': '期',
    'volume': '卷', 'page': '页码', 'note': '备注', 'title-short': '短标题', 'accessed': '访问日期',
    'issued': '日期', 'chapter-number': '章号', 'number-of-volumes': '卷数', 'title': '标题',
    'collection-editor': '丛书编者', 'reviewed-author': '被评作者', 'reviewed-title': '被评标题',
    'executive-producer': '执行制片人', 'series-creator': '系列创作者', 'original-author': '原作者',
    'original-publisher': '原出版者', 'original-publisher-place': '原出版地', 'part-title': '部分标题',
    'submitted': '提交日期', 'container-author': '书的作者', 'editorial-director': '编辑总监',
    'volume-title': '卷标题', 'archive-place': '档案馆地点', 'author': '作者', 'editor': '编者', 'translator': '译者',
    'recipient': '收件人', 'director': '导演', 'composer': '作曲者', 'performer': '表演者', 'producer': '制作人',
    'script-writer': '编剧', 'interviewer': '采访者', 'host': '主持人', 'guest': '嘉宾', 'narrator': '旁白',
    'chair': '主席', 'organizer': '组织者', 'curator': '策展人', 'compiler': '汇编者', 'illustrator': '插图作者',
    'contributor': '贡献者', 'journalAbbreviation': '期刊缩写'})
WORD_TYPE_NAMES = dict(WORD_TYPE_NAMES, **{
    'article': '预印本或一般文献', 'article-journal': '期刊文章', 'article-magazine': '杂志文章',
    'article-newspaper': '报纸文章', 'bill': '法案', 'book': '书', 'broadcast': '广播电视节目', 'chapter': '书的章节',
    'classic': '经典著作', 'collection': '文集', 'dataset': '数据集', 'document': '文档', 'entry': '词条',
    'entry-dictionary': '词典词条', 'entry-encyclopedia': '百科全书词条', 'event': '活动', 'figure': '图',
    'graphic': '图片', 'hearing': '听证会', 'interview': '访谈', 'legal_case': '判例', 'legislation': '法规',
    'manuscript': '手稿', 'map': '地图', 'motion_picture': '电影', 'musical_score': '乐谱', 'pamphlet': '小册子',
    'paper-conference': '会议论文', 'patent': '专利', 'performance': '演出', 'periodical': '期刊',
    'personal_communication': '信件或电子邮件', 'post': '论坛帖子', 'post-weblog': '博客文章', 'regulation': '规章',
    'report': '报告', 'review': '评论', 'review-book': '书评', 'software': '软件', 'song': '录音', 'speech': '演讲',
    'standard': '标准', 'thesis': '学位论文', 'treaty': '条约', 'webpage': '网页'})
ROLE_LABEL = {'authors': ('作者', '作者'), 'secondary-authors': ('第二作者（编者）', '第二作者（编者）'),
              'tertiary-authors': ('第三作者（丛书编者或编者）', '第三作者（丛书编者或编者）'),
              'subsidiary-authors': ('译者', '译者'), 'translated-authors': ('作者译名', '作者译名')}


# argparse's own words (usage, errors), which Python has only in English
_ARGPARSE_ZH = {
    'usage: ': '用法：', 'positional arguments': '位置参数', 'options': '选项', 'optional arguments': '选项',
    'show this help message and exit': '显示此帮助并退出', "show program's version number and exit": '显示版本号并退出',
    'invalid choice: %(value)r (choose from %(choices)s)': '无效的选择：%(value)r（可选：%(choices)s）',
    'the following arguments are required: %s': '缺少以下参数：%s', 'unrecognized arguments: %s': '无法识别的参数：%s',
    '%(prog)s: error: %(message)s\n': '%(prog)s：错误：%(message)s\n', 'expected one argument': '需要一个参数',
    'argument %(argument_name)s: %(message)s': '参数 %(argument_name)s：%(message)s'}
argparse._ = lambda s: _ARGPARSE_ZH.get(s, s)


def _argument_error_str(self):
    """As argparse's own; before Python 3.9 its "argument %s: %s" did not go through gettext."""
    if self.argument_name is None:
        return self.message
    return argparse._('argument %(argument_name)s: %(message)s') % {'argument_name': self.argument_name,
                                                                    'message': self.message}


argparse.ArgumentError.__str__ = _argument_error_str


if __name__ == '__main__':
    sys.exit(main())
