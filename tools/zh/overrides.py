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
