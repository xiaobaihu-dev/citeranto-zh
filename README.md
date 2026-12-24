# Citeranto-zh

本软件用于将 Word 文档中的引文在 Zotero、EndNote、Mendeley 和 Word 自带格式之间互相转换。转换后的引文仍可编辑，并可链接到用户自己的文献库。这样更容易满足不同的格式要求，也让使用不同文献管理软件的合著者可以共同撰写同一篇论文。

## 安装

需要 [Python](https://www.python.org/downloads/) 3.8 或更新的版本。Citeranto 只使用 Python 自带的标准库。安装方法：

**Windows**：从[最新发布](../../releases)下载 `citeranto-zh.zip`，解压后双击 `citeranto_zh.exe`。也可以用 Python 命令直接运行，例如 `py citeranto_zh.py`（全部命令见 [COMMANDS.zh-CN.txt](COMMANDS.zh-CN.txt)）。

**macOS、Linux，或使用 Git**：

```bash
git clone https://github.com/xiaobaihu-dev/citeranto-zh.git
cd citeranto-zh
python3 citeranto_zh.py
```

（在 Windows 上，把 `python3` 换成 `py`。）

## 使用

选择转换方向，选择含有 Zotero、EndNote、Mendeley 或 Word 引文的 Word 文件（.docx），然后点**运行**。原文件不会被改动，新文件保存在同一个文件夹里。新文件的名称取决于转换后的格式。

### 转成 EndNote

1. 选择 Word 文件，点**运行**，生成 `Draft_EndNote_import.xml`，这时还没有 Word 文件。
2. 在 EndNote 中导入这个文件：File > Import > File，Import Option 选 “EndNote generated XML”。
3. 在 EndNote 中导出整个文献库：File > Export，类型选 XML。
4. 在 Citeranto 的“EndNote 导出文件 (.xml)”一栏选择这个导出文件，再点**运行**，生成 `Draft_EndNote.docx`。
5. 用 Word 打开它，点 EndNote > Update Citations and Bibliography。

**结果**：引文已链接到 EndNote 文献库。

**如果 EndNote 文献库里已有这些文献**：从第 3 步开始。不会生成导入文件；如果还缺一些文献，导入文件里只有缺少的那些。

### 转成 Zotero

1. 选择 Word 文件，点**运行**，生成 `Draft_Zotero.docx`。
2. 用 Word 打开它，点 Zotero > Refresh。

**结果**：得到能用的 Zotero 引文，引文自带文献数据。如果不需要链接到文献库，做到这一步即可。

**要链接到 Zotero 文献库**：

1. 在 Zotero 中导入 `Draft_Zotero_import.json`：文件 > 导入。
2. 再点**运行**，生成 `Draft_Zotero_2.docx`。
3. 用 Word 打开它，点 Zotero > Refresh。

**结果**：引文已链接，在 Zotero 文献库里的修改会反映到文档中。

**如果 Zotero 文献库里已有全部文献**，第一次运行就会链接好，不会生成导入文件。

### 转成 Mendeley

1. 选择 Word 文件，点**运行**，生成 `Draft_Mendeley.docx`。
2. 用 Word 打开它，点“引用 > Mendeley Cite”。

**结果**：得到能用的 Mendeley Cite 引文，引文自带文献数据。如果不需要链接到文献库，做到这一步即可。

**要链接到 Mendeley 文献库**：

1. 在 Mendeley Reference Manager 中导入 `Draft_Mendeley_import.xml`：Add references > Import library > EndNote XML。
2. 新建一个空白 Word 文档，用 Mendeley Cite 插入刚导入的全部文献，并保存。
3. 在 Citeranto 的“含 Mendeley Cite 引文的 Word 文件”一栏选择这个文档，再点**运行**，生成 `Draft_Mendeley_2.docx`。

**结果**：引文已链接，在 Mendeley 文献库里的修改会反映到文档中。

**如果 Mendeley 文献库里已有全部文献**，不要再导入，否则它们会重复出现。

1. 新建一个空白 Word 文档，用 Mendeley Cite 插入这些文献，并保存。
2. 在 Citeranto 中选择要转换的 Word 文件和这个文档，点**运行**。引文一次就链接好，不会生成导入文件。

### 转成 Word 自带引文

1. 选择 Word 文件，点**运行**，生成 `Draft_Word.docx`。
2. 用 Word 打开它，选择样式：“引用 > 样式”。

**结果**：由 Word 自己管理引文。不用导入任何东西，也不需要文献管理软件。文献保存在文档里，不链接到任何文献库。

## 演示视频

演示视频（约 9 分钟）在[最新发布](../../releases)里。

## 隐私

Citeranto 在用户自己的电脑上运行，不进行任何网络连接，不会上传文档或文献库。

## 获取帮助

如果出了问题，请提交工单：登录 GitHub，打开本项目的 [Issues](../../issues) 页面，点 **New issue**。请写明所用的软件和版本，并附上 Citeranto 显示的信息。

工单是公开的，请不要附上未发表的内容。如果需要文件，最好用虚构的文献做一个能重现同样问题的小样例。

## 开发方式

Citeranto 是用 AI 编程助手 Claude（Anthropic）编写的。作者提出它应该做什么，并在 Word 中配合 Zotero、EndNote 和 Mendeley 做了测试。

## 许可证

本软件采用 [MIT 许可证](LICENSE)。

Citeranto 是独立项目，与 Zotero、EndNote（Clarivate）、Mendeley（Elsevier）和 Microsoft 没有隶属关系，也未获其认可。产品名称是各自所有者的商标。
