# Book2Kindle

把 **TXT / DOCX / DOC / PDF / HTML / Markdown / EPUB** 转成适合 **Kindle Paperwhite 3（KPW3，6 英寸 300ppi，第 7 代）** 阅读的 `.epub`、`.mobi`、`.azw3`。

- **EPUB**：软件自己生成 EPUB 3（不依赖 Calibre），带封面、目录、章节切分、图片、表格与 KPW3 适配样式。
- **MOBI / AZW3**：先生成 EPUB，再调用 **Calibre 的 `ebook-convert`** 并使用 `--output-profile kindle_pw3` 转换。
- **界面**：双击 `启动 Book2Kindle.bat`，或运行 `D:\anaconda3\python.exe book2kindle.py`。
- **命令行**：`book2kindle.py [文件...] -o 输出目录 -f epub,mobi,azw3`。

---

## 1. 快速开始

### 图形界面（推荐）

双击文件夹里的 **`启动 Book2Kindle.bat`**：

1. 点 **添加文件…**，可一次选择多本 TXT / DOCX / PDF 等。
2. 选择输出目录（默认是软件目录下的 `输出` 文件夹）。
3. 选择输出格式：
   - EPUB：始终可用；
   - MOBI：需要 Calibre（用于 USB 直传旧款 Kindle / KPW3）；
   - AZW3：需要 Calibre（KPW3 上排版更好，可选）。
4. 点 **开始转换**，完成后在输出目录取文件。
5. 想先试一下：添加 `示例\示例书.txt`，输出目录选 `示例`，点开始转换，会得到 `示例书.epub`（`示例` 文件夹里也放了一份已生成好的 EPUB 供对照）。

如果没装 Calibre：软件仍会生成 EPUB，并在日志中提示 MOBI / AZW3 未生成。  
安装 Calibre 后重新打开软件，一般会自动识别；也可以点界面里的 **指定路径…** 手动选中 `ebook-convert.exe`，或点 **获取 Calibre** 打开官网下载页。

### 命令行

```powershell
# 默认生成 EPUB 和 MOBI
D:\anaconda3\python.exe .\book2kindle.py .\我的书.pdf -o .\输出

# 只生成 EPUB
D:\anaconda3\python.exe .\book2kindle.py .\我的书.docx .\笔记.txt -o .\输出 -f epub

# 三种格式 + 扫描版 PDF 用图片模式 + 自定义书名/作者
D:\anaconda3\python.exe .\book2kindle.py .\教材.pdf -o .\输出 -f epub,mobi,azw3 --pdf-mode image --title "线性代数" --author "Gilbert Strang"

# 指定 Calibre 路径（会保存到 config.json）
D:\anaconda3\python.exe .\book2kindle.py --calibre "D:\CalibrePortable\Calibre\ebook-convert.exe"

# 查看全部参数
D:\anaconda3\python.exe .\book2kindle.py -h
```

也可以用 `启动 Book2Kindle.bat 文件1 文件2 -o 输出目录 -f epub` 走命令行。

---

## 2. 支持格式与转换行为

| 输入 | 处理方式 | 说明 |
| --- | --- | --- |
| `.txt` | 自动检测编码（UTF-8 / GB18030 / Big5 / UTF-16），按“第X章 / 序言 / Chapter N”等识别章节并合并换行 | 中英文混排、超长文本自动分块 |
| `.docx` | 纯 Python 解析 OOXML：标题级别、粗体/斜体/下划线、超链接、表格、内嵌图片 | 若文档只有一个一级标题加多个二级标题，会把一级标题当书名、二级标题当章 |
| `.doc` | 调用本机 Microsoft Word 另存为 `.docx` 后转换 | 需要安装 Word 和 `pywin32`；没有 Word 就先手动另存为 `.docx` |
| `.pdf` | 默认文字重排：PyMuPDF 提取文本，按字号/粗体识别标题、去重复页眉页脚、按间距合并段落，优先使用 PDF 书签做目录 | 扫描版会自动识别为页面图片模式（约 140 DPI JPEG） |
| `.pdf`（`--pdf-mode image`） | 每页渲染成一张图片，每 8 页一个章节 | 适合**扫描书、公式密集的教材、双栏复杂排版**；文件会变大但版式原样保留 |
| `.html` / `.htm` | 白名单清洗 HTML，保留段落、标题、列表、表格、图片、链接 | 本地相对路径图片会打包进 EPUB |
| `.md` / `.markdown` | 标题、列表、引用、代码块、粗斜体、链接、管道表格、本地图片 | 第一个 `#` 作为书名，`##` 作为章 |
| `.epub` | 复制 EPUB，并可继续用 Calibre 转 MOBI / AZW3 | 不做重新排版 |

### 生成的 EPUB 里有什么

- EPUB 3 标准结构：`mimetype`（不压缩、首个条目）、`META-INF/container.xml`、`OEBPS/content.opf`、`nav.xhtml`、`toc.ncx`、章节 XHTML、样式、图片。
- 自动生成封面：用 Pillow 画 1200×1800 的渐变封面（找不到 Pillow 或中文字体时跳过封面，不影响正文）。
- 针对 KPW3 的 CSS：正文首行缩进、行高 1.6、标题分页、图片自适应宽度、表格边框、代码换行。
- 中文章节标题、目录、`dc:language` 等元数据。

### PDF 模式怎么选

- **auto（默认）**：先检测每页文字量。平均每页文字足够多就用文字重排；几乎无文字（扫描件）就自动转页面图片。
- **text**：优先文字重排。适合文字型 PDF、小说、报告；数学公式可能变成普通字符，复杂公式会乱。如果检测到几乎提取不到文字（扫描版），会自动改用页面图片模式并提示。
- **image**：强制页面图片。KPW3 上看教材/公式/图谱最稳，但无法选中文字、无法搜索、文件更大。

---

## 3. 关于 MOBI / AZW3 与 Calibre

EPUB 由本软件直接生成；MOBI 和 AZW3 由 Calibre 生成，命令等价于：

```text
ebook-convert 输入.epub 输出.mobi --output-profile kindle_pw3
ebook-convert 输入.epub 输出.azw3 --output-profile kindle_pw3
```

Calibre 的检测顺序：

1. 环境变量 `BOOK2KINDLE_CALIBRE` 指向的 `ebook-convert.exe`；
2. 本目录下 `config.json` 的 `calibre_path`；
3. 系统 PATH 里的 `ebook-convert`；
4. 常见安装路径，包括 `C:\Program Files\Calibre2`、`%LOCALAPPDATA%\Programs\Calibre2`、`D:\Calibre2`、`D:\CalibrePortable\Calibre` 以及本软件目录下的 `Calibre` / `tools\Calibre` 等。

如果想绿色便携使用：下载 Calibre Portable，把整个便携目录放到 `D:\CalibrePortable`（或本软件目录下 `Calibre`），保证 `ebook-convert.exe` 在 `Calibre` 子目录里即可。

> 本机已装好 **Calibre Portable 9.21.0**：`D:\CalibrePortable\Calibre Portable`（`Calibre\ebook-convert.exe`）。本软件会自动识别，直接勾选 MOBI / AZW3 就能转换，无需再配置路径。

> 说明：KPW3 固件 5.x 支持 AZW3，也支持通过 USB 本地阅读 MOBI(KF8)；亚马逊 Send to Kindle 推送自 2022 年起已不支持 MOBI，因此推送请用 EPUB，MOBI 适合 USB 直传。AZW3 的排版和字体控制比 MOBI 更好，推荐优先用 EPUB 或 AZW3。

---

## 4. 传到 Kindle Paperwhite 3 的三种方式

### 方式 A：USB 直接拷贝（推荐 MOBI / AZW3）

1. 用数据线把 KPW3 连到电脑；
2. 打开 Kindle 的 `documents` 文件夹；
3. 把 `.mobi` 或 `.azw3` 复制进去；
4. 安全弹出后，在 Kindle 主页左上角菜单里选择“全部 / 文档”即可看到新书。

### 方式 B：Send to Kindle 推送（推荐 EPUB）

1. 访问 <https://www.amazon.cn/sendtokindle>（或 amazon.com 对应页面），登录与 Kindle 绑定的亚马逊账号；
2. 上传 `.epub` 文件；
3. 保持 Kindle 联网，几秒到几分钟内自动同步到设备/云端。

> 中国区账号请用中亚 Send to Kindle 页面；美区账号发送的 kindle.com 邮箱推送需先在亚马逊后台把发件邮箱加入允许列表。

### 方式 C：邮件推送

把 `.epub` 作为附件发到你的 `@kindle.cn`（中亚）或 `@kindle.com`（美区）邮箱，主题写 `Convert`（可选）。单封附件大小有限（通常 25MB 以内，视服务而定）。

---

## 5. 常见问题

**Q：没装 Calibre 也能用吗？**  
可以，EPUB 全部功能不受影响。MOBI / AZW3 需要 Calibre，安装后重启本软件即可识别，或在界面里点“指定路径…”。

**Q：扫描版 PDF 转出来全是图片，能搜文字吗？**  
不能。本软件不做 OCR；扫描版想搜索需要先用 OCR 工具（如 Acrobat、ABBYY、Calibre 的 OCR 插件）生成文字层，再选 auto / text 模式。

**Q：PDF 公式转出来乱了怎么办？**  
用 `--pdf-mode image`（或界面里 PDF 模式选 `image`），把每页当图片保留原版式。这是公式教材在电子墨水屏上最稳妥的方式。

**Q：TXT 目录识别不出来？**  
默认识别 `第一章 …`、`第 1 节`、`序言 / 前言 / 后记`、`Chapter 1` 等标题。如果 TXT 用特殊标题格式，转换后仍会按长文约每 9000 字自动分章（第 1 部分、第 2 部分……），不会失败。

**Q：旧版 `.doc` 转不了？**  
需要本机安装 Microsoft Word 和 `pywin32`（`pip install pywin32`）；或者先在 Word 里“另存为 .docx”再转换。

**Q：封面没有生成？**  
封面依赖 Pillow 和系统里的中文字体（微软雅黑 / 宋体 / 黑体）。缺少时会跳过封面页，正文和目录不受影响。可运行 `pip install Pillow` 安装。

**Q：`.mobi` / `.azw3` 报错但 EPUB 已生成？**  
先单独测试 Calibre：在命令行运行 `ebook-convert --version`；若没找到，在界面“指定路径…”选择 `ebook-convert.exe`。

**Q：可以批量转换吗？**  
可以。界面里一次添加多个文件即可；命令行一次传多个文件。若同一批文件重名（如不同目录下的 `book.pdf` 和 `book.docx`），输出会自动命名为 `book.epub`、`book_2.epub`，不会互相覆盖。

---

## 6. 软件目录结构

```text
Book2Kindle/
├─ 启动 Book2Kindle.bat     # 双击启动图形界面；带参数时走命令行
├─ book2kindle.py           # 图形界面 + 命令行入口
├─ b2k_core.py              # 核心：解析 TXT/DOCX/DOC/PDF/HTML/MD，生成 EPUB，调用 Calibre
├─ requirements.txt         # Python 依赖
├─ config.json              # 可选：保存 Calibre 路径（在界面指定路径后自动生成）
├─ 输出/                    # 默认输出目录（首次转换时自动创建）
└─ 示例/                    # 示例书 TXT 与已生成好的 EPUB / MOBI / AZW3 样例
```

---

## 7. 开发与自测

环境：Windows，`D:\anaconda3\python.exe`（Python 3.14，含 tkinter / Pillow / bs4 / win32com / pymupdf）。  
安装依赖：

```powershell
D:\anaconda3\python.exe -m pip install -r requirements.txt
```

语法检查：

```powershell
D:\anaconda3\python.exe -m py_compile .\b2k_core.py .\book2kindle.py
```

已实测通过的场景：

- TXT：UTF-8、UTF-8-BOM、GB18030、带章节标题、无章节标题长文自动分块；
- Markdown：书名/章节拆分、列表、引用、代码块、表格、图片、链接；
- DOCX：标题、段落、表格、图片、超链接，以及“一级标题当书名 + 二级标题当章”的结构；
- HTML：清洗后正文、图片打包、链接保留；
- PDF：文字重排（有书签 / 无书签靠字号识别标题）、扫描版自动转页面图片、强制图片模式；
- EPUB 校验：`mimetype` 首个且不压缩，全部 XHTML / OPF / NCX 可被 XML 解析器解析，manifest 资源无缺失，封面、目录、图片齐全；
- MOBI / AZW3：用 Calibre 9.21.0 的 `ebook-convert --output-profile kindle_pw3` 生成，示例输出为 `示例书.mobi`（100 KB）和 `示例书.azw3`（103 KB），并用 `ebook-meta` 核对了标题、作者、语言等元数据。

---

## 8. 使用边界

本软件只转换你本机已有的、有权使用的电子书/文档，不提供电子书下载源，也不绕过 DRM。受版权保护的商业电子书（如带 Readium LCP、Adobe DRM、Kindle DRM 的文件）请通过官方渠道获取无 DRM 版本或使用官方阅读应用。