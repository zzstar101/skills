---
name: wechat-article-to-docx
license: MIT
compatibility: >-
  Requires Python 3.9+ with python-docx, beautifulsoup4, lxml, Pillow and
  opencv-python (pip install python-docx beautifulsoup4 lxml Pillow opencv-python).
  LibreOffice is optional, only for PDF/PNG preview checks.
description: 把保存下来的微信公众号推文（.html 网页 + 同名 _files 图片目录）转成干净的 Word .docx：每篇按「月.日 + 标题」新建文件夹（如 10.29 竞赛赋能成长…），只保留标题、正文和图片，去掉公众号排版装饰（底色、边框、图标、分割线、二维码卡片、飘带横幅、END、署名行、机构名/日期页头），正文用 方正仿宋_GB2312 小四、标题 黑体 小二、1.5 倍行距、首行缩进两字。Use this skill whenever the user asks to convert 推文 / 公众号文章 / 微信文章 / 公众号推文 into Word、docx、文档, to batch-convert a folder of saved WeChat article pages, or to turn exported WeChat content into a printable manuscript — even if they do not mention Word or this skill by name.
---

# 公众号推文 → Word

把一个目录里保存的微信公众号文章（每篇一个 `.html` + 同名 `_files/`）批量转成 Word，一篇一个文件夹，文件夹名 = `月.日 标题`（如 `10.29 竞赛赋能成长…`，月日不补零），里面放 `标题.docx`。

## 输入长什么样

浏览器「另存为网页（完整）」或公众号导出工具保存的结果：

```
某篇推文标题.html
某篇推文标题_files/        # 图片，文件名常常是 640、640(1)、640(2)… 没有扩展名
```

正文在 `#js_content`，标题在 `#activity-name`，公众号名在 `#js_name`，发布时间在 `#publish_time`（没有时用页面里的 `var ct = "<unix 时间戳>"`）。`data-src` 里才是图片真实地址（`src` 是 1×1 的 svg 占位图）。

## 一键转换

```bash
python3 ~/.dsh/skills/wechat-article-to-docx/scripts/convert.py <目录或html> [-o 输出目录]
```

例：

```bash
python3 ~/.dsh/skills/wechat-article-to-docx/scripts/convert.py ~/Developer/work/推文
```

依赖：`python-docx`、`beautifulsoup4`、`lxml`、`Pillow`；`opencv-python` 可选（用于识别二维码卡片，没有就少一条过滤规则，不影响转换）。

## 输出结构

```
<输出目录>/
└── 2026-10-29 竞赛赋能成长 科创筑梦未来｜数智产业学院科创竞赛专项宣讲会走进班级/
    └── 竞赛赋能成长 科创筑梦未来｜数智产业学院科创竞赛专项宣讲会走进班级.docx
```

- 文件夹名格式由 `--folder-format` 控制，默认 `"{date} {title}"`，其中 `{date}` = `10.29`（月.日，不补零），`{date_full}` = `2026-10-29`，`{year}` = `2026`；改成 `"{title}"` 就去掉日期。
- 文件名里的 `/` 会变成全角 `／`，`:` 变成 `：`，其余 Windows 非法字符直接删掉。
- 同名文件夹已存在时复用并覆盖 docx，可反复重跑。

## 保留什么、丢什么

只留**标题 + 正文段落 + 正文照片**。下面这些属于公众号排版装饰，在 Word 里既不好看也占地方，一律丢掉：

| 丢掉 | 判定方式 |
|---|---|
| 底色块、边框、flex 多列、行内底色 | 完全不读取颜色/边框，只按块级元素顺序出段落 |
| 小图标、项目符号图、1px 占位 | 显示宽 < 120px，或渲染高 < 100px |
| 长条分割线、飘带横幅 | 宽高比 > 4.2 |
| 公众号二维码卡片、群二维码 | `cv2.QRCodeDetector` 检测到二维码（`has_qr`） |
| 多篇共用的页尾模板图（关注卡片等） | 8×8 感知哈希跨篇聚类，同图出现在 ≥2 篇即判为模板 |
| `END` / `—— END ——` / `◆◆◆` | `is_decoration`，含去掉装饰符后只剩 END 的情况 |
| `编辑 / 排版 / 初审 / 终审 / 供图 … \| 姓名` | `CREDIT_RE`，文章任意位置 |
| 页首机构名行、日期行、重复的副标题 | 仅前 10 段：机构词 + ≤25 字 + 无标点；`2026年10月29日` 这类；或居中且是标题子串 |
| 重复出现的品牌标语（如「一日三餐 · 益食安康」） | 居中、≤20 字、无数字、出现 ≥2 次且含 `·`/`｜` |
| emoji、✦◆★ 等符号 | Unicode 类别 So/Sk/Cf 直接剔除，行首行尾的装饰符再 trim |

用户如果说「装饰性的东西全部不要」，上面这套就是默认行为；要保留原样排版请加 `--keep-decorations`。

## 排版默认值

| 元素 | 默认 | 参数 |
|---|---|---|
| 标题 | 黑体 小二（18pt）居中，段后 18pt，固定行距 | `--title-font` `--title-size` |
| 正文 | 方正仿宋_GB2312 小四（12pt） | `--body-font` `--body-size` |
| 西文 | Times New Roman | `--latin-font` |
| 行距 | 1.5 倍 | `--line-spacing` |
| 首行缩进 | 2 字符（24pt，**不用** `first_line_indent=Pt(2)` 那种 2pt 的坑） | `--indent-chars` |
| 页边距 | 上下左右 1.9cm，A4 | `--margin-cm` |
| 图片 | 居中，宽度按 HTML 里 CSS 的 `width: Npx`，最大 650px，最大高度约 19.3cm（`content_h_px*0.92`） | 见 `Cfg` |

标题行距用**固定值** `title_size*1.44`，不要用倍数：本机没有 黑体 时会回退到别的字体，倍数行距会把两行标题拉得很开。

## 图片处理（最容易翻车的地方）

1. **优先用本地 `_files/` 副本**（`src` 指向的真实文件），没有才按 `data-src` 下载。
2. **扩展名必须和真实格式一致**。浏览器保存的 `_files/640`、`_files/640(1)` 没有扩展名，python-docx 会生成 `word/media/image1.` 这种空扩展名部件，**Word 直接报「文件已损坏，无法打开」**（LibreOffice 却能打开，预览时发现不了）。`ImageStore.normalize()` 会按 PIL 实际格式复制/转存成 `.png/.jpg/.gif/.bmp/.tiff`。
3. WebP 一律转 PNG（python-docx 不支持 WebP）。
4. 下载 `mmbiz.qpic.cn` 时 Python 默认证书校验会报 `self-signed certificate in certificate chain`，`ImageStore.download()` 里已放开校验。
5. 显示宽度取 CSS 的 `width: Npx`（往上找 3 层祖先，排除 `max-width`）；`data-w` 是原图固有宽度，不能当显示宽度用。

## 交付前必须校验

```bash
python3 ~/.dsh/skills/wechat-article-to-docx/scripts/verify_docx.py <输出目录>
```

它会逐篇检查：ZIP 完整性、`word/media/*` 扩展名与真实格式是否一致、关系目标是否存在、`[Content_Types].xml` 是否覆盖所有部件、正文里有没有控制字符。全部 `ok` 再交付——**不要只靠 LibreOffice 能打开就判断没问题**，上面那个空扩展名的 bug 就是这样漏过去的。

再补一条内容核对（可选但推荐）：把 `#js_content` 的文本去空白后，逐段在 docx 段落里按顺序查找，确认「0 缺失 0 多余」；图片数对比源 `<img>` 数（会因装饰过滤而减少，减少的都应是图标/二维码/长条）。

## 常见问题

| 现象 | 原因 / 处理 |
|---|---|
| Word 提示文件损坏 | 图片部件扩展名为空或错；跑一遍 `verify_docx.py`，确认 `normalize()` 生效 |
| 转换后图片很少 | 多半是 `display_width` 读到祖先的 `max-width`；检查正则的负向断言 |
| 正文整段丢失 | 段落被误判成 meta/机构行；只有前 10 段参与该判断，必要时把 `ORG_HINT` 或 `is_meta_line` 放宽 |
| 标题两行间距很大 | 标题用了倍数行距 + 字体回退；改固定行距 |
| `cv2` 导入失败 | 可选依赖，缺了只是二维码卡片不能自动识别；可退回 aHash 跨篇聚类 |
| 图片下载失败 | 该图可能已过期或被防盗链；跳过即可，日志里会有 `! picture failed` |
| 文件名太长 | macOS 单个文件名上限 255 字节，中文标题约 85 字；必要时截断标题 |

## 改这个 skill 的方式

规则都集中在 `scripts/convert.py` 的 `Cfg`（字体、字号、行距、阈值、文件夹命名）和 `Extractor`（文本/图片过滤）里。用户提新要求时优先改这两处参数或加一条判定，不要写一次性的后处理脚本——否则下一批文章又要重来一遍。

遇到不认识的版式（图片宽度读不对、段落莫名消失、图片下载失败）时，先看 `references/wechat-markup.md`：里面记了微信正文的 DOM 形态、图片 URL 规律和各处容易踩的坑。
