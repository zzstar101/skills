# 微信公众号文章 HTML 结构笔记

转换器只需要认准几个锚点，其余 `<section>` 嵌套全是排版广告牌，可以直接按块级元素顺序走。

## 关键节点

| 选择器 | 内容 |
|---|---|
| `#activity-name` | 文章标题（可能含前后空白、`&nbsp;`） |
| `#js_name` | 公众号名称 |
| `#publish_time` | `2026年10月29日 20:30` |
| `#js_content` | 正文容器（真正的文章内容） |
| `#js_content img` | 正文图片 |
| `var ct = "1793277039"` | 发布时间戳（`#publish_time` 缺失时的兜底） |

有的导出文件正文外还有 `#js_article`、`.rich_media_area_primary`，不要用它们做根节点——`#js_content` 最稳定。

## 正文的 DOM 形态

- 全是 `<section>` 套 `<section>`，每个都带 `style="..."`，看似有布局，实际上绝大多数是空壳（`box-sizing: border-box;` 之类）。按 `BLOCK_TAGS` 递归即可，遇到块级元素就 flush 成段。
- 真正的多列布局用 `display: flex`（活动预告的 01/02/03/04 卡片）。这些是装饰性的信息卡，转 Word 时按顺序摊平成段落即可，不要试图复刻。
- 背景色块靠 `background-color` 写在内联 style 上；边框靠 `border`、`border-left`。纯文本导出直接忽略。
- `<section>` 里经常有 `<br>` 把一段拆成多行；微信把「END」「编辑 | 姓名」也塞进同一个 `<p>` 用 `<br>` 连接，所以必须按 `<br>` 再切一次。
- `text-align: center` 用来做标题、图片说明、标语；`justify` 是正文默认。

## 图片

- 懒加载：`src` 是 `data:image/svg+xml,...` 占位（1×1），真实地址在 `data-src`（`https://mmbiz.qpic.cn/...`）。
- `data-w` 是**原图**宽度（常 1080），`style="width: 250px !important"` 才是显示宽度。也有 `width: 67%` 表示整栏宽。
- 下载 URL 里 `wx_fmt=png/jpeg/gif/webp`，可据此预判格式；但最可靠的还是用 PIL 打开看 `im.format`。
- 浏览器「保存网页」落到 `_files/` 的文件名是 `640`、`640(1)`、`640(2)`……**没有扩展名**，见 SKILL.md 的「图片处理」。
- 公众号页尾固定有一张 1080×748 的二维码卡片（关注公众号），每篇都有；群二维码卡片更小，出现在部分文章。用 `cv2.QRCodeDetector` 检出即可。
- 常见模板图：`500×1524` 的红色飘带、`1080×29` 的细分割线、`1080×920` 的底部引导图。跨篇 aHash 聚类能一次抓全。

## 文字里的坑

- emoji（📅📍🏫📢）、装饰符号（✦◆★）在 Word 里要么变彩色 emoji 要么变方框，统一按 Unicode 类别剔掉。
- `\u00a0`（不换行空格）、`\u3000`（全角空格）要先归一化，否则首行缩进会看起来怪。
- 标题里常见 `｜`（全角竖线）而不是 `|`；文件名里 `|` 是非法字符，`｜` 没问题。
- 「1 国际大学生创新创业大赛」这种编号，在 HTML 里往往是两个独立的居中段落（大号数字 + 标题），需要合并。

## 调试建议

1. 先只跑一篇（把单个 `.html` 传给 `convert.py`），看 `ok: N image(s), M paragraph(s)`。
2. 图片数不对：打印 `Extractor.display_width()` 的返回值，对照浏览器 DevTools 里的 computed width。
3. 段落缺失：临时关掉 `--keep-decorations` 的反面（即加 `--keep-decorations`）看是过滤规则吃掉了，还是 `walk()` 没走到。
4. 视觉检查：`soffice --headless --convert-to pdf` + `pdftoppm`/PyMuPDF 转 PNG 看版面；LibreOffice 缺中文字体时会用替代字体，行距和换行与 Word 略有差异，属正常。
