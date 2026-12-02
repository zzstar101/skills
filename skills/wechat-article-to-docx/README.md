# 公众号推文 → Word（wechat-article-to-docx）

把浏览器「另存为网页」下来的微信公众号文章批量转成干净的 Word 文档：只保留**标题、正文、正文图片**，丢掉公众号排版的花活（底色块、边框、图标、分割线、二维码卡片、飘带横幅、`END`、编辑署名、机构名/日期页头）。

输出结构：

```text
推文/
├── 10.10 赛事宣讲｜逐梦ICT赛场，竞启数智新程！华为ICT大赛宣讲会等你来！/
│   └── 赛事宣讲｜逐梦ICT赛场，竞启数智新程！华为ICT大赛宣讲会等你来！.docx
├── 10.15 以赛促学，聚力成长｜第十一届华为 ICT 大赛宣讲会圆满举行/
│   └── 以赛促学，聚力成长｜第十一届华为 ICT 大赛宣讲会圆满举行.docx
└── …
```

## 环境依赖

```bash
pip install python-docx beautifulsoup4 lxml Pillow opencv-python
```

- Python 3.9+
- `opencv-python` 只用于识别二维码类装饰图，缺失时该规则自动跳过
- LibreOffice（可选）仅用于导出 PDF/PNG 做版面预览

## 快速开始

```bash
# 整个目录批量转换（每篇一个 .html + 同名 _files/）
python3 scripts/convert.py ~/Developer/work/推文

# 单篇
python3 scripts/convert.py ~/Download/某篇推文.html

# 自定义输出位置
python3 scripts/convert.py ~/Download/推文 -o ~/Desktop/out
```

转换完成后跑一遍校验，确认 Word 不会报「文件已损坏」：

```bash
python3 scripts/verify_docx.py ~/Developer/work/推文
```

输出 `7/7 file(s) passed` 即可交付。

## 常用参数

| 参数 | 默认值 | 说明 |
| --- | --- | --- |
| `--folder-format` | `{date} {title}` | 文件夹命名，`{date}`=`10.29`、`{date_full}`=`2026-10-29`、`{year}`、`{title}`；改成 `{title}` 可去掉日期 |
| `--title-font` | `黑体` | 标题中文字体 |
| `--body-font` | `方正仿宋_GB2312` | 正文中文字体 |
| `--latin-font` | `Times New Roman` | 西文字体 |
| `--title-size` | `18` | 标题字号（pt），18pt≈小二 |
| `--body-size` | `12` | 正文字号（pt），12pt≈小四 |
| `--line-spacing` | `1.5` | 正文行距倍数 |
| `--indent-chars` | `2` | 首行缩进字符数 |
| `--margin-cm` | `2.54` | 页边距（cm） |
| `--keep-decorations` | 关 | 保留装饰性图片（调试用，正常转换不要开） |

## 排版默认值

- 标题：黑体 小二，居中，段前 0，段后 12pt
- 正文：方正仿宋_GB2312 小四，两端对齐，首行缩进 2 字，1.5 倍行距
- 图片：居中，最大宽 17.2cm（版心），最大高约 19.3cm

## 常见问题

**转换出来的 docx 打不开、提示「文件已损坏」？**
浏览器保存的 `_files/` 图片文件常常没有扩展名（`640`、`640(1)`…）。脚本会按图片真实格式重命名后再嵌入；如果你是拿旧版本生成的文档，重新跑一遍 `convert.py` 并用 `verify_docx.py` 校验即可。

**图片少了？**
正文里的图标、分割线、二维码卡片、飘带横幅会被判定为装饰图并丢弃（显示宽度 <120px、宽高比 >4.2、渲染高度 <100px，或全篇/跨篇重复出现的模板图）。想确认某张图是不是被误杀，加 `--keep-decorations` 再跑一次对比。

**下载图片报 SSL 证书错误？**
微信图片 CDN 的证书链在部分环境校验失败，脚本已内置放宽校验的下载器；若仍失败，检查网络代理是否拦截了 `mmbiz.qpic.cn`。

## 文件说明

| 文件 | 作用 |
| --- | --- |
| `scripts/convert.py` | 转换主程序（自包含，可单独拷走使用） |
| `scripts/verify_docx.py` | 交付前校验：ZIP 完整性、图片扩展名与真实格式、关系目标、Content_Types、控制字符 |
| `references/wechat-markup.md` | 微信正文 DOM 结构、懒加载图片、CSS 宽度等细节笔记 |

## License

MIT
