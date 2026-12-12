"""`--demo` 自测模式的演示图片、CSV 与章节文本生成。"""

from __future__ import annotations

import csv

from .config import ReportConfig
from .env import BuildError


def make_demo_sections(cfg: ReportConfig) -> dict:
    demo_dir = cfg.build_dir / "demo"
    demo_dir.mkdir(parents=True, exist_ok=True)
    try:
        from PIL import Image, ImageDraw
    except Exception as exc:
        raise BuildError("--demo 需要 Pillow 生成演示图片，请先安装 pillow") from exc

    specs = [
        ("fig_a.png", (1440, 840), (33, 102, 172)),
        ("fig_b.png", (900, 1600), (178, 66, 22)),
        ("fig_c.png", (1440, 560), (46, 139, 87)),
    ]
    for name, (w, h), col in specs:
        p = demo_dir / name
        if p.exists():
            continue
        img = Image.new("RGB", (w, h), (255, 255, 255))
        dr = ImageDraw.Draw(img)
        dr.rectangle([2, 2, w - 3, h - 3], outline=col, width=3)
        for i in range(8):
            dr.line(
                [(40 + i * (w - 80) // 8, h - 60), (40 + i * (w - 80) // 8, 60 + i * 20)],
                fill=col,
                width=2,
            )
        dr.text((30, 20), f"DEMO {name} {w}x{h}", fill=col)
        img.save(p)

    csv_path = demo_dir / "tab_demo.csv"
    with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
        wr = csv.writer(f)
        wr.writerow(["序号", "区间", "样本数", "平均偏差", "R²"])
        wr.writerow(["1", "<15", "18", "-0.5134", "0.8120"])
        wr.writerow(["2", "15~20", "41", "0.2210", "0.8745"])

    n_pref = f"{cfg.exp_num}-" if cfg.exp_num is not None else ""
    s0 = f"""## 实验目的

1、验证通用实验报告装配流水线：覆盖封面重建、三线表自适应列宽、图片等比缩放与多遍排版自检。

2、确认正文 12pt 宋体、固定 24pt 行距、首行缩进两字符与上标 R² 渲染正常。

## 实验环境与数据集

实验环境为 Python 3 + numpy / pandas / matplotlib / scikit-learn，所有随机过程固定 `random_state=0`。表 {n_pref}1 与图 {n_pref}1 用于演示三线表和宽幅插图效果。

{{{{TAB:{csv_path}|表 {n_pref}1 演示用三线表（含上标 R² 与负号）}}}}

{{{{FIG:{demo_dir / 'fig_a.png'}|图 {n_pref}1 演示用宽幅图片（14.2cm 宽）}}}}
"""
    s1 = f"""## 题目一 演示模块

### 1. 围栏块与竖长图测试

下列等宽代码输出块测试浅灰底纹与单倍行距，图 {n_pref}2 测试竖长图按 19cm 高度上限自动等比缩放，图 {n_pref}3 测试双图叠放共用一个图题。

```text
测试集指标：MAE = 0.2140, RMSE = 0.3012, R2 = 0.8745
```

{{{{FIG:{demo_dir / 'fig_b.png'}|图 {n_pref}2 演示用竖长图片（按 19cm 上限缩放）}}}}

{{{{FIG:{demo_dir / 'fig_a.png'}|{demo_dir / 'fig_c.png'}|图 {n_pref}3 演示用双图叠放共用图题}}}}
"""
    s3 = """## 实验小结

1、整条流水线（母版/独立版式、封面下划线齐平、去空白页、正文与图表装配、PDF 多遍自检）运行正常。

2、无硬编码个人信息与绝对路径，可直接分享给其他同学使用。
"""
    return {
        "intro": (s0, "demo_s0.md"),
        "bodies": [(s1, "demo_s1.md")],
        "summary": (s3, "demo_s3.md"),
    }
