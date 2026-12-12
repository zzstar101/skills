"""排版与模板常量定义（纯标准库，不依赖 python-docx）。"""

from __future__ import annotations

FONT_CN = "宋体"
FONT_EN = "Times New Roman"
FONT_MONO = "Consolas"

SZ_BODY_PT = 12.0       # 正文
SZ_H1_PT = 14.0         # 一、实验目的 / 二、实验过程 / 三、实验小结
SZ_H2_PT = 12.0         # ## 二级标题（题目一/环境与数据集）
SZ_H3_PT = 12.0         # ### 三级小标题
SZ_CAPTION_PT = 10.5    # 图题 / 表题
SZ_TABLE_PT = 10.5      # 表格正文
SZ_CODE_PT = 9.0        # 代码/输出围栏块
SZ_COVER_PT = 16.0      # 封面字段

FIG_TARGET_W_CM = 14.2  # 图片目标宽度
FIG_MAX_H_CM = 19.0     # 图片最大高度
CODE_SHADE = "F2F2F2"   # 围栏块浅灰底纹
GROUP_COLS = frozenset({"特征方案", "分组", "方案", "类别", "分群", "模型组", "组别"})
LINE_15 = 1.5           # XML 先写 360 auto，normalize_for_word() 统一固定为 480 twips (24pt)

BIG_TITLES: dict[int, str] = {
    2: "一、实验目的",
    3: "二、实验过程",
    4: "三、实验小结",
}

DEFAULT_COVER_ORDER: list[tuple[str, str]] = [
    ("course", "课程名称"),
    ("major", "专　　业"),
    ("class", "班　　级"),
    ("student_id", "学　　号"),
    ("name", "姓　　名"),
    ("teacher", "指导教师"),
]

DEMO_COVER: dict[str, str] = {
    "course": "机器学习原理与应用",
    "major": "计算机科学与技术",
    "class": "计算机科学与技术 1 班",
    "student_id": "202500000001",
    "name": "张同学",
    "teacher": "李老师",
}

DEFAULT_TABLE_TOTAL_TW = 8522
DEFAULT_TABLE_COLS_TW = [2130, 2130, 1638, 2624]
DEFAULT_MARGIN_LR_CM = 3.175
DEFAULT_MARGIN_TB_CM = 2.54
