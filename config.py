"""可调参数。改这里就能调整标签外观和打印节奏，不需要动代码逻辑。"""

# ---------- 打印机 ----------
PRINTER_NAME = "PD01"
PRINTER_MAC = ""
MODEL_KEY = "pd01_v5g"          # timiniprint 内 PD01 的型号 key
PAPER_PRESET_KEY = "default_384r"  # 该型号唯一支持的纸张预设

# ---------- 纸张 ----------
PRINT_WIDTH = 384               # 可打印宽度（像素），200dpi 下 ≈48.8mm

# ---------- 字体 ----------
# 按优先级尝试，第一个存在的生效
FONT_CANDIDATES = [
    r"C:\Windows\Fonts\simhei.ttf",   # 黑体，笔画均匀，热敏小字最清晰
    r"C:\Windows\Fonts\msyhbd.ttc",   # 雅黑粗体
    r"C:\Windows\Fonts\simsun.ttc",   # 宋体（兜底）
]
TITLE_SIZE = 20
BODY_SIZE = 17
# 描边加粗：0 = 不加粗。热敏上字偏淡时可调到 0.5~1
STROKE_WIDTH = 0

# ---------- 版式 ----------
MARGIN_X = 8        # 左右边距
MARGIN_TOP = 6      # 上边距
MARGIN_BOTTOM = 8   # 下边距
TITLE_LINE_H = 24   # 标题行高
BODY_LINE_H = 21    # 正文行高
BLOCK_GAP = 4       # 段落之间额外间距
SEP_DASH = (5, 3)   # 分隔线：实线段长 5，空 3

TITLE_TEXT = "监查问题整改提醒"
CHECKBOX_TEXT = "□ 已关闭        □ 需要确认"

# ---------- 打印节奏 ----------
# send_job 不等打印完成（V5G 无完成等待），必须自己补间隔，否则打印机会堵
GAP_SEC = 2.5           # 每张之间等待秒数，实测校准

# 两张标签之间的空白 = 打印机自带 6.1mm + 走纸次数×6.1mm + 像素留白
# 打印机每个 job 结尾固定自带 1 次走纸（6.1mm），无法关闭，这是硬下限。
TEAR_FEED_COUNT = 0     # 额外走纸次数，每次 6.1mm。默认 0 = 只用打印机自带的
TEAR_GAP_MM = 2.5       # 额外像素级留白（毫米）。精细调节用这个，0.5mm 一档

DPI = 200
MM_PER_PX = 25.4 / DPI  # 1 像素 ≈ 0.127mm


def mm_to_px(mm: float) -> int:
    """毫米转像素（200dpi）。"""
    return int(round(mm / MM_PER_PX))


def tear_gap_total_mm(feed_count: int = None, gap_mm: float = None) -> float:
    """两张标签内容之间的总空白（毫米），用于界面显示。"""
    fc = TEAR_FEED_COUNT if feed_count is None else feed_count
    gm = TEAR_GAP_MM if gap_mm is None else gap_mm
    return 6.1 + fc * 6.1 + gm

DENSITY = 3             # 浓度 1~5，≤2 淡 / 3 中 / ≥4 浓
