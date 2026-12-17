from pathlib import Path

from PIL import Image, ImageDraw, ImageFont


ROOT = Path(r"C:\Users\Administrator\Desktop\毕设")
OUTPUT = ROOT / "智能解读系统流程图.png"

W, H = 3200, 820
WHITE = "#FFFFFF"
INK = "#1F2937"
GRAY = "#66737F"
LINE = "#D7DEE5"
BLUE = "#315F82"
LIGHT_BLUE = "#EEF4F7"
ORANGE = "#B66A2B"
LIGHT_ORANGE = "#FBF2E9"
GREEN = "#2D7658"
LIGHT_GREEN = "#ECF5F0"
RED = "#B7443A"

REG = r"C:\Windows\Fonts\msyh.ttc"
BOLD = r"C:\Windows\Fonts\msyhbd.ttc"


def font(size, bold=False):
    return ImageFont.truetype(BOLD if bold else REG, size)


image = Image.new("RGB", (W, H), WHITE)
draw = ImageDraw.Draw(image)


def rounded(box, fill=WHITE, outline=LINE, width=3, radius=20):
    x, y, w, h = box
    draw.rounded_rectangle(
        (x, y, x + w, y + h),
        radius=radius,
        fill=fill,
        outline=outline,
        width=width,
    )


def center(box, text, text_font, fill=INK, spacing=8):
    x, y, w, h = box
    draw.multiline_text(
        (x + w / 2, y + h / 2),
        text,
        font=text_font,
        fill=fill,
        anchor="mm",
        align="center",
        spacing=spacing,
    )


def arrow(x1, y1, x2, y2, color=BLUE, width=4):
    draw.line((x1, y1, x2, y2), fill=color, width=width)
    direction = 1 if x2 > x1 else -1
    draw.polygon(
        [(x2, y2), (x2 - 16 * direction, y2 - 9), (x2 - 16 * direction, y2 + 9)],
        fill=color,
    )


def step(box, number, title, detail, accent=BLUE, fill=WHITE):
    x, y, w, h = box
    rounded(box, fill=fill, outline=accent, width=3)
    draw.ellipse((x + 22, y + 22, x + 64, y + 64), outline=accent, width=3)
    center((x + 22, y + 22, 42, 42), str(number), font(24, True), accent, spacing=0)
    draw.text((x + 80, y + 24), title, font=font(31, True), fill=accent)
    center((x + 18, y + 92, w - 36, 115), detail, font(24), GRAY, spacing=10)


# Header
draw.text((110, 55), "年检报告智能解读系统流程图", font=font(60, True), fill=INK)
draw.line((110, 165, W - 110, 165), fill=LINE, width=2)

# Layered design
for x1, x2, label in (
    (110, 1510, "感知层"),
    (1550, 1990, "结构化层"),
    (2030, 2950, "认知层"),
):
    center((x1, 190, x2 - x1, 45), label, font(25, True), BLUE, spacing=0)
    draw.line((x1, 240, x2, 240), fill=BLUE, width=3)

# Main path
y = 275
w = 440
h = 245
xs = [110, 590, 1070, 1550, 2030, 2510]
steps = [
    ("上传报告", "PDF、JPG、PNG\n报告文件"),
    ("文档解析", "旋转校正\n版面分析"),
    ("表格识别", "PaddleOCR / TATR + OCR\n单元格文本、坐标、置信度"),
    ("结构化数据", "字段映射与校验\n低置信度确认"),
    ("判定与解释", "规则判定 + 条款检索\n大模型生成通俗解释"),
    ("证据校验", "核对数值、引用\n和全部不合格项"),
]

for i, ((title, detail), x) in enumerate(zip(steps, xs), start=1):
    accent = GREEN if i == 6 else BLUE
    fill = LIGHT_GREEN if i == 6 else WHITE
    step((x, y, w, h), i, title, detail, accent, fill)

for left, right in zip(xs[:-1], xs[1:]):
    arrow(left + w + 6, y + h / 2, right - 8, y + h / 2)

# Low-confidence branch
branch_x = xs[3] + w / 2
draw.line((branch_x, y + h, branch_x, 585), fill=ORANGE, width=3)
draw.polygon([(branch_x, 602), (branch_x - 9, 579), (branch_x + 9, 579)], fill=ORANGE)
rounded((branch_x - 260, 610, 520, 70), fill=LIGHT_ORANGE, outline=ORANGE, width=2, radius=16)
center(
    (branch_x - 260, 610, 520, 70),
    "低置信度 → 多模态复核 / 人工确认",
    font(23, True),
    ORANGE,
    spacing=0,
)

# Validation branches
check_x = xs[5] + w / 2
draw.line((check_x, y + h, check_x, 585), fill=GREEN, width=3)
draw.polygon([(check_x, 602), (check_x - 9, 579), (check_x + 9, 579)], fill=GREEN)
rounded((check_x - 250, 610, 500, 70), fill=LIGHT_GREEN, outline=GREEN, width=2, radius=16)
center(
    (check_x - 250, 610, 500, 70),
    "通过 → 输出解读；失败 → 重试或拒答",
    font(23, True),
    GREEN,
    spacing=0,
)

image.save(OUTPUT, quality=96)
print(OUTPUT)
