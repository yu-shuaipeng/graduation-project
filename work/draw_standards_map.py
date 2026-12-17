from pathlib import Path

from PIL import Image, ImageDraw, ImageFont


ROOT = Path(r"C:\Users\Administrator\Desktop\毕设")
OUTPUT = ROOT / "机动车年检标准关系图.png"

W, H = 3200, 1650
WHITE = "#FFFFFF"
INK = "#1F2937"
GRAY = "#66737F"
LINE = "#D8DEE5"
BLUE = "#315E7D"
LIGHT_BLUE = "#EEF4F7"
ORANGE = "#B66A2B"
LIGHT_ORANGE = "#FBF2E9"
GREEN = "#2F7658"
LIGHT_GREEN = "#ECF5F0"

REG = r"C:\Windows\Fonts\msyh.ttc"
BOLD = r"C:\Windows\Fonts\msyhbd.ttc"


def font(size, bold=False):
    return ImageFont.truetype(BOLD if bold else REG, size)


image = Image.new("RGB", (W, H), WHITE)
draw = ImageDraw.Draw(image)


def card(box, fill=WHITE, outline=LINE, width=3, radius=20):
    x, y, w, h = box
    draw.rounded_rectangle(
        (x, y, x + w, y + h),
        radius=radius,
        fill=fill,
        outline=outline,
        width=width,
    )


def center(box, text, text_font, fill=INK, spacing=9):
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
    if abs(x2 - x1) >= abs(y2 - y1):
        direction = 1 if x2 > x1 else -1
        draw.polygon(
            [(x2, y2), (x2 - 16 * direction, y2 - 9), (x2 - 16 * direction, y2 + 9)],
            fill=color,
        )
    else:
        direction = 1 if y2 > y1 else -1
        draw.polygon(
            [(x2, y2), (x2 - 9, y2 - 16 * direction), (x2 + 9, y2 - 16 * direction)],
            fill=color,
        )


def standard_card(box, code, title, role, accent, fill, badge=None):
    x, y, w, h = box
    card(box, fill=fill, outline=accent, width=3)
    draw.text((x + 28, y + 24), code, font=font(30, True), fill=accent)
    if badge:
        badge_width = draw.textbbox((0, 0), badge, font=font(20, True))[2] + 36
        badge_box = (x + w - badge_width - 25, y + 24, badge_width, 40)
        card(badge_box, fill=WHITE, outline=accent, width=2, radius=12)
        center(badge_box, badge, font(20, True), accent, spacing=0)
    draw.text((x + 28, y + 78), title, font=font(34, True), fill=INK)
    draw.multiline_text(
        (x + 28, y + 140),
        role,
        font=font(24),
        fill=GRAY,
        spacing=11,
    )


def heading(x, y, number, text, color):
    draw.text((x, y), number, font=font(27, True), fill=color)
    draw.text((x + 58, y - 5), text, font=font(34, True), fill=INK)
    draw.line((x, y + 52, x + 980, y + 52), fill=LINE, width=2)


# Header
draw.text((110, 55), "机动车年检标准关系图", font=font(62, True), fill=INK)
draw.line((110, 170, W - 110, 170), fill=LINE, width=2)

# Section headings
heading(110, 210, "01", "安全通用要求", BLUE)
heading(1120, 210, "02", "燃油车排放要求", ORANGE)
heading(2180, 210, "03", "新能源专项要求", GREEN)

# Safety lane
standard_card(
    (110, 320, 900, 285),
    "GB 7258-2017",
    "机动车运行安全技术条件",
    "安全类基准底线：提供制动、灯光、底盘等\n安全项目的基本要求和判定限值",
    BLUE,
    LIGHT_BLUE,
    "强制性",
)
standard_card(
    (110, 690, 900, 300),
    "GB 38900-2020",
    "机动车安全技术检验项目和方法",
    "安全检验主流程：规定检验项目、操作方法、\n结果判定和报告表单；限值主要引用 GB 7258",
    BLUE,
    WHITE,
    "强制性",
)
arrow(560, 610, 560, 680, BLUE, 4)
draw.text((582, 625), "提供判定阈值", font=font(22, True), fill=BLUE)

# Emission lane
standard_card(
    (1120, 320, 980, 285),
    "GB 18285-2018",
    "汽油车污染物排放限值及测量方法",
    "用于汽油车排放检验；规定双怠速法、\n简易工况法、OBD 检查及排放判定要求",
    ORANGE,
    LIGHT_ORANGE,
    "强制性",
)
standard_card(
    (1120, 690, 980, 300),
    "GB 3847-2018",
    "柴油车污染物排放限值及测量方法",
    "用于柴油车排放检验；规定自由加速法、\n加载减速法、烟度与 NOx 判定要求",
    ORANGE,
    WHITE,
    "强制性",
)

# New energy lane
standard_card(
    (2180, 320, 910, 670),
    "GB/T 44500-2024",
    "新能源汽车运行安全性能检验规程",
    "新能源专项补充：检验动力蓄电池、驱动电机、\n电控系统和电气安全等项目，并提供报告式样。\n\n"
    "与 GB 38900 的安全检验共同构成新能源汽车\n完整检验内容；是否纳入当地年检必检项目，\n"
    "以主管部门规定为准。",
    GREEN,
    LIGHT_GREEN,
    "推荐性",
)

# Application composition
card((110, 1060, 2980, 520), fill="#FAFBFC", outline=LINE, width=2, radius=24)
draw.text((150, 1098), "不同类型车年检标准", font=font(34, True), fill=INK)
draw.text(
    (2980, 1104),
    "统一映射到项目、限值、判定与证据链",
    font=font(23),
    fill=GRAY,
    anchor="ra",
)
draw.line((150, 1160, 3050, 1160), fill=LINE, width=2)

rows = [
    ("汽油车", "GB 38900\n安全检验", "GB 18285\n排放检验", ORANGE),
    ("柴油车", "GB 38900\n安全检验", "GB 3847\n排放检验", ORANGE),
    ("纯电车", "GB 38900\n安全检验", "GB/T 44500\n专项补充", GREEN),
]
row_ys = [1195, 1295, 1395]
for (vehicle, safety, special, accent), y in zip(rows, row_ys):
    card((155, y, 250, 75), fill=WHITE, outline=accent, width=2, radius=14)
    center((155, y, 250, 75), vehicle, font(27, True), accent, spacing=0)
    card((520, y, 520, 75), fill=WHITE, outline=BLUE, width=2, radius=14)
    center((520, y, 520, 75), safety, font(24, True), INK, spacing=4)
    draw.text((1070, y + 12), "+", font=font(38, True), fill=GRAY)
    card((1120, y, 600, 75), fill=WHITE, outline=accent, width=2, radius=14)
    center((1120, y, 600, 75), special, font(24, True), INK, spacing=4)
    arrow(1760, y + 37, 1910, y + 37, GRAY, 3)
    card((1925, y, 1090, 75), fill=WHITE, outline=LINE, width=2, radius=14)
    center(
        (1925, y, 1090, 75),
        "提取项目 → 匹配限值 → 规则判定 → 生成证据化解读",
        font(23, True),
        GRAY,
        spacing=0,
    )

image.save(OUTPUT, quality=96)
print(OUTPUT)
