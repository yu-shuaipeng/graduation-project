from pathlib import Path

from PIL import Image, ImageDraw, ImageFont


ROOT = Path(r"C:\Users\Administrator\Desktop\毕设")
OUTPUT = ROOT / "机动车年检流程图.png"

W, H = 3000, 1500
WHITE = "#FFFFFF"
INK = "#1F2937"
GRAY = "#6B7280"
LIGHT = "#D8DEE6"
BLUE = "#2F5D7E"
GREEN = "#287A59"
RED = "#B7443A"

REG = r"C:\Windows\Fonts\msyh.ttc"
BOLD = r"C:\Windows\Fonts\msyhbd.ttc"


def font(size: int, bold: bool = False):
    return ImageFont.truetype(BOLD if bold else REG, size)


image = Image.new("RGB", (W, H), WHITE)
draw = ImageDraw.Draw(image)


def text_center(box, value, text_font, fill=INK, spacing=8):
    x, y, w, h = box
    draw.multiline_text(
        (x + w / 2, y + h / 2),
        value,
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
            [(x2, y2), (x2 - 15 * direction, y2 - 9), (x2 - 15 * direction, y2 + 9)],
            fill=color,
        )
    else:
        direction = 1 if y2 > y1 else -1
        draw.polygon(
            [(x2, y2), (x2 - 9, y2 - 15 * direction), (x2 + 9, y2 - 15 * direction)],
            fill=color,
        )


def node(box, number, title, detail, accent=BLUE):
    x, y, w, h = box
    draw.rounded_rectangle(
        (x, y, x + w, y + h),
        radius=18,
        fill=WHITE,
        outline=LIGHT,
        width=3,
    )
    draw.ellipse((x + 22, y + 22, x + 64, y + 64), outline=accent, width=3)
    text_center((x + 22, y + 22, 42, 42), str(number), font(24, True), accent, spacing=0)
    draw.text((x + 82, y + 25), title, font=font(33, True), fill=INK)
    draw.multiline_text(
        (x + w / 2, y + 122),
        detail,
        font=font(24),
        fill=GRAY,
        anchor="mm",
        align="center",
        spacing=10,
    )


def section_header(y, index, label, note):
    draw.text((120, y), index, font=font(30, True), fill=BLUE)
    draw.text((185, y - 4), label, font=font(36, True), fill=INK)
    if note:
        draw.text((W - 120, y + 8), note, font=font(24), fill=GRAY, anchor="ra")
    draw.line((120, y + 58, W - 120, y + 58), fill=LIGHT, width=2)


def failure_note(cx, start_y, end_y, label, title, detail):
    draw.line((cx, start_y, cx, end_y), fill=RED, width=4)
    draw.polygon([(cx, end_y + 18), (cx - 9, end_y - 5), (cx + 9, end_y - 5)], fill=RED)
    draw.text((cx + 15, start_y + 9), label, font=font(21, True), fill=RED)
    draw.text((cx, end_y + 45), title, font=font(26, True), fill=RED, anchor="ma")
    draw.text((cx, end_y + 85), detail, font=font(22), fill=GRAY, anchor="ma")


# Header
draw.text((120, 62), "机动车上线年检流程图", font=font(64, True), fill=INK)
draw.line((120, 170, W - 120, 170), fill=LIGHT, width=2)

# Fuel vehicle path
section_header(205, "01", "燃油车完整流程", "")

fuel_y = 292
fuel_w = 330
fuel_h = 178
fuel_xs = [120, 510, 900, 1290, 1680, 2070, 2460]
fuel_nodes = [
    ("进站登记", "受理登记、提交行驶证\n登记信息并缴费"),
    ("外观查验", "核对车架号、车身、轮胎\n灯光和三角牌"),
    ("OBD 检测", "读取故障码\n检查排放就绪状态"),
    ("尾气排放检测", "上架采集尾气数据\n核验排放是否达标"),
    ("安全技术检测", "制动、灯光、底盘\n侧滑等项目"),
    ("总检审核", "项目数据上传系统\n后台审核"),
    ("核发标志", "生成电子年检标\n可在 12123 查看"),
]

for index, ((title, detail), x) in enumerate(zip(fuel_nodes, fuel_xs), start=1):
    node(
        (x, fuel_y, fuel_w, fuel_h),
        index,
        title,
        detail,
        GREEN if index == 7 else BLUE,
    )

for left, right in zip(fuel_xs[:-1], fuel_xs[1:]):
    arrow(left + fuel_w + 8, fuel_y + fuel_h / 2, right - 8, fuel_y + fuel_h / 2)

obd_cx = fuel_xs[2] + fuel_w / 2
review_cx = fuel_xs[5] + fuel_w / 2
failure_note(obd_cx, fuel_y + fuel_h, 560, "异常", "直接判不合格", "故障灯常亮或存在排放故障码")
failure_note(review_cx, fuel_y + fuel_h, 560, "未通过", "维修后重新检测", "总检存在不合格项目")

# Electric vehicle path
section_header(735, "02", "纯电车完整流程", "")

ev_y = 822
ev_w = 430
ev_h = 178
ev_xs = [120, 665, 1210, 1755, 2300]
ev_nodes = [
    ("进站登记", "提交行驶证\n登记车辆信息并缴费"),
    ("外观查验", "核对车架号、车身\n轮胎、灯光和三角牌"),
    ("三电专项检测", "高压绝缘、动力电池\n驱动电机与电机电控"),
    ("安全技术检测", "制动、灯光、底盘\n侧滑等项目"),
    ("审核出标", "后台审核并生成\n电子年检标"),
]

for index, ((title, detail), x) in enumerate(zip(ev_nodes, ev_xs), start=1):
    node(
        (x, ev_y, ev_w, ev_h),
        index,
        title,
        detail,
        GREEN if index == 5 else BLUE,
    )

for left, right in zip(ev_xs[:-1], ev_xs[1:]):
    arrow(left + ev_w + 10, ev_y + ev_h / 2, right - 10, ev_y + ev_h / 2)

# Footer
draw.line((120, 1160, W - 120, 1160), fill=LIGHT, width=2)
draw.text(
    (120, 1192),
    "燃油车：登记 → 外观 → OBD → 尾气 → 安全检测 → 总检 → 电子年检标",
    font=font(27),
    fill=INK,
)
draw.text(
    (120, 1245),
    "纯电车：登记 → 外观 → 三电专项检测 → 安全检测 → 审核出标",
    font=font(27),
    fill=INK,
)
draw.text(
    (120, 1395),
    "说明：具体检测顺序、项目及复检要求以当地机动车检验主管部门和检测站规定为准。",
    font=font(22),
    fill=GRAY,
)

image.save(OUTPUT, quality=96)
print(OUTPUT)
