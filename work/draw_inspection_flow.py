from pathlib import Path

from PIL import Image, ImageDraw, ImageFont


ROOT = Path(r"C:\Users\Administrator\Desktop\毕设")
OUTPUT = ROOT / "机动车年检流程图.png"

W, H = 3000, 1750
BG = "#F5F8FB"
NAVY = "#173A5E"
BLUE = "#2E628A"
LIGHT_BLUE = "#EAF2F8"
ORANGE = "#D97724"
LIGHT_ORANGE = "#FFF1E3"
RED = "#B8443A"
LIGHT_RED = "#FBE9E7"
GREEN = "#2D7A58"
LIGHT_GREEN = "#E7F4EE"
GRAY = "#566777"
LIGHT_GRAY = "#E2E9EF"
WHITE = "#FFFFFF"

FONT_REG = r"C:\Windows\Fonts\msyh.ttc"
FONT_BOLD = r"C:\Windows\Fonts\msyhbd.ttc"


def font(size, bold=False):
    return ImageFont.truetype(FONT_BOLD if bold else FONT_REG, size)


image = Image.new("RGB", (W, H), BG)
draw = ImageDraw.Draw(image)


def center_text(box, text, text_font, fill=NAVY, spacing=8):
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


def rounded(box, fill, outline, width=3, radius=24):
    x, y, w, h = box
    draw.rounded_rectangle(
        (x, y, x + w, y + h),
        radius=radius,
        fill=fill,
        outline=outline,
        width=width,
    )


def arrow(x1, y1, x2, y2, color=BLUE, width=5, head=18):
    draw.line((x1, y1, x2, y2), fill=color, width=width)
    if abs(x2 - x1) >= abs(y2 - y1):
        direction = 1 if x2 > x1 else -1
        draw.polygon(
            [
                (x2, y2),
                (x2 - direction * head, y2 - head * 0.58),
                (x2 - direction * head, y2 + head * 0.58),
            ],
            fill=color,
        )
    else:
        direction = 1 if y2 > y1 else -1
        draw.polygon(
            [
                (x2, y2),
                (x2 - head * 0.58, y2 - direction * head),
                (x2 + head * 0.58, y2 - direction * head),
            ],
            fill=color,
        )


def process_node(box, number, title, description, fill=WHITE, border=BLUE, title_color=NAVY):
    x, y, w, h = box
    rounded((x + 8, y + 10, w, h), "#DCE5EC", "#DCE5EC", width=0, radius=25)
    rounded((x, y, w, h), fill, border, width=4, radius=25)
    draw.ellipse((x + 22, y + 20, x + 70, y + 68), fill=ORANGE if border != GREEN else GREEN)
    center_text((x + 22, y + 20, 48, 48), str(number), font(26, True), WHITE, spacing=0)
    draw.text((x + 86, y + 24), title, font=font(38, True), fill=title_color)
    draw.multiline_text(
        (x + w / 2, y + 118),
        description,
        font=font(28),
        fill=GRAY,
        anchor="mm",
        align="center",
        spacing=10,
    )


def lane_label(box, text, fill):
    x, y, w, h = box
    rounded((x, y, w, h), fill, fill, width=0, radius=20)
    center_text((x, y, w, h), text, font(27, True), WHITE, spacing=0)


def decision_tag(box, text):
    x, y, w, h = box
    rounded((x, y, w, h), LIGHT_ORANGE, ORANGE, width=3, radius=16)
    center_text((x, y, w, h), text, font(23, True), ORANGE, spacing=0)


# Header
draw.text((92, 52), "机动车上线年检流程图", font=font(68, True), fill=NAVY)
draw.text((95, 132), "燃油车完整流程与纯电动车精简流程", font=font(30), fill=GRAY)
draw.line((95, 178, 2905, 178), fill="#C9D6E1", width=3)

# Fuel vehicle lane
rounded((70, 205, 2860, 600), WHITE, "#D7E1E9", width=3, radius=32)
lane_label((100, 227, 240, 54), "燃油车", NAVY)
draw.text((370, 232), "完整检测路径", font=font(31, True), fill=NAVY)
decision_tag((2480, 230, 400, 48), "OBD 为燃油车必查项目")

fuel_y = 315
fuel_w = 346
fuel_h = 202
fuel_xs = [105, 500, 895, 1290, 1685, 2080, 2475]
fuel_nodes = [
    ("进站登记", "窗口或扫码登记\n提交行驶证并缴费"),
    ("外观查验", "核对车架号、车身颜色\n轮胎、灯光、三角牌等"),
    ("OBD 检测", "读取故障码、排放就绪状态\n故障灯与排放故障码必查"),
    ("尾气排放检测", "车辆上架采集尾气数据\n核验排放是否达标"),
    ("安全技术检测", "制动、灯光强度\n底盘、侧滑等项目"),
    ("总检审核", "全部项目数据上传系统\n后台审核"),
    ("核发标志", "审核通过后生成电子年检标\n可在 12123 查看"),
]

for i, ((title, desc), x) in enumerate(zip(fuel_nodes, fuel_xs), start=1):
    fill = LIGHT_GREEN if i == 7 else WHITE
    border = GREEN if i == 7 else BLUE
    process_node((x, fuel_y, fuel_w, fuel_h), i, title, desc, fill=fill, border=border,
                 title_color=GREEN if i == 7 else NAVY)

for left, right in zip(fuel_xs[:-1], fuel_xs[1:]):
    arrow(left + fuel_w + 5, fuel_y + fuel_h / 2, right - 10, fuel_y + fuel_h / 2, BLUE, 5, 16)

# OBD failure branch
obd_center = fuel_xs[2] + fuel_w / 2
draw.line((obd_center, fuel_y + fuel_h, obd_center, 585), fill=RED, width=5)
draw.polygon(
    [(obd_center, 608), (obd_center - 15, 580), (obd_center + 15, 580)],
    fill=RED,
)
rounded((obd_center - 195, 580, 390, 112), LIGHT_RED, RED, width=4, radius=20)
center_text(
    (obd_center - 195, 580, 390, 112),
    "不合格，停止后续检测\n故障灯常亮 / 存在排放故障码",
    font(25, True),
    RED,
    spacing=9,
)
draw.rounded_rectangle((obd_center + 12, 466, obd_center + 98, 510), radius=14, fill=LIGHT_RED)
draw.text((obd_center + 22, 473), "异常", font=font(22, True), fill=RED)
draw.rounded_rectangle((obd_center + 16, 462, obd_center + 104, 507), radius=14, outline=RED, width=2)

# Review failure branch
review_center = fuel_xs[5] + fuel_w / 2
draw.line((review_center, fuel_y + fuel_h, review_center, 585), fill=RED, width=5)
draw.polygon(
    [(review_center, 608), (review_center - 15, 580), (review_center + 15, 580)],
    fill=RED,
)
rounded((review_center - 195, 580, 390, 112), LIGHT_RED, RED, width=4, radius=20)
center_text(
    (review_center - 195, 580, 390, 112),
    "存在不合格项\n按检测站要求维修后重新检测",
    font(25, True),
    RED,
    spacing=9,
)
draw.rounded_rectangle((review_center + 12, 466, review_center + 98, 510), radius=14, fill=LIGHT_RED)
draw.text((review_center + 22, 473), "未通过", font=font(21, True), fill=RED)
draw.rounded_rectangle((review_center + 16, 462, review_center + 104, 507), radius=14, outline=RED, width=2)

# Electric vehicle lane
rounded((70, 840, 2860, 585), WHITE, "#D7E1E9", width=3, radius=32)
lane_label((100, 862, 260, 54), "纯电动车", GREEN)
draw.text((390, 867), "精简检测路径", font=font(31, True), fill=NAVY)
decision_tag((2290, 865, 590, 48), "省去 OBD 与尾气排放检测")

ev_y = 955
ev_w = 445
ev_h = 205
ev_xs = [110, 590, 1070, 1550, 2030]
ev_nodes = [
    ("进站登记", "提交行驶证、登记车辆信息\n完成缴费"),
    ("外观查验", "核对车架号、车身、轮胎\n灯光、三角牌和改装情况"),
    ("三电专项检测", "高压绝缘、动力电池\n驱动电机与电机电控"),
    ("安全技术检测", "制动、灯光强度\n底盘、侧滑等项目"),
    ("审核出标", "后台审核后生成电子年检标\n可在 12123 查看"),
]
for i, ((title, desc), x) in enumerate(zip(ev_nodes, ev_xs), start=1):
    fill = LIGHT_GREEN if i == 5 else WHITE
    border = GREEN if i == 5 else BLUE
    process_node((x, ev_y, ev_w, ev_h), i, title, desc, fill=fill, border=border,
                 title_color=GREEN if i == 5 else NAVY)

for left, right in zip(ev_xs[:-1], ev_xs[1:]):
    arrow(left + ev_w + 5, ev_y + ev_h / 2, right - 10, ev_y + ev_h / 2, BLUE, 5, 16)

# Bottom notes
draw.rounded_rectangle((105, 1230, 2895, 1332), radius=24, fill=LIGHT_BLUE, outline="#C9D9E6", width=3)
draw.text(
    (140, 1263),
    "流程要点",
    font=font(28, True),
    fill=NAVY,
)
draw.text(
    (275, 1264),
    "燃油车：登记 → 外观 → OBD → 尾气 → 安全检测 → 总检审核 → 电子年检标",
    font=font(26),
    fill=GRAY,
)
draw.text(
    (275, 1300),
    "纯电动车：登记 → 外观 → 三电专项检测 → 安全检测 → 审核出标；不进行 OBD 和尾气检测",
    font=font(26),
    fill=GRAY,
)

draw.text(
    (100, 1638),
    "说明：流程图依据所给资料整理；具体检测顺序、项目及复检要求以当地机动车检验主管部门和检测站规定为准。",
    font=font(23),
    fill="#738391",
)

image.save(OUTPUT, quality=96)
print(OUTPUT)
