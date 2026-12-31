# -*- coding: utf-8 -*-
"""汇报大师 PPT 专属图标(极简几何纪律, PIL 精确绘制)。

设计语言:
- 近黑圆角方底 #18191B,暖白几何字 #F7F5F0
- 全画布 4 个形状,20% 安全边距,零渐变零阴影
概念「画框中的幻灯片」:
- 左右两根暖白竖胶囊 = 画框/ brackets
- 中央黄铜金圆角矩形 = 幻灯片
- 金块内近黑三角 = 播放/汇报
"""
import os
from PIL import Image, ImageDraw

S = 1024  # 母版尺寸
BG = (24, 25, 27)        # #18191B 近黑
OFFW = (247, 245, 240)   # #F7F5F0 暖白
GOLD = (201, 162, 91)    # #C9A25B 黄铜金

im = Image.new("RGB", (S, S), BG)
d = ImageDraw.Draw(im)

# 圆角方底(半径 22.5%)
radius = int(S * 0.225)
d.rounded_rectangle([0, 0, S - 1, S - 1], radius=radius, fill=BG)

# 安全边距 20%
m = int(S * 0.20)

# 左右竖胶囊(画框)
pill_w = int(S * 0.085)
pill_h = int(S * 0.44)
pill_r = pill_w // 2
pill_y = (S - pill_h) // 2
d.rounded_rectangle([m, pill_y, m + pill_w, pill_y + pill_h], radius=pill_r, fill=OFFW)
d.rounded_rectangle([S - m - pill_w, pill_y, S - m, pill_y + pill_h], radius=pill_r, fill=OFFW)

# 中央幻灯片(黄铜金圆角矩形)
sl_w = int(S * 0.24)
sl_h = int(S * 0.24)
sl_x = (S - sl_w) // 2
sl_y = (S - sl_h) // 2
d.rounded_rectangle([sl_x, sl_y, sl_x + sl_w, sl_y + sl_h], radius=int(S * 0.045), fill=GOLD)

# 金块内近黑三角(播放/汇报)
tri_h = int(sl_h * 0.42)
tri_w = int(tri_h * 0.9)
cx = sl_x + sl_w // 2 + int(tri_w * 0.06)  # 视觉居中补偿
cy = sl_y + sl_h // 2
d.polygon([(cx - tri_w // 2, cy - tri_h // 2),
           (cx - tri_w // 2, cy + tri_h // 2),
           (cx + tri_w // 2, cy)], fill=BG)

im.save(os.path.join(os.path.dirname(os.path.abspath(__file__)), "logo.png"), optimize=True)
# 512 市场头像(同一构图,无裁切)
im.resize((512, 512), Image.LANCZOS).save(
    os.path.join(os.path.dirname(os.path.abspath(__file__)), "avatar.png"), optimize=True)
print("logo.png 1024 + avatar.png 512 生成完毕(无 watermark,零裁切)")

# ---------- 版本徽标(Lite/Pro 差异化):几何不动,右上角小 pill ----------
# 做法参照 JetBrains(同构不同档)与游戏封面角标:主 logo 保持品牌识别,
# 徽标小到 96px 时呈现为一个色点,512px 时可读。
from PIL import ImageFont

def _edition_badge(img, label, pill_fill, text_fill):
    S = img.width
    font = None
    for fp in (r"C:\Windows\Fonts\arialbd.ttf", r"C:\Windows\Fonts\segoeuib.ttf"):
        try:
            font = ImageFont.truetype(fp, int(S * 0.038))
            break
        except OSError:
            continue
    tb = font.getbbox(label)
    tw, th = tb[2] - tb[0], tb[3] - tb[1]
    pad_x, pad_y = int(S * 0.020), int(S * 0.014)
    w, h = tw + 2 * pad_x, th + 2 * pad_y
    x2, y1 = int(S * 0.918), int(S * 0.062)   # 右上角,避开 22.5% 圆角弧线
    x1, y2 = x2 - w, y1 + h
    d = ImageDraw.Draw(img)
    d.rounded_rectangle([x1, y1, x2, y2], radius=h // 2, fill=pill_fill)
    d.text((x1 + pad_x - tb[0], y1 + pad_y - tb[1]), label, font=font, fill=text_fill)
    return img

HERE = os.path.dirname(os.path.abspath(__file__))
_pro = im.copy()
_edition_badge(_pro, "PRO", GOLD, BG)          # 金 pill + 近黑字 = 付费旗舰
_pro.save(os.path.join(HERE, "avatar-pro.png"), optimize=True)
_lite = im.copy()
_edition_badge(_lite, "LITE", OFFW, BG)        # 暖白 pill + 近黑字 = 轻量档
_lite.save(os.path.join(HERE, "avatar-lite.png"), optimize=True)
print("avatar-pro.png / avatar-lite.png (512, 版本角标) 生成完毕;avatar.png 保持干净版")
