import json
import os
import random
import zipfile
from collections import Counter
from xml.sax.saxutils import escape

import argparse
import subprocess
import sys

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

parser = argparse.ArgumentParser(description="生成纯公式动态像素风 Excel 圣诞树（含制作方法教程与1:1填色图纸）")
parser.add_argument("-o", "--output", default=None, help="输出 .xlsx 文件路径（默认输出到当前目录 圣诞树.xlsx）")
parser.add_argument("--desktop", action="store_true", help="直接生成到当前用户桌面（Desktop/圣诞树.xlsx）")
parser.add_argument("--shortcut", action="store_true", help="在桌面创建指向该 Excel 的快捷方式（仅 Windows）")
args = parser.parse_args()

with open(os.path.join(SCRIPT_DIR, "scene_spec.json"), "r", encoding="utf-8") as f:
    spec = json.load(f)

N_ROWS = spec["rows"]          # 47 (rows 1..47)
N_COLS = spec["cols"]          # 95 (cols A..CQ)
TOTAL_ROWS = 54                # rows 1..54
BASE_HEX = spec["base_hex"]    # 47 x 95 RGB hex strings
BULB_CELLS = [tuple(x) for x in spec["bulb_cells"]]  # 110
STAR_CELLS = [tuple(x) for x in spec["star_cells"]]  # 5
SKY_CELLS  = [tuple(x) for x in spec["sky_cells"]]   # 74

BULB_SET = set(BULB_CELLS)
STAR_SET = set(STAR_CELLS)
SKY_SET  = set(SKY_CELLS)

def col_letter(c):
    s = ""
    while c > 0:
        c, r = divmod(c - 1, 26)
        s = chr(65 + r) + s
    return s

def cell_ref(r, c):
    return f"{col_letter(c)}{r}"

def esc_attr(s):
    return escape(str(s), {'"': "&quot;"})

def hex_to_rgb(h):
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)

def is_dark_hex(h):
    r, g, b = hex_to_rgb(h)
    return (0.299 * r + 0.587 * g + 0.114 * b) < 135

def make_batches(coords, max_len=210):
    batches, cur, cur_len = [], [], 0
    for r, c in coords:
        s = cell_ref(r, c)
        add = len(s) + (1 if cur else 0)
        if cur_len + add > max_len:
            batches.append(",".join(cur))
            cur, cur_len = [s], len(s)
        else:
            cur.append(s)
            cur_len += add
    if cur:
        batches.append(",".join(cur))
    return batches

BULB_BATCHES = make_batches(BULB_CELLS)
SKY_BATCHES  = make_batches(SKY_CELLS)

# ---------------------------------------------------------------------------
# Semantic Color Dictionary for ALL 50 base colors (for Blueprint & Swatches)
# ---------------------------------------------------------------------------
# Maps hex -> (2-char code, Chinese name / usage)
COLOR_META = {
    "05081A": ("S1", "夜空第1层（极夜深蓝，第1–12行）"),
    "0A102C": ("S2", "夜空第2层（深夜蓝，第13–24行）"),
    "0D183E": ("S3", "夜空第3层（暮夜蓝，第25–36行）"),
    "152451": ("S4", "夜空第4层（远山夜蓝，第37–45行及极光下沿）"),
    "12223C": ("S5", "地面投影暗蓝（圣诞老人与礼盒下方阴影）"),
    "1E2343": ("S6", "月光/顶星外圈深蓝光晕"),
    "0D3649": ("A1", "极光棋盘带·暗青色"),
    "174354": ("A2", "极光棋盘带·亮青色"),
    "F4F8FF": ("W0", "纯白雪地（第46–47行）"),
    "F4F7FE": ("W0", "纯白雪地边缘"),
    "FEFEFE": ("W1", "纯白高光（圣诞老人胡须/雪人身体/拐杖糖）"),
    "FEFCEE": ("W2", "顶星暖白发光中心"),
    "E3E7EE": ("W3", "雪人浅灰蓝阴影"),
    "CFECFA": ("W4", "圣诞树枝末端冰蓝积雪"),
    "E5F5FD": ("W5", "圣诞树枝浅雪高光"),
    "57E484": ("G1", "圣诞树·受光亮绿（左侧高光面）"),
    "5FE189": ("G1", "圣诞树·亮绿过渡"),
    "2BB35E": ("G2", "圣诞树·中亮绿（中左叶面）"),
    "1E8644": ("G3", "圣诞树·标准深绿（主体叶面）"),
    "11562B": ("G4", "圣诞树·暗影墨绿（右侧背光面）"),
    "5BE16A": ("F1", "顶部彩色挂旗·亮绿旗"),
    "47E5FA": ("F2", "顶部彩色挂旗/飘带·冰青色"),
    "EF5CC3": ("F3", "顶部彩色挂旗/飘带·玫粉色"),
    "98A2B6": ("H1", "顶部挂旗灰蓝横杆（A1:R1 与 BZ1:CQ1）"),
    "EB245C": ("R1", "花环/挂旗/飘带·洋红亮色"),
    "EA1252": ("R1", "花环/拐杖糖·艳红色"),
    "E82853": ("R1", "花环·玫红色"),
    "D42546": ("R2", "圣诞老人红帽红衣 / 雪人围巾 / 红礼盒"),
    "880E17": ("R3", "红礼盒暗面深红阴影"),
    "EF6289": ("R4", "圣诞老人粉色腮红（U37）"),
    "F8D842": ("Y1", "五角星/花环/挂旗/礼盒丝带·明黄色"),
    "F5D947": ("Y1", "花环/飘带·暖黄色"),
    "E9A10A": ("Y2", "五角星边缘暗金色"),
    "EC9D14": ("Y2", "橙礼盒/礼物袋金边"),
    "F08D33": ("O1", "树身花环/橙礼盒·暖橙色"),
    "EA6A1F": ("O2", "雪人胡萝卜鼻（BY39附近）"),
    "FCF5C2": ("M1", "弯月主体淡奶油黄"),
    "F7E56C": ("M2", "弯月内侧暖金黄"),
    "F3B87A": ("P0", "圣诞老人面部暖肤色"),
    "1D2738": ("D1", "雪人礼帽/眼睛/纽扣 & 圣诞老人腰带/靴子"),
    "94562E": ("K1", "树干受光浅棕色"),
    "733E1E": ("K2", "树干主体中棕色"),
    "4A2611": ("K3", "树干背光深棕色"),
    "AA4B0C": ("K4", "圣诞老人礼物袋暖棕色 / 橙礼盒阴影"),
    "712F11": ("K5", "礼物袋暗部深棕"),
    "6B2F19": ("K5", "雪人树枝手臂深棕"),
    "264ACD": ("B1", "蓝色礼盒主体深蓝"),
    "4480EE": ("B2", "蓝色礼盒受光亮蓝"),
    "6815CE": ("P1", "紫色礼盒主体深紫"),
    "964DD8": ("P2", "紫色礼盒受光浅紫"),
}

# Ensure every hex in BASE_HEX has a code
cnt_hex = Counter(BASE_HEX[r][c] for r in range(N_ROWS) for c in range(N_COLS))
for h in cnt_hex:
    if h not in COLOR_META:
        COLOR_META[h] = ("X0", f"自定义像素色 #{h}")

# ---------------------------------------------------------------------------
# Unified OOXML Style Registry (shared across all 3 worksheets)
# ---------------------------------------------------------------------------
fonts = []
font_map = {}

def get_font(name="微软雅黑", size=10, color="FF000000", bold=False, outline=False, underline=False):
    key = (name, size, color, bold, outline, underline)
    if key not in font_map:
        font_map[key] = len(fonts)
        fonts.append(key)
    return font_map[key]

fills = [None, "gray125"]
fill_map = {}

def get_fill(rgb_hex):
    if rgb_hex is None:
        return 0
    rgb8 = "FF" + rgb_hex.upper()
    if rgb8 not in fill_map:
        fill_map[rgb8] = len(fills)
        fills.append(rgb8)
    return fill_map[rgb8]

# Borders: list of (left, right, top, bottom) where each is None or (style, rgb8)
borders = []
border_map = {}

def get_border(left=None, right=None, top=None, bottom=None):
    key = (left, right, top, bottom)
    if key not in border_map:
        border_map[key] = len(borders)
        borders.append(key)
    return border_map[key]

def box_border(rgb_hex, style="thin"):
    spec_b = (style, "FF" + rgb_hex.upper())
    return get_border(spec_b, spec_b, spec_b, spec_b)

B_NONE       = get_border()
B_CTRL       = box_border("8A9BB5", "thin")
B_BTN_DARK   = box_border("8F3D08", "medium")
B_BTN_RED    = box_border("7D181E", "thin")
B_BTN_GREEN  = box_border("0F5A2B", "thin")
B_CARD       = box_border("CBD5E1", "thin")
B_CODE       = box_border("94A3B8", "thin")
B_BP_BULB    = box_border("FF2A6D", "medium")
B_BP_STAR    = box_border("FFE066", "medium")
B_BP_SKY     = box_border("5CEEF2", "thin")
B_SEC_BOTTOM = get_border(bottom=("medium", "FF1E3557"))

NUMFMTS = [
    (164, '"●";"●";"●";""'),
    (165, '"✦";"✦";"✦";""'),
]

xfs = []
xf_map = {}

def get_xf(font_id=0, fill_id=0, border_id=0, num_fmt_id=0, h_align="center", v_align="center", wrap=False):
    key = (font_id, fill_id, border_id, num_fmt_id, h_align, v_align, wrap)
    if key not in xf_map:
        xf_map[key] = len(xfs)
        xfs.append(key)
    return xf_map[key]

# Register default font 0 & xf 0
F_DEFAULT    = get_font("宋体",     11, "FF000000", False)
get_xf(F_DEFAULT, 0, B_NONE, 0, None, None, False)

# Sheet 1 fonts
F_BULB_BASE  = get_font("微软雅黑",  8, "FFFFE066", True)
F_STAR_WHITE = get_font("宋体",     11, "FFFFFFFF", True)
F_SKY_BASE   = get_font("宋体",     10, "FFF0FAFF", True)
F_CTRL_LBL   = get_font("微软雅黑",  9, "FF1E3557", True)
F_CTRL_MODE  = get_font("微软雅黑", 11, "FFB8292F", True)
F_CTRL_FRAME = get_font("微软雅黑", 11, "FF1B7A58", True)
F_CTRL_SNOW  = get_font("微软雅黑", 11, "FF2C3E50", True)
F_BANNER     = get_font("Impact",   18, "FFC65911", True, outline=True)
F_BTN_WHITE  = get_font("微软雅黑", 10, "FFFFFFFF", True)

# Sheet 2 (Tutorial) fonts
F_T_HERO     = get_font("微软雅黑", 18, "FFFFE066", True)
F_T_SUB      = get_font("微软雅黑", 10, "FFE2E8F0", False)
F_T_SEC      = get_font("微软雅黑", 12, "FFFFFFFF", True)
F_T_TH       = get_font("微软雅黑", 10, "FF1E3557", True)
F_T_BODY     = get_font("微软雅黑", 10, "FF1E293B", False)
F_T_BOLD     = get_font("微软雅黑", 10, "FF0F172A", True)
F_T_NOTE     = get_font("微软雅黑", 10, "FF9A3412", True)
F_T_CODE     = get_font("Consolas",  9, "FF0F172A", False)
F_T_CODE_B   = get_font("Consolas",  9, "FF1E40AF", True)
F_T_WHITE_B  = get_font("微软雅黑", 10, "FFFFFFFF", True)
F_T_SWATCH_D = get_font("Consolas",  9, "FF0F172A", True)
F_T_SWATCH_L = get_font("Consolas",  9, "FFFFFFFF", True)

# Sheet 3 (Blueprint) fonts
F_BP_LIGHT   = get_font("Consolas",  7, "FFFFFFFF", True)
F_BP_DARK    = get_font("Consolas",  7, "FF0F172A", True)

# ===========================================================================
# SHEET 1: 圣诞树 (Pixel Art + Interactive Controls + 制作方法 Button)
# ===========================================================================
HEX_ICE_TOP  = "DBE8F8"
HEX_ICE_BOT  = "BDD5F2"
HEX_BANNER   = "DBE9FB"
HEX_WHITE    = "FFFFFF"
HEX_BTN_MAIN = "C65911"  # Festive warm orange-gold matching banner!

S1_MERGES = [
    "C49:I49",    # ✦ 灯光模式 (1-4)
    "C50:I50",    # 4
    "K49:Q49",    # ✦ 动态帧号 (按F9)
    "K50:Q50",    # =RANDBETWEEN(1,12)
    "AE49:BN50",  # ★ MERRY CHRISTMAS & HAPPY NEW YEAR ★
    "BZ49:CF49",  # ✦ 飘雪特效 (1/0)
    "BZ50:CF50",  # 1
    "CH49:CN49",  # ✦ 零基础复刻
    "CH50:CN50",  # 📖 制作方法 (Button!)
]

footer_info = {}
for r in range(48, TOTAL_ROWS + 1):
    bg_hex = HEX_ICE_TOP if r <= 49 else HEX_ICE_BOT
    for c in range(1, N_COLS + 1):
        footer_info[(r, c)] = {"fill": bg_hex, "font": F_DEFAULT, "border": B_NONE}

# Left 1: 灯光模式 (C49:I50)
for c in range(3, 10):
    footer_info[(49, c)] = {"fill": HEX_ICE_TOP, "font": F_CTRL_LBL, "border": B_NONE}
    footer_info[(50, c)] = {"fill": HEX_WHITE, "font": F_CTRL_MODE, "border": B_CTRL}
footer_info[(49, 3)].update({"val": "✦ 灯光模式 (1-4)", "is_str": True})
footer_info[(50, 3)].update({"val": 4, "is_str": False})

# Left 2: 动态帧号 (K49:Q50)
for c in range(11, 18):
    footer_info[(49, c)] = {"fill": HEX_ICE_TOP, "font": F_CTRL_LBL, "border": B_NONE}
    footer_info[(50, c)] = {"fill": HEX_WHITE, "font": F_CTRL_FRAME, "border": B_CTRL}
footer_info[(49, 11)].update({"val": "✦ 动态帧号 (按F9)", "is_str": True})
footer_info[(50, 11)].update({"formula": "RANDBETWEEN(1,12)", "val": 7, "is_str": False})

# Center: Banner (AE49:BN50)
for r in (49, 50):
    for c in range(31, 67):
        footer_info[(r, c)] = {"fill": HEX_BANNER, "font": F_BANNER, "border": B_NONE}
footer_info[(49, 31)].update({"val": "★  MERRY CHRISTMAS & HAPPY NEW YEAR  ★", "is_str": True})

# Right 1: 飘雪特效 (BZ49:CF50)
for c in range(78, 85):
    footer_info[(49, c)] = {"fill": HEX_ICE_TOP, "font": F_CTRL_LBL, "border": B_NONE}
    footer_info[(50, c)] = {"fill": HEX_WHITE, "font": F_CTRL_SNOW, "border": B_CTRL}
footer_info[(49, 78)].update({"val": "✦ 飘雪特效 (1/0)", "is_str": True})
footer_info[(50, 78)].update({"val": 1, "is_str": False})

# Right 2: 制作方法 Clickable Button (CH49:CN50, cols 86..92)
for c in range(86, 93):
    footer_info[(49, c)] = {"fill": HEX_ICE_TOP, "font": F_CTRL_LBL, "border": B_NONE}
    footer_info[(50, c)] = {"fill": HEX_BTN_MAIN, "font": F_BTN_WHITE, "border": B_BTN_DARK}
footer_info[(49, 86)].update({"val": "✦ 零基础复刻", "is_str": True})
footer_info[(50, 86)].update({"val": "📖 制作方法", "is_str": True})

rng = random.Random(20251225)
BULB_FORMULA = (
    'IF($C$50=1,CHOOSE(RANDBETWEEN(1,6),1,2,3,4,5,""),'
    'IF($C$50=2,CHOOSE(MOD(ROW()+COLUMN()+$K$50,6)+1,1,2,3,4,5,""),'
    'IF($C$50=3,IF(MOD($K$50,2)=0,IF(AND(MOD(ROW(),2)=1,MOD(COLUMN(),2)=1),2,1),""),'
    'CHOOSE(RANDBETWEEN(1,3),1,2,""))))'
)
SKY_FORMULA = 'IF($BZ$50=1,CHOOSE(RANDBETWEEN(1,3),"✦","•",""),"")'

s1_rows_xml = []
for r in range(1, TOTAL_ROWS + 1):
    cells_xml = []
    for c in range(1, N_COLS + 1):
        ref = cell_ref(r, c)
        if r <= N_ROWS:
            bg_hex = BASE_HEX[r - 1][c - 1]
            fill_id = get_fill(bg_hex)
            if (r, c) in BULB_SET:
                xf_id = get_xf(F_BULB_BASE, fill_id, B_NONE, 164, "center", "center")
                cached = rng.choice([1, 2, ""])
                if cached == "":
                    cells_xml.append(f'<c r="{ref}" s="{xf_id}" t="str"><f>{escape(BULB_FORMULA)}</f><v></v></c>')
                else:
                    cells_xml.append(f'<c r="{ref}" s="{xf_id}"><f>{escape(BULB_FORMULA)}</f><v>{cached}</v></c>')
            elif (r, c) == (4, 48):
                xf_id = get_xf(F_STAR_WHITE, fill_id, B_NONE, 165, "center", "center")
                cells_xml.append(f'<c r="{ref}" s="{xf_id}"><f>{escape("IF(MOD($K$50,2)=0,1,2)")}</f><v>2</v></c>')
            elif (r, c) in ((5, 48), (6, 48)):
                xf_id = get_xf(F_STAR_WHITE, fill_id, B_NONE, 0, "center", "center")
                cells_xml.append(f'<c r="{ref}" s="{xf_id}" t="str"><f>{escape("IF(MOD($K$50,2)=0,\"✦\",\"\")")}</f><v></v></c>')
            elif (r, c) in ((5, 47), (5, 49)):
                xf_id = get_xf(F_STAR_WHITE, fill_id, B_NONE, 0, "center", "center")
                cells_xml.append(f'<c r="{ref}" s="{xf_id}" t="str"><f>{escape("IF(MOD($K$50,2)=1,\"✦\",\"\")")}</f><v>✦</v></c>')
            elif (r, c) in SKY_SET:
                xf_id = get_xf(F_SKY_BASE, fill_id, B_NONE, 0, "center", "center")
                cached = rng.choice(["✦", "•", ""])
                cells_xml.append(f'<c r="{ref}" s="{xf_id}" t="str"><f>{escape(SKY_FORMULA)}</f><v>{escape(cached)}</v></c>')
            else:
                xf_id = get_xf(F_DEFAULT, fill_id, B_NONE, 0, "center", "center")
                cells_xml.append(f'<c r="{ref}" s="{xf_id}"/>')
        else:
            info = footer_info[(r, c)]
            fill_id = get_fill(info["fill"])
            xf_id = get_xf(info["font"], fill_id, info["border"], 0, "center", "center")
            if "formula" in info:
                cells_xml.append(f'<c r="{ref}" s="{xf_id}"><f>{escape(info["formula"])}</f><v>{info["val"]}</v></c>')
            elif "val" in info:
                if info.get("is_str"):
                    cells_xml.append(f'<c r="{ref}" s="{xf_id}" t="inlineStr"><is><t>{escape(str(info["val"]))}</t></is></c>')
                else:
                    cells_xml.append(f'<c r="{ref}" s="{xf_id}"><v>{info["val"]}</v></c>')
            else:
                cells_xml.append(f'<c r="{ref}" s="{xf_id}"/>')
    s1_rows_xml.append(f'<row r="{r}" ht="15" customHeight="1">' + "".join(cells_xml) + "</row>")

bulb_sqref = " ".join(cell_ref(r, c) for r, c in BULB_CELLS)
sky_sqref  = " ".join(cell_ref(r, c) for r, c in SKY_CELLS)

sheet1_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:{cell_ref(TOTAL_ROWS, N_COLS)}"/>
  <sheetViews>
    <sheetView tabSelected="1" showGridLines="0" zoomScale="85" workbookViewId="0">
      <selection activeCell="CV14" sqref="CV14"/>
    </sheetView>
  </sheetViews>
  <sheetFormatPr defaultColWidth="2.45" defaultRowHeight="15" customHeight="1"/>
  <cols>
    <col min="1" max="{N_COLS}" width="2.45" customWidth="1"/>
  </cols>
  <sheetData>
    {"".join(s1_rows_xml)}
  </sheetData>
  <mergeCells count="{len(S1_MERGES)}">
    {"".join(f'<mergeCell ref="{m}"/>' for m in S1_MERGES)}
  </mergeCells>
  <conditionalFormatting sqref="{bulb_sqref}">
    <cfRule type="cellIs" dxfId="0" priority="1" operator="equal"><formula>1</formula></cfRule>
    <cfRule type="cellIs" dxfId="1" priority="2" operator="equal"><formula>2</formula></cfRule>
    <cfRule type="cellIs" dxfId="2" priority="3" operator="equal"><formula>3</formula></cfRule>
    <cfRule type="cellIs" dxfId="3" priority="4" operator="equal"><formula>4</formula></cfRule>
    <cfRule type="cellIs" dxfId="4" priority="5" operator="equal"><formula>5</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="AV4">
    <cfRule type="cellIs" dxfId="5" priority="6" operator="equal"><formula>1</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="AU5 AV5 AW5 AV6">
    <cfRule type="cellIs" dxfId="5" priority="7" operator="equal"><formula>&quot;✦&quot;</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="{sky_sqref}">
    <cfRule type="cellIs" dxfId="6" priority="8" operator="equal"><formula>&quot;✦&quot;</formula></cfRule>
    <cfRule type="cellIs" dxfId="7" priority="9" operator="equal"><formula>&quot;•&quot;</formula></cfRule>
  </conditionalFormatting>
  <dataValidations count="2">
    <dataValidation type="whole" operator="between" allowBlank="0" showInputMessage="1" showErrorMessage="1"
      promptTitle="灯光模式 (1-4)" prompt="1: 缤纷随机闪烁&#10;2: 彩虹波浪流水&#10;3: 红金全树齐闪&#10;4: 红金随机闪烁&#10;按住 F9 键即可实时播放动画！"
      errorTitle="输入无效" error="请输入 1 到 4 之间的整数" sqref="C50">
      <formula1>1</formula1>
      <formula2>4</formula2>
    </dataValidation>
    <dataValidation type="whole" operator="between" allowBlank="0" showInputMessage="1" showErrorMessage="1"
      promptTitle="飘雪星空特效 (1/0)" prompt="输入 1 开启星空飘雪，输入 0 关闭"
      errorTitle="输入无效" error="请输入 0 或 1" sqref="BZ50">
      <formula1>0</formula1>
      <formula2>1</formula2>
    </dataValidation>
  </dataValidations>
  <hyperlinks>
    <hyperlink ref="CH50:CN50" location="制作方法!A1" display="📖 制作方法" tooltip="点击查看 1:1 零基础手动制作完整教程"/>
  </hyperlinks>
  <pageSetup orientation="landscape" fitToWidth="1" fitToHeight="1"/>
</worksheet>
"""

# ===========================================================================
# SHEET 2: 制作方法 (Comprehensive 8-Step Hands-On Manual Tutorial)
# ===========================================================================
# Layout: Columns A..H (8 cols)
#   A: 3  (left pad)
#   B: 16 (step/item)
#   C: 12 (swatch/code)
#   D: 18 (HEX / range)
#   E: 18 (RGB / condition)
#   F: 26 (effect / purpose)
#   G: 56 (detailed instructions / copy-pasteable formula or coordinates)
#   H: 3  (right pad)
S2_COL_WIDTHS = [3, 16, 12, 18, 18, 26, 56, 3]
s2_cells = {}   # (r, c) -> (val, xf_id)
s2_heights = {} # r -> pt
s2_merges = []
s2_hyperlinks = []

def s2_set(r, c, val, xf_id):
    s2_cells[(r, c)] = (val, xf_id)

def s2_merge(r1, c1, r2, c2, val, xf_id):
    for rr in range(r1, r2 + 1):
        for cc in range(c1, c2 + 1):
            s2_cells[(rr, cc)] = (val if (rr == r1 and cc == c1) else "", xf_id)
    if r1 != r2 or c1 != c2:
        s2_merges.append(f"{cell_ref(r1, c1)}:{cell_ref(r2, c2)}")

# Reusable Sheet 2 XFs
XF_PAGE_BG   = get_xf(F_T_BODY, get_fill("F8FAFC"), B_NONE, 0, "left", "center", True)
XF_HERO_T    = get_xf(F_T_HERO, get_fill("0D183E"), B_NONE, 0, "center", "center", True)
XF_HERO_S    = get_xf(F_T_SUB,  get_fill("0D183E"), B_NONE, 0, "center", "center", True)
XF_BTN_TREE  = get_xf(F_T_WHITE_B, get_fill("B8292F"), B_BTN_RED, 0, "center", "center", False)
XF_BTN_BP    = get_xf(F_T_WHITE_B, get_fill("1E8644"), B_BTN_GREEN, 0, "center", "center", False)
XF_TIP_BAR   = get_xf(F_T_NOTE, get_fill("FFF7ED"), B_CARD, 0, "left", "center", True)
XF_SEC_HDR   = get_xf(F_T_SEC,  get_fill("1E3557"), B_NONE, 0, "left", "center", True)
XF_TH        = get_xf(F_T_TH,   get_fill("DBEAFE"), B_CARD, 0, "center", "center", True)
XF_TD_L      = get_xf(F_T_BODY, get_fill("FFFFFF"), B_CARD, 0, "left", "center", True)
XF_TD_C      = get_xf(F_T_BODY, get_fill("FFFFFF"), B_CARD, 0, "center", "center", True)
XF_TD_B      = get_xf(F_T_BOLD, get_fill("F1F5F9"), B_CARD, 0, "center", "center", True)
XF_TD_BL     = get_xf(F_T_BOLD, get_fill("F1F5F9"), B_CARD, 0, "left", "center", True)
XF_CODE_BOX  = get_xf(F_T_CODE, get_fill("F1F5F9"), B_CODE, 0, "left", "center", True)
XF_CODE_B    = get_xf(F_T_CODE_B, get_fill("EFF6FF"), B_CODE, 0, "left", "center", True)
XF_WARN_BOX  = get_xf(F_T_NOTE, get_fill("FEF3C7"), B_CARD, 0, "left", "center", True)

def add_section(row, title):
    s2_heights[row] = 28
    s2_merge(row, 2, row, 7, f"  {title}", XF_SEC_HDR)
    return row + 1

def add_table_header(row, cols_spec):
    # cols_spec: list of (c1, c2, text)
    s2_heights[row] = 24
    for c1, c2, txt in cols_spec:
        s2_merge(row, c1, row, c2, txt, XF_TH)
    return row + 1

cur_r = 1
s2_heights[1] = 10

# Hero header (Rows 2-3)
s2_heights[2] = 36
s2_merge(2, 2, 2, 7, "🎄 Excel 动态像素风圣诞树 · 1:1 零基础手动制作完整教程", XF_HERO_T)
s2_heights[3] = 24
s2_merge(3, 2, 3, 7, "纯公式 + 条件格式实现（0 行 VBA 宏、不报安全警告，Excel & WPS 表格通用）｜照做即可 100% 复刻一模一样的效果", XF_HERO_S)
s2_heights[4] = 10

# Top Navigation Bar (Row 5)
s2_heights[5] = 30
s2_merge(5, 2, 5, 3, "🎄 返回成品圣诞树", XF_BTN_TREE)
s2_hyperlinks.append(("B5:C5", "圣诞树!CV14", "🎄 返回成品圣诞树", "点击跳回《圣诞树》成品页"))
s2_merge(5, 4, 5, 5, "🗺️ 打开 1:1 填色图纸", XF_BTN_BP)
s2_hyperlinks.append(("D5:E5", "填色图纸!A1", "🗺️ 打开 1:1 填色图纸", "点击查看与成品同坐标的 1:1 像素色号图纸"))
s2_merge(5, 6, 5, 7, "💡 提示：下方所有浅蓝/浅灰公式与坐标格均可直接双击复制！按住 F9 即可实时播放动画。", XF_TIP_BAR)
s2_heights[6] = 12
cur_r = 7

# ---- 第 0 步：核心原理 ----
cur_r = add_section(cur_r, "第 0 步｜30 秒看懂核心原理（为什么不写 VBA 宏也能闪烁？）")
cur_r = add_table_header(cur_r, [(2, 3, "核心技术模块"), (4, 5, "用到的 Excel 功能"), (6, 7, "原理说明（照此理解，举一反三做任何像素动画！）")])
principles = [
    ("1. 动画引擎", "RANDBETWEEN + F9 键", "在 K50 写入 =RANDBETWEEN(1,12)。由于它是「易失函数」，每按一次 F9（或按住 F9 不放），Excel 都会高速重算全表，产生连续动态帧号。"),
    ("2. 彩灯显隐魔法", "自定义数字格式\n\"●\";\"●\";\"●\";\"\"", "Excel 数字格式分 4 段「正数;负数;零;文本」。彩灯公式在亮灯时返回数字 1~5（显示为圆点 ●），灭灯时返回空文本 \"\"（完全隐身，露出树身绿底色）。"),
    ("3. 霓虹发光特效", "条件格式（5 组）", "按彩灯返回值 1/2/3/4/5 分别触发条件格式：把单元格背景变为深色灯座、把圆点 ● 变为霓虹高亮色，视觉上就像一颗颗发光 LED 灯珠。"),
    ("4. 顶星 & 星空", "MOD 奇偶 + CHOOSE", "树顶 5 格随帧号奇偶交替十字闪烁；夜空 74 格在飘雪开关=1 时随机输出 ✦ / • / 空，条件格式「只改字色不改底色」，完美保留夜空渐变。"),
]
for m, feat, desc in principles:
    s2_heights[cur_r] = 36
    s2_merge(cur_r, 2, cur_r, 3, m, XF_TD_B)
    s2_merge(cur_r, 4, cur_r, 5, feat, XF_TD_C)
    s2_merge(cur_r, 6, cur_r, 7, desc, XF_TD_L)
    cur_r += 1
s2_heights[cur_r] = 12; cur_r += 1

# ---- 第 1 步：搭建画布 ----
cur_r = add_section(cur_r, "第 1 步｜搭建 95 列 × 54 行正方形像素画布")
cur_r = add_table_header(cur_r, [(2, 2, "步骤"), (3, 4, "精确参数"), (5, 7, "详细手动操作步骤（Excel / WPS 完全通用）")])
step1_rows = [
    ("1.1 新建工作表", "表名：圣诞树", "新建一个空白工作簿（保存为 .xlsx 格式即可，无需 .xlsm），将底部工作表标签重命名为「圣诞树」。"),
    ("1.2 设置列宽", "区域：A:CQ\n列宽：2.45", "点击左上角「名称框」（编辑栏左侧显示 A1 的输入框），输入 A:CQ 后按回车选中 95 列 → 右键任意列标 → 选择「列宽」→ 输入 2.45 → 确定。"),
    ("1.3 设置行高", "区域：1:54\n行高：15 磅", "在名称框输入 1:54 后按回车选中 54 行 → 右键任意行号 → 选择「行高」→ 输入 15 → 确定。（此时每个格子为标准 20×20 像素正方形！）"),
    ("1.4 视图调整", "缩放：85%\n网格线：最后关闭", "先保持「网格线」开启方便对照坐标填色；右下角缩放调至 85% 即可一屏看全。全部完工后，再点击顶部菜单「视图 → 取消勾选网格线」。"),
]
for st, param, how in step1_rows:
    s2_heights[cur_r] = 38
    s2_merge(cur_r, 2, cur_r, 2, st, XF_TD_B)
    s2_merge(cur_r, 3, cur_r, 4, param, XF_CODE_B)
    s2_merge(cur_r, 5, cur_r, 7, how, XF_TD_L)
    cur_r += 1
s2_heights[cur_r] = 12; cur_r += 1

# ---- 第 2 步：底部控制面板 ----
cur_r = add_section(cur_r, "第 2 步｜搭建底部控制面板与祝福横幅（第 48–54 行）")
cur_r = add_table_header(cur_r, [(2, 2, "控件名称"), (3, 3, "色块"), (4, 4, "合并坐标"), (5, 5, "填充 / 字体色"), (6, 7, "填入内容 / 公式 / 数据验证设置")])
step2_rows = [
    ("顶部浅冰蓝底", "DBE8F8", "A48:CQ49", "底色 #DBE8F8", "名称框选 A48:CQ49，填充浅冰蓝 RGB(219,232,248)（作为控制栏上半过渡区）。"),
    ("底部淡天蓝底", "BDD5F2", "A50:CQ54", "底色 #BDD5F2", "名称框选 A50:CQ54，填充淡天蓝 RGB(189,213,242)（作为控制栏下半背景）。"),
    ("灯光模式标题", "DBE8F8", "C49:I49", "字 #1E3557 9pt粗", "合并居中，输入文字：✦ 灯光模式 (1-4)"),
    ("灯光模式输入", "FFFFFF", "C50:I50", "底 #FFFFFF\n字 #B8292F 11pt粗", "合并居中，加细灰框(#8A9BB5)，输入默认值 4。再点「数据 → 数据验证 → 允许：整数，最小值 1，最大值 4」。"),
    ("动态帧号标题", "DBE8F8", "K49:Q49", "字 #1E3557 9pt粗", "合并居中，输入文字：✦ 动态帧号 (按F9)"),
    ("动态帧号公式", "FFFFFF", "K50:Q50", "底 #FFFFFF\n字 #1B7A58 11pt粗", "合并居中，加细灰框(#8A9BB5)，输入核心动画驱动公式：=RANDBETWEEN(1,12)"),
    ("圣诞祝福横幅", "DBE9FB", "AE49:BN50", "底 #DBE9FB\n字 #C65911 18pt", "合并居中，输入：★  MERRY CHRISTMAS & HAPPY NEW YEAR  ★\n字体选 Impact 18号加粗；右键「设置单元格格式 → 字体 → 勾选空心/轮廓(Outline)」即可得到空心描边字！"),
    ("飘雪特效标题", "DBE8F8", "BZ49:CF49", "字 #1E3557 9pt粗", "合并居中，输入文字：✦ 飘雪特效 (1/0)"),
    ("飘雪特效开关", "FFFFFF", "BZ50:CF50", "底 #FFFFFF\n字 #2C3E50 11pt粗", "合并居中，加细灰框(#8A9BB5)，输入默认值 1。再点「数据 → 数据验证 → 允许：整数，最小值 0，最大值 1」。"),
]
for name, sw_hex, rng_s, col_s, desc in step2_rows:
    s2_heights[cur_r] = 42 if ("横幅" in name or "输入" in name or "开关" in name or "公式" in name) else 28
    s2_merge(cur_r, 2, cur_r, 2, name, XF_TD_B)
    sw_xf = get_xf(F_T_SWATCH_L if is_dark_hex(sw_hex) else F_T_SWATCH_D, get_fill(sw_hex), B_CARD, 0, "center", "center")
    s2_merge(cur_r, 3, cur_r, 3, f"#{sw_hex}", sw_xf)
    s2_merge(cur_r, 4, cur_r, 4, rng_s, XF_CODE_B)
    s2_merge(cur_r, 5, cur_r, 5, col_s, XF_TD_C)
    s2_merge(cur_r, 6, cur_r, 7, desc, XF_TD_L)
    cur_r += 1
s2_heights[cur_r] = 12; cur_r += 1

# ---- 第 3 步：绘制静态像素画 ----
cur_r = add_section(cur_r, "第 3 步｜绘制 1:1 静态像素画（先铺 5 块背景，再照《填色图纸》叠画主体）")
s2_heights[cur_r] = 36
s2_merge(cur_r, 2, cur_r, 7,
         "📌 高效秘诀：不要一格一格涂夜空！先用名称框 5 次框选铺满全部夜空与雪地（30 秒搞定），然后切到《填色图纸》工作表（与成品 100% 同坐标），开启双击「格式刷」按颜色批量叠涂前景物体即可！",
         XF_WARN_BOX)
cur_r += 1

cur_r = add_table_header(cur_r, [(2, 2, "3.1 先铺大背景"), (3, 3, "色块"), (4, 4, "名称框坐标"), (5, 5, "RGB 值"), (6, 7, "操作说明（依次在名称框输入坐标→回车→填充对应自定义颜色）")])
bg_bands = [
    ("第1层 极夜深蓝", "05081A", "A1:CQ12",  "5, 8, 26",    "最顶部深邃夜空背景"),
    ("第2层 深夜蓝",   "0A102C", "A13:CQ24", "10, 16, 44",  "中上段夜空渐变"),
    ("第3层 暮夜蓝",   "0D183E", "A25:CQ36", "13, 24, 62",  "中下段夜空渐变"),
    ("第4层 远山夜蓝", "152451", "A37:CQ45", "21, 36, 81",  "底部地平线夜空渐变"),
    ("雪地白底",       "F4F8FF", "A46:CQ47", "244, 248, 255", "圣诞树、圣诞老人与雪人脚下的两行纯白雪地"),
]
for lbl, hx, rng_s, rgb_s, desc in bg_bands:
    s2_heights[cur_r] = 24
    s2_merge(cur_r, 2, cur_r, 2, lbl, XF_TD_B)
    sw_xf = get_xf(F_T_SWATCH_L if is_dark_hex(hx) else F_T_SWATCH_D, get_fill(hx), B_CARD, 0, "center", "center")
    s2_merge(cur_r, 3, cur_r, 3, f"#{hx}", sw_xf)
    s2_merge(cur_r, 4, cur_r, 4, rng_s, XF_CODE_B)
    s2_merge(cur_r, 5, cur_r, 5, f"RGB({rgb_s})", XF_TD_C)
    s2_merge(cur_r, 6, cur_r, 7, desc, XF_TD_L)
    cur_r += 1

s2_heights[cur_r] = 26
s2_merge(cur_r, 2, cur_r, 5, "3.2 前景主体完整色卡（请对照《填色图纸》中的 2 位代码精确填色）", XF_TD_BL)
s2_merge(cur_r, 6, cur_r, 7, "🗺️ 点击此处立刻打开 1:1 像素坐标《填色图纸》 →", XF_BTN_BP)
s2_hyperlinks.append((f"F{cur_r}:G{cur_r}", "填色图纸!A1", "🗺️ 打开 1:1 填色图纸", "跳转到 1:1 坐标像素填色图纸"))
cur_r += 1

cur_r = add_table_header(cur_r, [(2, 2, "图纸代码"), (3, 3, "色块预览"), (4, 4, "HEX 色号"), (5, 5, "RGB 值"), (6, 7, "对应画面元素与绘制范围参考")])
key_palette = [
    ("A1 / A2", "0D3649", "极光暗青（第2–11行交错棋盘格，可先涂满A1再隔格涂A2 #174354）"),
    ("A2",      "174354", "极光亮青（与 A1 交错形成波浪极光带）"),
    ("H1",      "98A2B6", "顶部挂旗灰蓝横杆（A1:R1 与 BZ1:CQ1）"),
    ("R1",      "EB245C", "红挂旗 / 树身洋红花环 / 漂浮彩带"),
    ("Y1",      "F8D842", "黄挂旗 / 树顶金星 / 金花环 / 红紫礼盒丝带"),
    ("F2",      "47E5FA", "青挂旗 / 漂浮青彩带"),
    ("F1",      "5BE16A", "绿挂旗（J2:K4 与 CG2:CH4）"),
    ("F3",      "EF5CC3", "粉挂旗（M2:N3 与 CD2:CE3）与右侧粉彩带"),
    ("M1 / M2", "FCF5C2", "左上角弯月淡奶油黄（K5:N10，内侧弧边用暖金 M2 #F7E56C，外圈光晕 #1E2343）"),
    ("G1",      "57E484", "圣诞树·最亮绿（左侧受光高光叶面）"),
    ("G2",      "2BB35E", "圣诞树·中亮绿（中左过渡叶面）"),
    ("G3",      "1E8644", "圣诞树·标准深绿（树身主体绿色，同时是大部分彩灯位的底色）"),
    ("G4",      "11562B", "圣诞树·暗影墨绿（右侧背光叶面）"),
    ("W4",      "CFECFA", "树枝末端冰蓝积雪（每层树枝最外端 2~3 格）"),
    ("O1",      "F08D33", "树身斜向花环暖橙色 / 右侧橙礼盒主体"),
    ("W1",      "FEFEFE", "纯白（树身拐杖糖、圣诞老人胡须帽边、雪人身体、蓝礼盒丝带）"),
    ("W2",      "FEFCEE", "树顶五角星暖白中心（AW4, AU5, AV5, AW5, AV6）"),
    ("Y2",      "E9A10A", "树顶五角星外沿暗金色"),
    ("K1/K2/K3","733E1E", "树干中棕（AU41:AV45；左亮面 K1 #94562E，右暗面 K3 #4A2611）"),
    ("R2 / R3", "D42546", "圣诞老人红帽红衣 / 雪人红围巾 / 红礼盒（暗面 R3 #880E17）"),
    ("P0 / R4", "F3B87A", "圣诞老人脸部肤色（右脸颊腮红 U37 用粉红 R4 #EF6289）"),
    ("K4 / K5", "AA4B0C", "左下角礼物袋棕色（暗部 K5 #712F11，雪人树枝手 #6B2F19）"),
    ("B1 / B2", "264ACD", "树底蓝色礼盒（亮面 B2 #4480EE，丝带 W1 #FEFEFE）"),
    ("P1 / P2", "6815CE", "树底紫色礼盒（亮面 P2 #964DD8，丝带 Y1 #F8D842）"),
    ("D1",      "1D2738", "雪人礼帽/眼/纽扣 & 圣诞老人眼/腰带/靴子"),
    ("O2",      "EA6A1F", "雪人胡萝卜鼻子（BX39:BZ39）"),
]
for code, hx, desc in key_palette:
    r_v, g_v, b_v = hex_to_rgb(hx)
    s2_heights[cur_r] = 22
    s2_merge(cur_r, 2, cur_r, 2, code, XF_TD_B)
    sw_xf = get_xf(F_T_SWATCH_L if is_dark_hex(hx) else F_T_SWATCH_D, get_fill(hx), B_CARD, 0, "center", "center")
    s2_merge(cur_r, 3, cur_r, 3, code.split("/")[0].strip(), sw_xf)
    s2_merge(cur_r, 4, cur_r, 4, f"#{hx}", XF_CODE_BOX)
    s2_merge(cur_r, 5, cur_r, 5, f"RGB({r_v},{g_v},{b_v})", XF_TD_C)
    s2_merge(cur_r, 6, cur_r, 7, desc, XF_TD_L)
    cur_r += 1
s2_heights[cur_r] = 12; cur_r += 1

# ---- 第 4 步：110 颗彩灯公式与自定义数字格式 ----
cur_r = add_section(cur_r, "第 4 步｜批量部署 110 颗树身彩灯公式 & 自定义数字格式（最核心！）")
s2_heights[cur_r] = 40
s2_merge(cur_r, 2, cur_r, 7,
         "📌 批量操作法（1 分钟搞定 110 格）：将下方 3 组坐标依次复制 → 粘贴到左上角「名称框」→ 按回车即可一次选中该组全部彩灯格 → 点击顶部公式编辑栏 → 粘贴下方彩灯公式 → 按下【Ctrl + Enter】批量写入！（切记是 Ctrl+Enter，不是普通 Enter！）",
         XF_WARN_BOX)
cur_r += 1

cur_r = add_table_header(cur_r, [(2, 2, "彩灯选区批次"), (3, 7, "精确坐标清单（双击本单元格全选复制 → 粘贴到左上角名称框按回车）")])
for idx_b, batch in enumerate(BULB_BATCHES, 1):
    s2_heights[cur_r] = 36
    s2_merge(cur_r, 2, cur_r, 2, f"第 {idx_b} 组\n({batch.count(',')+1} 格)", XF_TD_B)
    s2_merge(cur_r, 3, cur_r, 7, batch, XF_CODE_B)
    cur_r += 1

s2_heights[cur_r] = 48
s2_merge(cur_r, 2, cur_r, 2, "彩灯统一公式\n(双击复制)", XF_TD_B)
s2_merge(cur_r, 3, cur_r, 7, "=" + BULB_FORMULA, XF_CODE_BOX)
cur_r += 1

s2_heights[cur_r] = 42
s2_merge(cur_r, 2, cur_r, 2, "自定义数字格式\n(把数字变圆点)", XF_TD_B)
s2_merge(cur_r, 3, cur_r, 4, '"●";"●";"●";""', XF_CODE_B)
s2_merge(cur_r, 5, cur_r, 7, "选中全部 3 组彩灯格 → 按 Ctrl+1 打开单元格格式 →「数字 → 自定义」→ 类型输入左侧格式串 →「字体」设为微软雅黑 8 号加粗 →「对齐」水平垂直居中！", XF_TD_L)
cur_r += 1

cur_r = add_table_header(cur_r, [(2, 2, "灯光模式"), (3, 4, "公式对应逻辑"), (5, 7, "实际呈现效果")])
mode_notes = [
    ("模式 1（C50=1）", "CHOOSE(RANDBETWEEN(1,6),1,2,3,4,5,\"\")", "五彩随机闪烁：每颗灯独立在红/金/青/粉紫/翠绿/灭 6 态间随机跳动。"),
    ("模式 2（C50=2）", "CHOOSE(MOD(ROW()+COLUMN()+$K$50,6)+1,...)", "彩虹斜波流水：按「行号+列号+帧号」对 6 取余，形成斜向流动的 6 相位彩虹波浪！"),
    ("模式 3（C50=3）", "MOD($K$50,2)=0 且 行列同奇=金/其余=红", "红金全树呼吸齐闪：偶数帧 74 红 + 36 金同时点亮，奇数帧全部熄灭露出纯绿树身！"),
    ("模式 4（C50=4）", "CHOOSE(RANDBETWEEN(1,3),1,2,\"\")", "经典红金随机闪烁（默认）：每颗灯独立在红/金/灭 3 态间温馨闪烁。"),
]
for m, lg, ef in mode_notes:
    s2_heights[cur_r] = 28
    s2_merge(cur_r, 2, cur_r, 2, m, XF_TD_B)
    s2_merge(cur_r, 3, cur_r, 4, lg, XF_CODE_BOX)
    s2_merge(cur_r, 5, cur_r, 7, ef, XF_TD_L)
    cur_r += 1
s2_heights[cur_r] = 12; cur_r += 1

# ---- 第 5 步：5 组彩灯条件格式 ----
cur_r = add_section(cur_r, "第 5 步｜配置 5 组彩灯条件格式（让 110 颗彩灯真正发光！）")
s2_heights[cur_r] = 34
s2_merge(cur_r, 2, cur_r, 7,
         "📌 操作路径：依次选中第 4 步的 3 组彩灯格（或直接在「条件格式 → 管理规则」中把 3 组坐标合入「应用于」）→ 开始 → 条件格式 → 突出显示单元格规则 → 等于 → 输入下表数值 → 点击下拉选「自定义格式」→ 分别配置「填充」和「字体」颜色：",
         XF_TD_L)
cur_r += 1

cur_r = add_table_header(cur_r, [(2, 2, "等于值"), (3, 3, "发光实效"), (4, 4, "灯座填充色"), (5, 5, "灯珠字体色"), (6, 7, "字号与样式设置")])
bulb_cf_spec = [
    ("1（红灯）",  "350814", "FF2A6D", "RGB(53,8,20)",   "RGB(255,42,109)", "微软雅黑 8 号 加粗（深酒红灯座 + 霓虹玫红灯珠）"),
    ("2（金灯）",  "362F10", "FFE066", "RGB(54,47,16)",  "RGB(255,224,102)", "微软雅黑 8 号 加粗（暗橄榄金灯座 + 暖金灯珠）"),
    ("3（青灯）",  "103034", "5CEEF2", "RGB(16,48,52)",  "RGB(92,238,242)",  "微软雅黑 8 号 加粗（深青灯座 + 冰青霓虹灯珠）"),
    ("4（粉紫灯）","340F28", "F761B0", "RGB(52,15,40)",  "RGB(247,97,176)",  "微软雅黑 8 号 加粗（深紫灯座 + 亮粉灯珠）"),
    ("5（翠绿灯）","143A1C", "77E8A7", "RGB(20,58,28)",  "RGB(119,232,167)", "微软雅黑 8 号 加粗（深翠绿灯座 + 荧光薄荷灯珠）"),
]
for val_s, bg_h, fg_h, bg_rgb, fg_rgb, desc in bulb_cf_spec:
    s2_heights[cur_r] = 28
    s2_merge(cur_r, 2, cur_r, 2, val_s, XF_TD_B)
    demo_font = get_font("微软雅黑", 11, "FF" + fg_h, True)
    demo_xf   = get_xf(demo_font, get_fill(bg_h), B_CARD, 0, "center", "center")
    s2_merge(cur_r, 3, cur_r, 3, "●", demo_xf)
    s2_merge(cur_r, 4, cur_r, 4, f"#{bg_h}\n{bg_rgb}", XF_CODE_BOX)
    s2_merge(cur_r, 5, cur_r, 5, f"#{fg_h}\n{fg_rgb}", XF_CODE_BOX)
    s2_merge(cur_r, 6, cur_r, 7, desc, XF_TD_L)
    cur_r += 1
s2_heights[cur_r] = 12; cur_r += 1

# ---- 第 6 步：树顶五角星十字闪烁 ----
cur_r = add_section(cur_r, "第 6 步｜制作树顶五角星十字闪烁特效（5 个单元格）")
cur_r = add_table_header(cur_r, [(2, 2, "单元格"), (3, 3, "基础底色"), (4, 4, "数字格式"), (5, 5, "输入公式（双击复制）"), (6, 7, "条件格式设置（十字交替闪烁）")])
star_rows = [
    ("AV4", "F8D842", '"✦";"✦";"✦";""', '=IF(MOD($K$50,2)=0,1,2)', "默认字色纯白 #FFFFFF（奇数帧显金底白星）；添加条件格式「等于 1」→ 填充 #362F10、字色 #FFE066 宋体11粗。"),
    ("AV5, AV6", "FEFCEE", "常规", '=IF(MOD($K$50,2)=0,"✦","")', "奇数帧留白发暖白光；添加条件格式「等于 \"✦\"」→ 填充 #362F10、字色 #FFE066 宋体11粗（偶数帧亮竖轴星芒）。"),
    ("AU5, AW5", "FEFCEE", "常规", '=IF(MOD($K$50,2)=1,"✦","")', "偶数帧留白发暖白光；添加条件格式「等于 \"✦\"」→ 填充 #362F10、字色 #FFE066 宋体11粗（奇数帧亮左右星芒）。"),
]
for rng_s, hx, nf, fm, desc in star_rows:
    s2_heights[cur_r] = 42
    s2_merge(cur_r, 2, cur_r, 2, rng_s, XF_TD_B)
    sw_xf = get_xf(F_T_SWATCH_D, get_fill(hx), B_CARD, 0, "center", "center")
    s2_merge(cur_r, 3, cur_r, 3, f"#{hx}", sw_xf)
    s2_merge(cur_r, 4, cur_r, 4, nf, XF_CODE_B)
    s2_merge(cur_r, 5, cur_r, 5, fm, XF_CODE_BOX)
    s2_merge(cur_r, 6, cur_r, 7, desc, XF_TD_L)
    cur_r += 1
s2_heights[cur_r] = 12; cur_r += 1

# ---- 第 7 步：74 格夜空闪烁星雪 ----
cur_r = add_section(cur_r, "第 7 步｜制作 74 格夜空星光与飘雪特效（受 BZ50 开关控制）")
cur_r = add_table_header(cur_r, [(2, 2, "星空选区批次"), (3, 7, "精确坐标清单（双击复制 → 粘贴到名称框按回车 → 批量填公式按 Ctrl+Enter）")])
for idx_s, batch in enumerate(SKY_BATCHES, 1):
    s2_heights[cur_r] = 36
    s2_merge(cur_r, 2, cur_r, 2, f"星空第 {idx_s} 组\n({batch.count(',')+1} 格)", XF_TD_B)
    s2_merge(cur_r, 3, cur_r, 7, batch, XF_CODE_B)
    cur_r += 1

s2_heights[cur_r] = 36
s2_merge(cur_r, 2, cur_r, 2, "星空飘雪公式\n(双击复制)", XF_TD_B)
s2_merge(cur_r, 3, cur_r, 7, "=" + SKY_FORMULA, XF_CODE_BOX)
cur_r += 1

cur_r = add_table_header(cur_r, [(2, 2, "条件格式"), (3, 3, "实效预览"), (4, 4, "等于内容"), (5, 5, "字体颜色"), (6, 7, "关键注意事项")])
sky_cf_spec = [
    ("规则 A（星芒）", "0A102C", "F0FAFF", "✦", '"✦"', "#F0FAFF\nRGB(240,250,255)", "宋体 10 号加粗；⚠️ 切记「不要设置填充色」！保持无填充，才能保留夜空和极光原本底色！"),
    ("规则 B（星点）", "0A102C", "FFF29C", "•", '"•"', "#FFF29C\nRGB(255,242,156)", "微软雅黑 11 号加粗；⚠️ 同样「不要设置填充色」！当 BZ50 改为 0 时，74 格全部变空熄灭。"),
]
for lbl, bg_h, fg_h, glyph, eq_s, fg_s, desc in sky_cf_spec:
    s2_heights[cur_r] = 34
    s2_merge(cur_r, 2, cur_r, 2, lbl, XF_TD_B)
    demo_f = get_font("宋体" if glyph == "✦" else "微软雅黑", 12, "FF" + fg_h, True)
    demo_xf = get_xf(demo_f, get_fill(bg_h), B_CARD, 0, "center", "center")
    s2_merge(cur_r, 3, cur_r, 3, glyph, demo_xf)
    s2_merge(cur_r, 4, cur_r, 4, eq_s, XF_CODE_B)
    s2_merge(cur_r, 5, cur_r, 5, fg_s, XF_CODE_BOX)
    s2_merge(cur_r, 6, cur_r, 7, desc, XF_TD_L)
    cur_r += 1
s2_heights[cur_r] = 12; cur_r += 1

# ---- 第 8 步：验收与 DIY ----
cur_r = add_section(cur_r, "第 8 步｜最终验收清单 & 成就感升级 DIY 玩法")
cur_r = add_table_header(cur_r, [(2, 3, "检查项目 / DIY 创意"), (4, 7, "验收标准与进阶自定义技巧")])
final_items = [
    ("✅ 验收 1：隐藏网格线", "点击「视图 → 取消勾选网格线」，鼠标点到表外 CV14 隐藏绿框，画面立刻呈现高级像素画质感！"),
    ("✅ 验收 2：测试 4 种灯效", "将 C50 依次改为 1、2、3、4，按住 F9 键（笔记本按 Fn+F9），确认五彩随机、彩虹斜波、红金齐闪、红金随机均流畅切换！"),
    ("✅ 验收 3：测试顶星与飘雪", "观察 K50 奇偶帧切换时树顶五角星是否十字交替闪耀；把 BZ50 改为 0 验证夜空星雪立即关闭、改回 1 重新飘雪。"),
    ("🎨 DIY 1：定制专属祝福语", "直接双击底部横幅 AE49:BN50，可把文字改成「★ MERRY CHRISTMAS TO 某某 ★」或新年祝福，瞬间变身独一无二的电子贺卡！"),
    ("🎨 DIY 2：自由魔改灯珠配色", "在「条件格式 → 管理规则」中修改 1~5 号灯珠的填充/字体色，例如改成全蓝白冰雪风、或粉白樱花圣诞树，玩出你自己的风格！"),
]
for k, v in final_items:
    s2_heights[cur_r] = 30
    s2_merge(cur_r, 2, cur_r, 3, k, XF_TD_BL)
    s2_merge(cur_r, 4, cur_r, 7, v, XF_TD_L)
    cur_r += 1

s2_heights[cur_r] = 12; cur_r += 1
# Bottom Navigation Buttons
s2_heights[cur_r] = 32
s2_merge(cur_r, 2, cur_r, 4, "🎄 返回成品圣诞树（立刻按 F9 体验！）", XF_BTN_TREE)
s2_hyperlinks.append((f"B{cur_r}:D{cur_r}", "圣诞树!CV14", "🎄 返回成品圣诞树", "返回《圣诞树》成品页"))
s2_merge(cur_r, 5, cur_r, 7, "🗺️ 打开 1:1 像素坐标《填色图纸》开始动手！", XF_BTN_BP)
s2_hyperlinks.append((f"E{cur_r}:G{cur_r}", "填色图纸!A1", "🗺️ 打开 1:1 填色图纸", "打开 1:1 坐标填色图纸"))
s2_max_row = cur_r + 1
s2_heights[s2_max_row] = 14

# Fill subtle page background on untouched cells in Sheet 2
s2_rows_xml = []
for r in range(1, s2_max_row + 1):
    ht = s2_heights.get(r, 20)
    c_xmls = []
    for c in range(1, 9):
        ref = cell_ref(r, c)
        if (r, c) in s2_cells:
            val, xf_id = s2_cells[(r, c)]
            if val != "":
                c_xmls.append(f'<c r="{ref}" s="{xf_id}" t="inlineStr"><is><t>{escape(str(val))}</t></is></c>')
            else:
                c_xmls.append(f'<c r="{ref}" s="{xf_id}"/>')
        else:
            c_xmls.append(f'<c r="{ref}" s="{XF_PAGE_BG}"/>')
    s2_rows_xml.append(f'<row r="{r}" ht="{ht}" customHeight="1">' + "".join(c_xmls) + "</row>")

s2_cols_xml = "".join(
    f'<col min="{i+1}" max="{i+1}" width="{w}" customWidth="1"/>'
    for i, w in enumerate(S2_COL_WIDTHS)
)
s2_hl_xml = "".join(
    f'<hyperlink ref="{ref}" location="{esc_attr(loc)}" display="{esc_attr(disp)}" tooltip="{esc_attr(tip)}"/>'
    for ref, loc, disp, tip in s2_hyperlinks
)

sheet2_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:H{s2_max_row}"/>
  <sheetViews>
    <sheetView showGridLines="0" zoomScale="100" workbookViewId="0">
      <selection activeCell="A1" sqref="A1"/>
    </sheetView>
  </sheetViews>
  <sheetFormatPr defaultRowHeight="20"/>
  <cols>{s2_cols_xml}</cols>
  <sheetData>{"".join(s2_rows_xml)}</sheetData>
  <mergeCells count="{len(s2_merges)}">
    {"".join(f'<mergeCell ref="{m}"/>' for m in s2_merges)}
  </mergeCells>
  <hyperlinks>{s2_hl_xml}</hyperlinks>
  <pageSetup orientation="portrait" fitToWidth="1" fitToHeight="0"/>
</worksheet>
"""

# ===========================================================================
# SHEET 3: 填色图纸 (1:1 Same-Coordinate Blueprint A1:CQ47 + Legend Below)
# ===========================================================================
s3_cells = {}
s3_merges = []
s3_heights = {}
s3_hyperlinks = []

def s3_merge(r1, c1, r2, c2, val, xf_id):
    for rr in range(r1, r2 + 1):
        for cc in range(c1, c2 + 1):
            s3_cells[(rr, cc)] = (val if (rr == r1 and cc == c1) else "", xf_id)
    if r1 != r2 or c1 != c2:
        s3_merges.append(f"{cell_ref(r1, c1)}:{cell_ref(r2, c2)}")

# Rows 1..47: EXACT 1:1 coordinate mirror of Sheet 1 A1:CQ47!
for r in range(1, N_ROWS + 1):
    s3_heights[r] = 16.5
    for c in range(1, N_COLS + 1):
        hx = BASE_HEX[r - 1][c - 1]
        code, _ = COLOR_META[hx]
        f_id = F_BP_LIGHT if is_dark_hex(hx) else F_BP_DARK
        if (r, c) in BULB_SET:
            b_id = B_BP_BULB
        elif (r, c) in STAR_SET:
            b_id = B_BP_STAR
        elif (r, c) in SKY_SET:
            b_id = B_BP_SKY
        else:
            b_id = B_NONE
        xf_id = get_xf(f_id, get_fill(hx), b_id, 0, "center", "center", False)
        s3_cells[(r, c)] = (code, xf_id)

# Row 48: spacer
s3_heights[48] = 12

# Row 49-50: Navigation + Marker Legend
s3_heights[49] = 28
s3_merge(49, 2, 49, 13, "📖 返回《制作方法》教程", XF_BTN_BP)
s3_hyperlinks.append(("B49:M49", "制作方法!A1", "📖 返回制作方法", "点击返回详细文字步骤教程"))
s3_merge(49, 15, 49, 26, "🎄 返回《圣诞树》成品", XF_BTN_TREE)
s3_hyperlinks.append(("O49:Z49", "圣诞树!CV14", "🎄 返回圣诞树", "点击返回动态成品页面"))

s3_merge(49, 28, 49, 47, "🔴 玫红粗框 = 110 颗彩灯公式位（底色仍按格内代码填）", get_xf(F_T_BOLD, get_fill("FFF1F2"), B_BP_BULB, 0, "center", "center", True))
s3_merge(49, 49, 49, 67, "🟡 金色粗框 = 5 格顶星十字闪烁位（AV4, AU5:AW5, AV6）", get_xf(F_T_BOLD, get_fill("FEFCE8"), B_BP_STAR, 0, "center", "center", True))
s3_merge(49, 69, 49, 94, "🔵 冰青细框 = 74 格星空飘雪位（只写公式，底色按夜空/极光代码填）", get_xf(F_T_BOLD, get_fill("ECFEFF"), B_BP_SKY, 0, "center", "center", True))

s3_heights[50] = 10
s3_heights[51] = 26
s3_merge(51, 2, 51, 94, "  🎨 1:1 像素色号完整对照总表（本图纸 A1:CQ47 与《圣诞树》坐标 100% 一致，直接对照行列号填色即可！）", XF_SEC_HDR)

# Build deduplicated legend sorted by code
legend_items = []
seen_hex = set()
for hx, cnt in cnt_hex.most_common():
    if hx in seen_hex:
        continue
    seen_hex.add(hx)
    code, desc = COLOR_META[hx]
    r_v, g_v, b_v = hex_to_rgb(hx)
    legend_items.append((code, hx, f"RGB({r_v},{g_v},{b_v})", cnt, desc))

# Display legend in 2 side-by-side columns (Left: cols 2..47, Right: cols 49..94)
s3_heights[52] = 22
for base_c in (2, 49):
    s3_merge(52, base_c,      52, base_c + 3,  "代码", XF_TH)
    s3_merge(52, base_c + 4,  52, base_c + 7,  "色块", XF_TH)
    s3_merge(52, base_c + 8,  52, base_c + 13, "HEX",  XF_TH)
    s3_merge(52, base_c + 14, 52, base_c + 22, "RGB",  XF_TH)
    s3_merge(52, base_c + 23, 52, base_c + 26, "格数", XF_TH)
    s3_merge(52, base_c + 27, 52, base_c + 45, "对应场景元素说明", XF_TH)

half_n = (len(legend_items) + 1) // 2
for i in range(half_n):
    rr = 53 + i
    s3_heights[rr] = 21
    for side, idx_item in ((0, i), (1, i + half_n)):
        if idx_item >= len(legend_items):
            continue
        code, hx, rgb_s, cnt, desc = legend_items[idx_item]
        bc = 2 if side == 0 else 49
        s3_merge(rr, bc,      rr, bc + 3,  code, XF_TD_B)
        sw_xf = get_xf(F_T_SWATCH_L if is_dark_hex(hx) else F_T_SWATCH_D, get_fill(hx), B_CARD, 0, "center", "center")
        s3_merge(rr, bc + 4,  rr, bc + 7,  code, sw_xf)
        s3_merge(rr, bc + 8,  rr, bc + 13, f"#{hx}", XF_CODE_BOX)
        s3_merge(rr, bc + 14, rr, bc + 22, rgb_s, XF_TD_C)
        s3_merge(rr, bc + 23, rr, bc + 26, str(cnt), XF_TD_C)
        s3_merge(rr, bc + 27, rr, bc + 45, desc, XF_TD_L)

s3_max_row = 53 + half_n

s3_rows_xml = []
for r in range(1, s3_max_row + 1):
    ht = s3_heights.get(r, 18)
    c_xmls = []
    for c in range(1, N_COLS + 1):
        if (r, c) in s3_cells:
            ref = cell_ref(r, c)
            val, xf_id = s3_cells[(r, c)]
            if val != "":
                c_xmls.append(f'<c r="{ref}" s="{xf_id}" t="inlineStr"><is><t>{escape(str(val))}</t></is></c>')
            else:
                c_xmls.append(f'<c r="{ref}" s="{xf_id}"/>')
    s3_rows_xml.append(f'<row r="{r}" ht="{ht}" customHeight="1">' + "".join(c_xmls) + "</row>")

s3_hl_xml = "".join(
    f'<hyperlink ref="{ref}" location="{esc_attr(loc)}" display="{esc_attr(disp)}" tooltip="{esc_attr(tip)}"/>'
    for ref, loc, disp, tip in s3_hyperlinks
)

sheet3_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:{cell_ref(s3_max_row, N_COLS)}"/>
  <sheetViews>
    <sheetView showGridLines="1" zoomScale="85" workbookViewId="0">
      <selection activeCell="A1" sqref="A1"/>
    </sheetView>
  </sheetViews>
  <sheetFormatPr defaultColWidth="3.0" defaultRowHeight="16.5"/>
  <cols>
    <col min="1" max="{N_COLS}" width="3.0" customWidth="1"/>
  </cols>
  <sheetData>{"".join(s3_rows_xml)}</sheetData>
  <mergeCells count="{len(s3_merges)}">
    {"".join(f'<mergeCell ref="{m}"/>' for m in s3_merges)}
  </mergeCells>
  <hyperlinks>{s3_hl_xml}</hyperlinks>
  <pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0"/>
</worksheet>
"""

# ===========================================================================
# Build xl/styles.xml
# ===========================================================================
DXFS = [
    {"fill": "FF350814", "font_color": "FFFF2A6D", "font_name": "微软雅黑", "size": 8,  "bold": True},
    {"fill": "FF362F10", "font_color": "FFFFE066", "font_name": "微软雅黑", "size": 8,  "bold": True},
    {"fill": "FF103034", "font_color": "FF5CEEF2", "font_name": "微软雅黑", "size": 8,  "bold": True},
    {"fill": "FF340F28", "font_color": "FFF761B0", "font_name": "微软雅黑", "size": 8,  "bold": True},
    {"fill": "FF143A1C", "font_color": "FF77E8A7", "font_name": "微软雅黑", "size": 8,  "bold": True},
    {"fill": "FF362F10", "font_color": "FFFFE066", "font_name": "宋体",     "size": 11, "bold": True},
    {"fill": None,       "font_color": "FFF0FAFF", "font_name": "宋体",     "size": 10, "bold": True},
    {"fill": None,       "font_color": "FFFFF29C", "font_name": "微软雅黑", "size": 11, "bold": True},
]

numfmts_xml = (
    f'<numFmts count="{len(NUMFMTS)}">'
    + "".join(f'<numFmt numFmtId="{nid}" formatCode="{esc_attr(code)}"/>' for nid, code in NUMFMTS)
    + "</numFmts>"
)

fonts_xml_items = []
for name, size, color, bold, outline, underline in fonts:
    parts = []
    if bold:
        parts.append("<b/>")
    if underline:
        parts.append("<u/>")
    if outline:
        parts.append("<outline/>")
    parts.append(f'<sz val="{size}"/>')
    parts.append(f'<color rgb="{color}"/>')
    parts.append(f'<name val="{esc_attr(name)}"/>')
    fonts_xml_items.append("<font>" + "".join(parts) + "</font>")
fonts_xml = f'<fonts count="{len(fonts)}">' + "".join(fonts_xml_items) + "</fonts>"

fills_xml_items = []
for fval in fills:
    if fval is None:
        fills_xml_items.append('<fill><patternFill patternType="none"/></fill>')
    elif fval == "gray125":
        fills_xml_items.append('<fill><patternFill patternType="gray125"/></fill>')
    else:
        fills_xml_items.append(
            f'<fill><patternFill patternType="solid"><fgColor rgb="{fval}"/><bgColor indexed="64"/></patternFill></fill>'
        )
fills_xml = f'<fills count="{len(fills)}">' + "".join(fills_xml_items) + "</fills>"

borders_xml_items = []
for left, right, top, bottom in borders:
    def side_xml(tag, spec_s):
        if spec_s is None:
            return f"<{tag}/>"
        st, col = spec_s
        return f'<{tag} style="{st}"><color rgb="{col}"/></{tag}>'
    borders_xml_items.append(
        "<border>"
        + side_xml("left", left)
        + side_xml("right", right)
        + side_xml("top", top)
        + side_xml("bottom", bottom)
        + "<diagonal/></border>"
    )
borders_xml = f'<borders count="{len(borders)}">' + "".join(borders_xml_items) + "</borders>"

xfs_xml_items = []
for font_id, fill_id, border_id, num_fmt_id, h_align, v_align, wrap in xfs:
    attrs = (
        f'numFmtId="{num_fmt_id}" fontId="{font_id}" fillId="{fill_id}" borderId="{border_id}" xfId="0"'
        f' applyFont="1" applyFill="1" applyBorder="{"1" if border_id else "0"}"'
        f' applyNumberFormat="{"1" if num_fmt_id else "0"}"'
    )
    if h_align or v_align or wrap:
        w_attr = ' wrapText="1"' if wrap else ""
        al = f'<alignment horizontal="{h_align or "center"}" vertical="{v_align or "center"}"{w_attr}/>'
        xfs_xml_items.append(f'<xf {attrs} applyAlignment="1">{al}</xf>')
    else:
        xfs_xml_items.append(f'<xf {attrs}/>')
xfs_xml = f'<cellXfs count="{len(xfs)}">' + "".join(xfs_xml_items) + "</cellXfs>"

dxfs_xml_items = []
for d in DXFS:
    f_parts = []
    if d["bold"]:
        f_parts.append("<b/>")
    f_parts.append(f'<sz val="{d["size"]}"/>')
    f_parts.append(f'<color rgb="{d["font_color"]}"/>')
    f_parts.append(f'<name val="{esc_attr(d["font_name"])}"/>')
    font_el = "<font>" + "".join(f_parts) + "</font>"
    fill_el = ""
    if d["fill"]:
        fill_el = (
            f'<fill><patternFill patternType="solid">'
            f'<fgColor rgb="{d["fill"]}"/><bgColor rgb="{d["fill"]}"/>'
            f'</patternFill></fill>'
        )
    dxfs_xml_items.append(f"<dxf>{font_el}{fill_el}</dxf>")
dxfs_xml = f'<dxfs count="{len(DXFS)}">' + "".join(dxfs_xml_items) + "</dxfs>"

styles_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  {numfmts_xml}
  {fonts_xml}
  {fills_xml}
  {borders_xml}
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  {xfs_xml}
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
  {dxfs_xml}
</styleSheet>
"""

# ===========================================================================
# Package boilerplate (3 worksheets)
# ===========================================================================
content_types_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>
"""

root_rels_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
"""

workbook_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <workbookPr defaultThemeVersion="166925"/>
  <bookViews>
    <workbookView xWindow="0" yWindow="0" windowWidth="24000" windowHeight="15000"/>
  </bookViews>
  <sheets>
    <sheet name="圣诞树" sheetId="1" r:id="rId1"/>
    <sheet name="制作方法" sheetId="2" r:id="rId2"/>
    <sheet name="填色图纸" sheetId="3" r:id="rId3"/>
  </sheets>
  <calcPr calcId="191029" fullCalcOnLoad="1"/>
</workbook>
"""

workbook_rels_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
"""

desktop_dir = os.path.join(os.path.expanduser("~"), "Desktop")
if args.output:
    out_path = os.path.abspath(args.output)
elif args.desktop:
    out_path = os.path.join(desktop_dir, "圣诞树.xlsx")
else:
    out_path = os.path.join(SCRIPT_DIR, "圣诞树.xlsx")
os.makedirs(os.path.dirname(out_path), exist_ok=True)

with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
    zf.writestr("[Content_Types].xml", content_types_xml)
    zf.writestr("_rels/.rels", root_rels_xml)
    zf.writestr("xl/workbook.xml", workbook_xml)
    zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml)
    zf.writestr("xl/styles.xml", styles_xml)
    zf.writestr("xl/worksheets/sheet1.xml", sheet1_xml)
    zf.writestr("xl/worksheets/sheet2.xml", sheet2_xml)
    zf.writestr("xl/worksheets/sheet3.xml", sheet3_xml)

print(f"Wrote {out_path} ({os.path.getsize(out_path):,} bytes)")
print(f"Styles: fonts={len(fonts)}, fills={len(fills)}, borders={len(borders)}, xfs={len(xfs)}, dxfs={len(DXFS)}")
print(f"Sheet 1 (圣诞树): 54x95, merges={len(S1_MERGES)}, hyperlink CH50:CN50 -> 制作方法!A1")
print(f"Sheet 2 (制作方法): {s2_max_row}x8, merges={len(s2_merges)}, hyperlinks={len(s2_hyperlinks)}")
print(f"Sheet 3 (填色图纸): {s3_max_row}x95, merges={len(s3_merges)}, hyperlinks={len(s3_hyperlinks)}, legend={len(legend_items)} colors")

if args.shortcut and sys.platform == "win32":
    lnk_path = os.path.join(desktop_dir, "圣诞树.lnk")
    ps = (
        f'$ws = New-Object -ComObject WScript.Shell; '
        f'$s = $ws.CreateShortcut("{lnk_path}"); '
        f'$s.TargetPath = "{out_path}"; '
        f'$s.WorkingDirectory = "{os.path.dirname(out_path)}"; '
        f'$s.Description = "Excel 动态像素风圣诞树（按住 F9 闪烁）"; '
        f'$s.Save()'
    )
    subprocess.run(["powershell", "-NoProfile", "-Command", ps], check=True)
    print(f"Created desktop shortcut: {lnk_path}")
