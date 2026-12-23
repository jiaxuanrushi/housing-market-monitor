# -*- coding: utf-8 -*-
"""
reporting/theme.py
统一视觉主题：matplotlib 中文字体与配色（沿用 04_Python/08_visualization.py 与 10_build_ppt.py 的品牌色）。
"""
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager as fm

NAVY = "#1F3864"
TEAL = "#2E86AB"
GOLD = "#C9A227"
RED = "#C0392B"
GREEN = "#1E8449"
GRAY = "#9AA5B1"
LIGHT = "#D6DCE5"
PALE = "#EEF2F7"
AMBER = "#D68910"

_FONT_CANDS = [
    "C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/simhei.ttf", "C:/Windows/Fonts/simsun.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
]
FONT_PATH = next((p for p in _FONT_CANDS if Path(p).exists()), None)
if FONT_PATH:
    fm.fontManager.addfont(FONT_PATH)
    FONT_NAME = fm.FontProperties(fname=FONT_PATH).get_name()
else:
    FONT_NAME = "DejaVu Sans"

plt.rcParams["font.sans-serif"] = [FONT_NAME, "Microsoft YaHei", "SimHei", "Noto Sans CJK JP", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False
plt.rcParams["figure.dpi"] = 150
plt.rcParams["savefig.dpi"] = 150
plt.rcParams["axes.edgecolor"] = "#BBBBBB"
plt.rcParams["axes.linewidth"] = 0.8
plt.rcParams["axes.grid"] = True
plt.rcParams["grid.color"] = "#E6E6E6"
plt.rcParams["grid.linewidth"] = 0.7
plt.rcParams["axes.axisbelow"] = True
plt.rcParams["font.size"] = 10


def save(fig, path, tight=True):
    if tight:
        fig.tight_layout()
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(path, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return path