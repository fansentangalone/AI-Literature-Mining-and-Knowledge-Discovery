"""独立运行本文件，从 VOSviewer 保存的 CNKI_map.txt 生成本库的关键词聚类图。
依赖 matplotlib。把脚本放进项目的 02_Scripts 文件夹，或直接放在对应的 map.txt 旁。
图中每个数是含该词的文献篇数。一篇文献可对应多个关键词，不能将条形相加作总篇数。
"""
from pathlib import Path
from collections import defaultdict
import csv
import math

import matplotlib as mpl
mpl.use("Agg")                       # 直接保存，不需要图形窗口
import matplotlib.pyplot as plt
from matplotlib import font_manager

数据库 = "CNKI"
同时导出矢量图 = False  # 改为 True 时额外保存 PDF 和 SVG
# 主题是根据本次聚类成员人工归纳的，可以修改。重新聚类后请核对编号与主题。
# \n 表示在图中换行。颜色按 VOSviewer 中的聚类编号设置。
主题 = {
    1: '情绪识别与\n注意力模型',
    2: '机器学习与\n多模态应用',
    3: '运动想象与\n脑机接口',
    4: '癫痫检测与\n卷积方法',
    5: '特征提取与\n癫痫发作预测',
}
颜色 = {1: "#CE5051", 2: "#248658", 3: "#357ABC", 4: "#B88712", 5: "#8962AF"}


def 确定路径():
    这里 = Path(__file__).resolve().parent
    项目 = 这里.parent if 这里.name.lower() == "02_scripts" else 这里
    文件名 = 数据库 + "_map.txt"
    来源 = 项目 / "03_Figures" / "关键词共现" / 文件名
    if not 来源.is_file():
        来源 = 这里 / 文件名
        if not 来源.is_file():
            raise FileNotFoundError(f"请把 {文件名} 放在项目的 03_Figures/关键词共现 或脚本旁边。")
        if 这里.parent.name == "03_Figures":
            项目 = 这里.parent.parent
    return 来源, 项目 / "03_Figures" / "关键词聚类"


def 读取数据(来源):
    # 每一行已经代表一个关键词，不能把行数或 Total link strength 当作词频。
    组 = defaultdict(list)
    已读取 = set()
    with 来源.open("r", encoding="utf-8-sig", newline="") as f:
        表 = csv.DictReader(f, delimiter="\t")
        必需列 = {"cluster", "label", "weight<Occurrences>"}
        if not 必需列.issubset(表.fieldnames or []):
            raise ValueError("请使用 VOSviewer 的 Save Map 导出的 map.txt，检查聚类及篇数字段。")
        for 行号, 行 in enumerate(表, 2):
            词 = (行["label"] or "").strip()
            编号 = int(行["cluster"])
            篇数 = float(行["weight<Occurrences>"])
            if not 词 or 词 in 已读取 or not 篇数.is_integer() or 篇数 < 1:
                raise ValueError(f"第 {行号} 行有重复词、空词或无效篇数，请检查原文件。")
            已读取.add(词)
            组[编号].append((词, int(篇数)))
    if not 组:
        raise ValueError("文件中没有关键词。")
    for 词组 in 组.values():
        词组.sort(key=lambda 记录: -记录[1])     # 同篇数时保留原文件次序
    return 组


def 绘图(组):
    字体库 = {字.name for 字 in font_manager.fontManager.ttflist}
    候选 = ["Microsoft YaHei", "Noto Sans CJK SC", "PingFang SC", "SimHei", "SimSun"]
    字体 = next((名 for 名 in 候选 if 名 in 字体库), None)
    if not 字体:
        raise RuntimeError("没有可用的中文字体，请安装微软雅黑或思源黑体。")
    mpl.rcParams.update({"font.family": "sans-serif", "font.sans-serif": [字体, "Arial", "DejaVu Sans"], "font.size": 9, "pdf.fonttype": 42,
                         "svg.fonttype": "none", "axes.unicode_minus": False})
    主色, 次色 = "#172E43", "#485F72"
    词数 = sum(len(词组) for 词组 in 组.values())
    最大值 = max(值 for 词组 in 组.values() for _, 值 in 词组)
    步长 = 5 if 最大值 <= 35 else 10
    上限 = math.ceil(最大值 / 步长) * 步长
    # 用印刷点排版。各组共用同一条从零起算的横轴，图高随关键词数变化。
    宽 = 160 * 72 / 25.4
    行高 = 15.6 if 词数 <= 20 else 13.6
    组间距 = 13
    起点 = 183 if 数据库 == "CNKI" else 201
    绘图区宽 = 宽 - 起点 - 21
    比例 = 绘图区宽 / 上限
    顶 = 49
    底 = 顶 + 词数 * 行高 + (len(组) - 1) * 组间距
    高 = 底 + 10
    fig, ax = plt.subplots(figsize=(宽 / 72, 高 / 72), facecolor="white")
    fig.subplots_adjust(left=0, right=1, bottom=0, top=1)
    ax.set(xlim=(0, 宽), ylim=(高, 0))
    ax.set_axis_off()

    def 写字(x, y, 内容, 大小=9, 色=主色, 对齐="left", 粗=False):
        return ax.text(x, y, 内容, ha=对齐, va="center", color=色, fontsize=大小,
                       fontweight="bold" if 粗 else "normal", linespacing=1.22)

    写字(7, 15, f"{数据库} 关键词聚类", 12.5, 粗=True)
    写字(7, 33, f"{len(组)} 个聚类   /   {词数} 个关键词", 8.5, 次色)
    写字(起点, 15, "包含该关键词的文献数（篇）", 9.5, 粗=True)
    for 刻度 in range(0, 上限 + 1, 步长):
        x = 起点 + 刻度 * 比例
        写字(x, 33, str(刻度), 8.3, 次色, "center")
        ax.vlines(x, 40, 44, color="#8799A7", linewidth=0.6)
    ax.hlines(44, 起点, 起点 + 绘图区宽, color="#8799A7", linewidth=0.65)
    ax.vlines(起点, 44, 底, color="#B2BFC9", linewidth=0.6)

    y = 顶
    for 编号 in sorted(组):
        列表 = 组[编号]
        色 = 颜色.get(编号, "#657687")
        中心 = y + 行高 * len(列表) / 2
        名称 = 主题.get(编号, "待命名")
        # 左侧是主题，右侧是该类所有关键词的文献篇数。
        ax.vlines(8, y + 1, y + 行高 * len(列表) - 1, color=色, linewidth=2.3)
        写字(15, 中心 - (13 if "\n" in 名称 else 8), f"聚类 {编号}", 8.1, 次色)
        写字(15, 中心 + 6, 名称, 9.1, 粗=True)
        for 词, 篇数 in 列表:
            行中心 = y + 行高 / 2
            写字(起点 - 7, 行中心, 词, 8.9, 主色, "right")
            ax.barh(行中心, 篇数 * 比例, left=起点, height=行高 * 0.55,
                    color=色, edgecolor="none")
            写字(起点 + 篇数 * 比例 + 4, 行中心, str(篇数), 8.6, 粗=True)
            y += 行高
        y += 组间距
    return fig


def main():
    来源, 目录 = 确定路径()
    组 = 读取数据(来源)
    print("读取文件", 来源)
    for 编号 in sorted(组):
        print(f"聚类 {编号}，共 {len(组[编号])} 个词", 组[编号])
    图 = 绘图(组)
    目录.mkdir(parents=True, exist_ok=True)
    输出 = 目录 / (数据库 + "_关键词聚类与篇数.png")
    图.savefig(输出, dpi=720, facecolor="white", metadata={"Software": None})
    if 同时导出矢量图:
        图.savefig(输出.with_suffix(".pdf"))
        图.savefig(输出.with_suffix(".svg"))
    plt.close(图)
    print("已保存", 输出)


if __name__ == "__main__":
    main()
