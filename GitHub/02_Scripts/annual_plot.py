"""用 PyCharm 运行。脚本从清洗结果目录下的 Excel 工作簿统计篇数，生成年度折线图。"""
from pathlib import Path
from collections import Counter
import csv
import os
import sys

from openpyxl import load_workbook
import matplotlib.pyplot as plt

# 1. 不依赖 PyCharm 的工作目录。先运行同目录下的 clean_txt.py。
# 脚本的上一级是 code，再上一级是项目目录。
folder = Path(__file__).resolve().parent.parent
source = folder / "清洗结果" / "脑电文献清洗与统计.xlsx"

# 默认画一张双库对比图。改为 True 时，另外生成 CNKI、WoS 两张单独的图。
分库绘图 = False
# 设为 False 时只保存文件。Windows 使用 Agg 时，单图打开 PNG，多图打开所在文件夹。
自动预览 = True
图片分辨率 = 600


def 保存图组(图组, 任务名):
    """一次运行产生一张图时直接放入 figure，多张图时自动按任务分目录。"""
    目录 = folder / "figure"
    if len(图组) > 1:
        目录 = 目录 / 任务名
    目录.mkdir(parents=True, exist_ok=True)
    for 图名, 图片 in 图组.items():
        文件 = 目录 / f"{图名}.png"
        图片.savefig(文件, dpi=图片分辨率)
        print("图片保存到", 文件)
    return 目录

# 2. 只读取「纳入明细」，其中一行就是一篇文章。
book = load_workbook(source, read_only=True, data_only=True)
sheet = book["纳入明细"]
counts = {"CNKI": Counter(), "WoS": Counter()}
seen = set()
for row in sheet.iter_rows(min_row=2, values_only=True):
    record_id, database, year = row[:3]
    if not record_id:
        continue
    if record_id in seen:
        raise ValueError(f"编号重复，请检查 {record_id}")
    seen.add(record_id)
    if database not in counts:
        raise ValueError(f"数据库列有误，请查看 {record_id}")
    if year in (None, "缺年", ""):
        counts[database]["缺年"] += 1
        continue
    year = int(year)
    if year not in (2024, 2025, 2026):
        raise ValueError(f"年度超出检索范围，请查看 {record_id}")
    counts[database][year] += 1
book.close()

# 3. 准备统计数据。
years = [2024, 2025, 2026]

# 4. 修改这里的颜色和标题，再点运行，就能看到差别。
colors = {"CNKI": "#116C79", "WoS": "#AC4B2A"}
title = ""  # 想在图内放标题时，可改成 "脑电与深度学习年度发文量"。
plt.rcParams.update({"font.family": "Microsoft YaHei", "font.size": 11,
                     "axes.spines.right": False, "axes.spines.top": False,
                     "axes.spines.left": False})


def 绘制年度图(数据库列表):
    fig, ax = plt.subplots(figsize=(8.3, 3.55))
    fig.subplots_adjust(left=.09, right=.98, bottom=.15, top=.73 if title else .85)
    if title:
        fig.suptitle(title)
    ax.set_axisbelow(True)
    ax.grid(axis="y", color="#dae3e7", lw=.8)
    ax.axvspan(2025.54, 2026.29, color="#f8f3ea", zorder=-1)
    # 三张图保持相同的纵轴范围，方便比较。
    largest = max(counts[db][yr] for db in counts for yr in years)
    upper = max(203, int(largest * 1.18))
    ax.set(xlim=(2023.76, 2026.29), ylim=(0, upper), xticks=years,
           xticklabels=["2024", "2025", "2026 年 1—5 月"], ylabel="发文量（篇）")
    ax.set_yticks(range(0, upper, 40 if upper < 300 else 100))
    markers = {"CNKI": "o", "WoS": "s"}
    for db in 数据库列表:
        y = [counts[db][year] for year in years]
        # 完整年度用实线，通向不足一年的时段用虚线。
        ax.plot(years[:2], y[:2], lw=2.5, color=colors[db], marker=markers[db], ms=7, label=db)
        ax.plot(years[1:], y[1:], lw=1.8, color=colors[db], ls="--", marker=markers[db], ms=7)
        for year, value in zip(years, y):
            ax.text(year, value + 8, str(value), ha="center", color=colors[db], fontweight="bold")
    ax.legend(ncol=2, loc="upper center", bbox_to_anchor=(.48, 1.23), frameon=False)
    ax.spines["bottom"].set_color("#aababa")
    ax.tick_params(length=0, pad=6)
    return fig


# 5. 先收集本次要保存的图，再根据实际图数决定目录。
图组 = {"年度发文量": 绘制年度图(["CNKI", "WoS"])}
if 分库绘图:
    for 数据库 in counts:
        图组[f"{数据库}_年度发文量"] = 绘制年度图([数据库])

output = 保存图组(图组, "年度发文量")
with (output / "年度统计.csv").open("w", encoding="utf-8-sig", newline="") as f:
    writer = csv.writer(f)
    writer.writerow(["统计年", "CNKI", "WoS"])
    for year in years + ["缺年"]:
        line = [year, counts["CNKI"][year], counts["WoS"][year]]
        print(*line)
        writer.writerow(line)

if 自动预览 and "--no-show" not in sys.argv:
    if plt.get_backend().lower() == "agg":
        预览路径 = output if len(图组) > 1 else output / "年度发文量.png"
        if os.name == "nt":
            try:
                os.startfile(预览路径)
            except OSError as 错误:
                print("文件已保存，请手动打开", 预览路径, 错误)
        else:
            print("请打开", 预览路径)
    else:
        plt.show()
