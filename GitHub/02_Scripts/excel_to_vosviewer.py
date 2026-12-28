"""放入 02_Scripts 后运行，将 Excel 中的规范关键词导出为 VOSviewer 文件。

输入：04_筛选结果/脑电文献清洗与统计.xlsx → 关键词拆行
输出：03_Figures/关键词共现/ 下的四个 TXT 文件
依赖：openpyxl，与 clean_txt.py 相同。
"""

import csv
from collections import Counter, defaultdict
from itertools import combinations
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import load_workbook


# 1. 按项目目录定位文件。PyCharm 的工作目录可以是任意文件夹。
项目目录 = Path(__file__).resolve().parent.parent
输入文件 = 项目目录 / "04_筛选结果" / "脑电文献清洗与统计.xlsx"
输出目录 = 项目目录 / "03_Figures" / "关键词共现"

# 每个词至少出现在多少篇文献中才有资格进入网络。
最低词频 = {"CNKI": 3, "WoS": 7}
排除词 = {"CNKI": {"脑电", "深度学习"}, "WoS": {"EEG", "deep learning"}}


def 读取关键词():
    """按数据库和文献编号汇总。同一篇文章的同一个规范词只记录一次。"""
    if not 输入文件.is_file():
        raise FileNotFoundError(f"请确认脚本放在 02_Scripts 文件夹，并检查 Excel 路径：{输入文件}")

    各库关键词 = {库: defaultdict(set) for 库 in 最低词频}
    各库年份 = {库: {} for 库 in 最低词频}
    工作簿 = load_workbook(输入文件, read_only=True, data_only=True)
    try:
        if "关键词拆行" not in 工作簿.sheetnames:
            raise ValueError("Excel 中没有「关键词拆行」工作表，请检查清洗结果。")

        行迭代器 = 工作簿["关键词拆行"].iter_rows(values_only=True)
        表头 = next(行迭代器, ())
        需要的列 = ["编号", "数据库", "规范词", "统计年"]
        for 字段 in 需要的列:
            if 字段 not in 表头:
                raise ValueError(f"「关键词拆行」缺少列：{字段}")
        列号 = [表头.index(字段) for 字段 in 需要的列]

        for 行号, 行 in enumerate(行迭代器, start=2):
            编号, 库, 词, 年份 = (行[i] for i in 列号)
            if all(值 is None for 值 in (编号, 库, 词, 年份)):
                continue
            编号 = str(编号 or "").strip()
            库 = str(库 or "").strip()
            词 = str(词 or "").strip()
            if not 编号 or 库 not in 最低词频:
                raise ValueError(f"第 {行号} 行的编号或数据库有误，请检查。")
            if not 词:
                continue

            各库关键词[库][编号].add(词)
            # 缺年的文章仍参与词频、共现统计，仅在求平均年份时跳过。
            if 年份 in (None, "", "缺年"):
                continue
            try:
                年份 = int(str(年份).strip())
            except ValueError as 错误:
                raise ValueError(f"第 {行号} 行的统计年无法识别：{年份}") from 错误
            if 编号 in 各库年份[库] and 各库年份[库][编号] != 年份:
                raise ValueError(f"同一篇文献 {编号} 出现了不同的统计年，请核对。")
            各库年份[库][编号] = 年份
    finally:
        工作簿.close()
    return 各库关键词, 各库年份


def 生成网络(库, 文章关键词, 文章年份):
    """按篇计算关键词频次、共现次数和平均发表年。"""
    # 2. 先在完整的规范词集合中统计每个词出现的篇数。
    词频 = Counter()
    有效年份 = defaultdict(list)
    for 编号, 词集 in 文章关键词.items():
        词频.update(词集)
        if 编号 in 文章年份:
            for 词 in 词集:
                有效年份[词].append(文章年份[编号])

    候选词 = {
        词 for 词, 篇数 in 词频.items()
        if 篇数 >= 最低词频[库] and 词 not in 排除词[库]
    }

    # 3. 在每篇文献内部两两配对。三个不同的词产生三对，每对各加一次。
    共现次数 = Counter()
    for 词集 in 文章关键词.values():
        本篇入选词 = sorted(词集 & 候选词)
        共现次数.update(combinations(本篇入选词, 2))
    if not 共现次数:
        raise ValueError(f"{库} 没有可用的共现词对，请检查数据库名称和最低词频。")

    # 4. 只给有连线的词编号。按频次降序，同频按名称排序。
    连通词 = {词 for 词对 in 共现次数 for 词 in 词对}
    排序词 = sorted(连通词, key=lambda 词: (-词频[词], 词))
    节点编号 = {词: i for i, 词 in enumerate(排序词, start=1)}

    # input 文件有表头，节点权重是包含该词的文献篇数。
    节点表 = [["id", "label", "weight<Occurrences>", "score<Avg. pub. year>"]]
    for 词 in 排序词:
        年份列表 = 有效年份[词]
        平均年 = round(sum(年份列表) / len(年份列表), 4) if 年份列表 else ""
        节点表.append([节点编号[词], 词, 词频[词], 平均年])

    # network 文件没有表头，每行依次为两个节点编号以及共现篇数。
    连线表 = []
    for (甲, 乙), 次数 in 共现次数.items():
        起点, 终点 = sorted((节点编号[甲], 节点编号[乙]))
        连线表.append([起点, 终点, 次数])
    连线表.sort()

    print(f"\n{库}：有关键词的文献 {len(文章关键词)} 篇，最低词频 {最低词频[库]} 篇")
    print(f"去掉检索词后达标 {len(候选词)} 个，剔除孤立词 {len(候选词 - 连通词)} 个")
    print(f"最终网络：{len(排序词)} 个节点，{len(连线表)} 条连线")
    return 节点表, 连线表


def 保存文本(文件, 数据):
    """VOSviewer 读取 UTF-8 编码、制表符分隔的文本。"""
    with 文件.open("w", encoding="utf-8", newline="") as 文本:
        写入器 = csv.writer(文本, delimiter="\t", lineterminator="\n")
        写入器.writerows(数据)


def main():
    各库关键词, 各库年份 = 读取关键词()
    输出目录.mkdir(parents=True, exist_ok=True)
    # 先生成两库的全部文件，避免某一库计算失败时提前覆盖原有结果。
    with TemporaryDirectory(dir=输出目录) as 临时目录:
        暂存 = Path(临时目录)
        for 库 in 最低词频:
            节点表, 连线表 = 生成网络(库, 各库关键词[库], 各库年份[库])
            保存文本(暂存 / f"{库}_input.txt", 节点表)
            保存文本(暂存 / f"{库}_network.txt", 连线表)
        for 文件 in sorted(暂存.glob("*.txt")):
            文件.replace(输出目录 / 文件.name)
    print("\n四个 TXT 文件已保存到", 输出目录)


if __name__ == "__main__":
    main()
