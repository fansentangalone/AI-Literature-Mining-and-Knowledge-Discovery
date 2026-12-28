"""读取原始题录，按本次筛选记录生成本地 Excel 工作簿。
本次筛选依据论文附录 A。只需要 Python 和 openpyxl，无需联网。
"""
import hashlib
import re
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

# 脚本位于 02_Scripts，以其父目录为项目目录。
项目目录 = Path(__file__).resolve().parent.parent
数据目录 = 项目目录 / "01_Raw_Data"
知网文件 = "CNKI-20261227133720435.txt"
英文文件 = "savedrecs.txt"


def 找文件(文件名):
    """只从项目的 01_Raw_Data 文件夹读取两份原始 TXT。"""
    路径 = 数据目录 / 文件名
    if not 路径.is_file():
        raise FileNotFoundError(f"未找到 {路径}，请检查 01_Raw_Data 中的文件名。")
    return 路径


def 解析字段(文本):
    """每行开头两位是字段名。WoS 中以三个空格开头的行承接上一行。"""
    字段 = defaultdict(str)
    上一项 = ""
    for 行 in 文本.splitlines():
        if 行.startswith("   ") and 上一项:
            分隔符 = "; " if 上一项 in ("AU", "AF") else " "
            字段[上一项] += 分隔符 + 行.strip()
        elif len(行) > 3 and 行[2] == " ":
            上一项 = 行[:2]
            字段[上一项] = 行[3:].strip()
    return 字段


def 读题录(文件名, 数据库):
    知网 = 数据库 == "CNKI"
    开头 = "RT " if 知网 else "PT "
    前缀 = "C" if 知网 else "W"
    路径 = 找文件(文件名)
    原文 = 路径.read_text(encoding="utf-8-sig")
    全部文献 = []
    for 段落 in re.split(r"(?m)(?=^" + 开头 + ")", 原文):
        if not 段落.startswith(开头):
            continue
        字段 = 解析字段(段落)
        编号 = 前缀 + str(len(全部文献) + 1).zfill(3)
        原年份 = 字段["YR"] if 知网 else 字段["PY"]
        在线日期 = "" if 知网 else 字段["EA"]
        # WoS 优先采用在线年。知网没有年份的记为缺年，保留在其他分析中。
        年份 = 在线日期[-4:] or 原年份
        全部文献.append({
            "编号": 编号, "数据库": 数据库, "统计年": int(年份) if 年份 else "缺年",
            "期刊": 字段["JF"] if 知网 else 字段["SO"],
            "题名": 字段["T1"] if 知网 else 字段["TI"],
            "全部作者": 字段["A1"] if 知网 else 字段["AF"] or 字段["AU"],
            "原始关键词": 字段["K1"] if 知网 else 字段["DE"],
            "原年份": 原年份, "在线日期": 在线日期, "卷期日期": 字段["PD"],
            "DOI": 字段["DO"] if 知网 else 字段["DI"],
            "摘要": 字段["AB"], "文献类型": 字段["RT"] if 知网 else 字段["DT"],
            "来源标识": 字段["LK"] if 知网 else 字段["UT"],
        })
    print(数据库, "读取", len(全部文献), "条，来自", 路径)
    return 全部文献


# 这批文献的筛选决定来自题名、摘要、关键词及撤稿标记。可以逐条对照附录 A。
排除理由 = {
    'C013': '模型检测仪器故障，输入为环境与设备数据',
    'C021': '题名、摘要和关键词均未明确深度学习或具体深度模型',
    'C032': '题名、摘要和关键词均未明确深度学习或具体深度模型',
    'C035': '驾驶预警综述，题录未明确脑电深度模型',
    'C038': '专利布局研究',
    'C083': '题名、摘要和关键词均未明确深度学习或具体深度模型',
    'C086': '期刊作者索引',
    'C103': 'MRI手术路径规划',
    'C110': 'GRU处理坐姿压力，脑电仅参与标注',
    'C111': '题名、摘要和关键词均未明确深度学习或具体深度模型',
    'C114': '题名、摘要和关键词均未明确深度学习或具体深度模型',
    'C117': '题名、摘要和关键词均未明确深度学习或具体深度模型',
    'C124': '题名、摘要和关键词均未明确深度学习或具体深度模型',
    'W026': '数学仿真脑电活动，题录未明确EEG记录',
    'W315': 'DT 标注 Retracted Publication',
}


def 核对输入(文献列表, 校验值):
    # 只核对题名及排列顺序，防止拿另一批文献套用本次的排除编号。
    题名串 = "\n".join(文章["题名"] for 文章 in 文献列表)
    if hashlib.sha256(题名串.encode("utf-8")).hexdigest() != 校验值:
        raise ValueError("题名或顺序与本次原始导出不同。请使用原来的两份 TXT，或重新核对附录中的编号。")


def 查重(文献列表):
    for 列名 in ["DOI", "题名"]:
        相同记录 = defaultdict(list)
        for 文章 in 文献列表:
            值 = 文章[列名].strip().lower()
            if 列名 == "题名":
                值 = re.sub(r"\W", "", 值)
            if 值:
                相同记录[值].append(文章["编号"])
        疑似重复 = [编号组 for 编号组 in 相同记录.values() if len(编号组) > 1]
        print(列名, "重复候选组数", len(疑似重复))
        for 编号组 in 疑似重复:
            print("需要核对", 编号组)
    # 本次只有 C034 和 C112 同题，两文作者、刊名和年份不同，均保留。


def 统一写法(词):
    词 = unicodedata.normalize("NFKC", 词).lower().strip()
    词 = re.sub(r"\s+", " ", 词)
    return 词.replace("–", "-").replace("‑", "-")


def 建立词表(词组):
    对照表 = {}
    for 规范词, 别名 in 词组.items():
        for 词 in [规范词] + 别名.split("|"):
            对照表[统一写法(词)] = 规范词
    return 对照表


def 清洗关键词(原词, 对照表):
    结果 = []
    for 原始词 in re.split("[;；]", 原词):
        词 = 统一写法(原始词)
        词 = 对照表.get(词, 词)
        if 词 and 词 not in 结果:
            结果.append(词)
    return 结果


def 保存表格(纳入文章):
    工作簿 = Workbook()
    主表 = 工作簿.active
    主表.title = "纳入明细"
    表头 = ["编号", "数据库", "统计年", "期刊", "题名", "全部作者", "规范关键词",
          "原始关键词", "原年份", "在线日期", "卷期日期", "DOI", "文献类型", "来源标识", "摘要"]
    主表.append(表头)
    作者表 = 工作簿.create_sheet("作者拆行")
    词表 = 工作簿.create_sheet("关键词拆行")
    作者表.append(["编号", "数据库", "署名", "统计年"])
    词表.append(["编号", "数据库", "规范词", "统计年"])

    for 文章 in 纳入文章:
        对照表 = 中文词表 if 文章["数据库"] == "CNKI" else 英文词表
        关键词 = 清洗关键词(文章["原始关键词"], 对照表)
        文章["规范关键词"] = "; ".join(关键词)
        主表.append([文章[字段] for 字段 in 表头])
        作者们 = [人.strip() for 人 in re.split("[;；]", 文章["全部作者"]) if 人.strip()]
        for 姓名 in dict.fromkeys(作者们):
            作者表.append([文章["编号"], 文章["数据库"], 姓名, 文章["统计年"]])
        for 词 in 关键词:
            词表.append([文章["编号"], 文章["数据库"], 词, 文章["统计年"]])

    for 表 in 工作簿:
        表.freeze_panes = "C2"
        表.auto_filter.ref = 表.dimensions
        表.row_dimensions[1].height = 24
        for 格 in 表[1]:
            格.fill = PatternFill("solid", fgColor="16445B")
            格.font = Font(bold=True, color="FFFFFF")
        宽度 = [12, 12, 12, 38, 65, 42, 55, 55, 12, 16, 18, 40, 26, 36, 80] if 表 == 主表 else [12, 12, 48, 12]
        for i, 宽 in enumerate(宽度, 1):
            表.column_dimensions[get_column_letter(i)].width = 宽

    # 结果保存到项目下的 04_筛选结果 文件夹。再次运行会更新同名工作簿。
    输出 = 项目目录 / "04_筛选结果"
    输出.mkdir(exist_ok=True)
    文件 = 输出 / "脑电文献清洗与统计.xlsx"
    临时文件 = 输出 / "写入中.xlsx"
    工作簿.save(临时文件)
    try:
        临时文件.replace(文件)
    except PermissionError as 错误:
        raise PermissionError("请先关闭正在使用的清洗结果 Excel，再运行一次。") from 错误
    print("已保存到", 文件)


def main():
    # 第一步：从两份 TXT 提取字段，一篇文献对应一个字典。
    中文文献 = 读题录(知网文件, "CNKI")
    英文文献 = 读题录(英文文件, "WoS")
    核对输入(中文文献, "2825018ee54302eec824d480de8ea490e715332d03f7251bdfd25cad9ae59a72")
    核对输入(英文文献, "f10c95b787ad4d943118f901af6a75c30494aa7512c03b3ad03b2958e63f490a")
    全部文献 = 中文文献 + 英文文献

    # 第二步：复核重复候选，按附录的判断保留符合条件的文献。
    查重(全部文献)
    纳入文章 = []
    for 文章 in 全部文献:
        if 文章["编号"] in 排除理由:
            continue
        纳入文章.append(文章)

    # 第三步：检查年度数量，输出 Excel。
    for 库 in ["CNKI", "WoS"]:
        该库 = [文章 for 文章 in 纳入文章 if 文章["数据库"] == 库]
        年度 = Counter(文章["统计年"] for 文章 in 该库)
        print(库, "纳入", len(该库), "篇。年度分布", dict(年度))
    print("共排除", len(全部文献) - len(纳入文章), "条，保留", len(纳入文章), "条")
    保存表格(纳入文章)


# 附表：竖线分隔同组的关键词写法。中英文分别处理。
中文词表 = 建立词表({
    '脑电': '脑电信号|脑电图|脑电图信号|EEG|EEG信号|脑电(EEG)|脑电图(EEG)|脑电信号(EEG)',
    '脑机接口': '脑-机接口|脑机接口系统|脑机接口(BCI)|脑-机接口(BCI)',
    '情绪识别': '情感识别|情绪分类|情感分类|脑电情绪识别|脑电情感识别',
    '运动想象': '运动想象脑电|运动想象(MI)|运动想象脑电信号',
    '深度学习': '深度学习模型|深度学习(DL)',
    '图卷积网络': '图卷积神经网络',
    '癫痫发作预测': '癫痫预测',
    '癫痫发作检测': '癫痫检测',
    '卷积神经网络': '卷积神经网络(CNN)',
    'Transformer': 'transformer',
})
英文词表 = 建立词表({
    'EEG': 'electroencephalography|electroencephalogram|electroencephalograms|electroencephalographic signals|electroencephalography (eeg)|electroencephalogram (eeg)|electroencephalograms (eeg)|eeg signals|eeg signal|electroencephalogram signals|electroencephalography signals|electroencephalogram (eeg) signals|electroencephalographic (eeg) signals|electroencephalography (eeg) signals|eeg (electroencephalography)|eeg (electroencephalogram)',
    'deep learning': 'deep learning (dl)|dl|deep-learning',
    'deep neural network': 'deep neural networks|dnn|dnns|deep neural network (dnn)|deep neural networks (dnns)',
    'CNN': 'convolutional neural network|convolutional neural networks|convolutional neural network (cnn)|convolutional neural networks (cnn)|convolutional neural networks (cnns)|cnns',
    'LSTM': 'long short-term memory|long short term memory|long short-term memory (lstm)|long short term memory (lstm)',
    'BCI': 'brain-computer interfaces|brain-computer interface|brain computer interface|brain computer interfaces|brain-computer interface (bci)|brain computer interface (bci)|brain-computer interfaces (bcis)|brain-computer interfaces (bci)|brain computer interfaces (bci)|bcis',
    'motor imagery': 'motor imagery (mi)|motor imagination|motor imagery eeg',
    'emotion recognition': 'emotion classification|eeg emotion recognition|eeg-based emotion recognition|affective state recognition',
    'seizure detection': 'epileptic seizure detection|epilepsy seizure detection',
    'seizure prediction': 'epileptic seizure prediction|epilepsy seizure prediction',
    'epileptic seizure': 'epileptic seizures',
    'sleep staging': 'sleep stage classification|sleep stage recognition|automatic sleep staging|sleep stage scoring',
    'transformer': 'transformers',
    'machine learning': 'machine learning (ml)',
    'artificial intelligence': 'artificial intelligence (ai)',
    "Alzheimer's disease": "alzheimer’s disease|alzheimer disease|alzheimer's disease (ad)",
})

if __name__ == "__main__":
    main()
