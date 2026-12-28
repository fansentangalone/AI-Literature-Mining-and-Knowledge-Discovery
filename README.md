# 脑电与深度学习研究的文献计量分析

贵州师范大学生命科学学院 · 2026 级研究生  
《AI 赋能生命科学文献挖掘与知识发现》课程结课作业

[**查看 Excel 附表**](GitHub/04_筛选结果/脑电文献清洗与统计.xlsx) · [查看全部图件](GitHub/03_Figures/) · [查看 Python 代码](GitHub/02_Scripts/) · [查看检索式](GitHub/01_Raw_Data/检索式.txt)

## 附表与数据

Excel 工作簿包含纳入明细、作者拆行和关键词拆行三张表，可通过文献编号关联。若浏览器无法预览工作簿，请点击下载按钮后用 Excel 打开。

| 数据库 | 原始记录 | 排除 | 纳入 | 有关键词的记录 |
| --- | ---: | ---: | ---: | ---: |
| CNKI | 129 | 13 | 116 | 115 |
| Web of Science | 388 | 2 | 386 | 369 |
| 合计 | 517 | 15 | 502 | 484 |

CNKI 有 2 条记录缺少年份，保留在纳入明细中，未计入年度图。WoS 优先按在线发表年份统计。2026 年为部分年度，不宜直接与前两个完整年度比较。

![CNKI 与 WoS 年度发文量](GitHub/03_Figures/年度发文量/年度发文量.png)

| 图件 | CNKI | Web of Science |
| --- | --- | --- |
| 关键词共现网络 | [查看网络](GitHub/03_Figures/关键词共现/图2_CNKI关键词共现网络.png) | [查看网络](GitHub/03_Figures/关键词共现/图3_WoS关键词共现网络.png) |
| 关键词聚类与篇数 | [查看聚类](GitHub/03_Figures/关键词聚类/CNKI_关键词聚类与篇数.png) | [查看聚类](GitHub/03_Figures/关键词聚类/WoS_关键词聚类与篇数.png) |
| 关键词时间叠加 | [查看时间叠加图](GitHub/03_Figures/关键词时间叠加/CNKI关键词时间叠加图.png) | [查看时间叠加图](GitHub/03_Figures/关键词时间叠加/WoS关键词时间叠加图.png) |

## 复现方法

下载并解压整个仓库，保留 [GitHub 文件夹](GitHub/) 内四个子目录的相对位置。建议在副本中运行，脚本会更新同名结果文件。测试环境为 Windows、Python 3.14、openpyxl 3.1.5 和 matplotlib 3.11.2。

在仓库根目录打开终端，依次执行以下命令。也可以在 PyCharm 中按相同顺序运行脚本。

~~~shell
python -m pip install openpyxl matplotlib
python GitHub/02_Scripts/clean_txt.py
python GitHub/02_Scripts/annual_plot.py --no-show
python GitHub/02_Scripts/excel_to_vosviewer.py
python GitHub/02_Scripts/CNKI_cluster_plot.py
python GitHub/02_Scripts/WoS_cluster_plot.py
~~~

1. 清洗脚本读取 [原始题录](GitHub/01_Raw_Data/)，核对题名和顺序，应用本次筛选记录，写入 [Excel 工作簿](GitHub/04_筛选结果/脑电文献清洗与统计.xlsx)。更换题录后需要重新核对筛选编号。
2. 年度脚本生成发文量图。网络脚本按篇统计关键词，CNKI 和 WoS 的最低出现篇数分别为 3 和 7。两库分别去除检索主题词及孤立节点。
3. 两个聚类绘图脚本直接读取已保存的 map 文件。共现网络图和时间叠加图由 VOSviewer 导出。如需查看已有网络，可在 VOSviewer 中配对加载 [关键词共现目录](GitHub/03_Figures/关键词共现/) 下同一数据库的 `*_map.txt` 与 `*_network_final.txt` 文件。
