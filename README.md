# Excel-checker

![Python](https://img.shields.io/badge/Python-3.12-blue.svg)
![Pandas](https://img.shields.io/badge/Pandas-2.x-green.svg)
![License](https://img.shields.io/badge/License-MIT-orange.svg)

一个基于 Python 的本地 Excel 名单核对工具，提供图形界面，支持拖拽导入两份表格，按指定主键列进行比对，并自动生成差异报告。

## 项目背景

在表格数据整理中，经常需要核对两份人员名单，例如报名名单与汇总名单、待导入数据与系统底库数据。

使用 Excel 的 VLOOKUP 或筛选功能人工核对时，存在以下问题：

1. 数据量较大时容易出现卡顿；
2. 学号、工号等编号可能丢失前导零，长数字可能变为科学计数法；
3. 单元格前后多余空格容易导致匹配失败；
4. 每次核对都需要重新设置公式并手动整理结果，效率较低。

本项目将上述流程自动化，在本地完成数据清洗、交叉比对和报告导出，不依赖网络，避免数据上传带来的泄露风险。

## 主要功能

- 支持将两个 `.xlsx` 文件直接拖入图形界面；
- 支持分别指定两张表的匹配列名，例如 A 表使用“姓名”，B 表使用“学生姓名”；
- 读取时统一按字符串处理，避免编号前导零丢失及长数字精度问题；
- 自动清理单元格前后空格，并过滤主键为空的数据；
- 使用全外连接方式比对两份名单，识别双方重合、单边存在及字段冲突数据；
- 自动导出带时间戳的 Excel 报告至桌面；
- 报告按类别拆分为多个工作表，Sheet 名称自动关联原文件名；
- 支持异常处理，文件读取失败或列名错误时弹出提示，不直接崩溃。

## 技术栈

- 开发语言：Python 3.12
- 数据处理：Pandas
- Excel 读写：openpyxl
- 图形界面：Tkinter
- 文件拖拽：tkinterdnd2

## 环境依赖

依赖记录在 `requirements.txt` 中，安装命令如下：

```bash
pip install -r requirements.txt
