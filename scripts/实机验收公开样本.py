"""Excel出报告排版器 — 公开综合边界样本实机验收脚本。

用途：
1. 在系统临时目录中自动生成不含任何涉密数据的公开样本：
   - 主样本 4 张表：数字年份表头、多级合并表头、小整数金额、隐藏测算表；
   - 边界样本 5 张表：千元单位缩放、窄列金额、条件格式百分比、含逗号表名、已有彩色页眉页脚；
   - 显示精度样本 1 张表：启用“以显示精度为准”的比例分摊与公式；
   - 实务加固样本包括局部隐藏的负数和二十八磅长金额；
   - 两份格式依赖样本分别验证工作表中的公式和名称管理器中的公式；
   - 实务复核样本 8 张表：第 120 行带图表默认打印范围、横向年度金额、表前信息行与补零编号、
     成本分摊系数、千元与日期换字体防井号、主题色页眉页脚、表前日期单位、首列具体年度；
   - 格式保护宽度样本 3 张表：CELL 公式保护下四位小数千元与十二磅日期列宽、复合系数、表前十二磅日期列宽。
2. 调用仓库内当前编译的 Excel数值格式批处理器.Core 引擎完成排版；
3. 校验排版后的单元格格式、对齐继承、打印设置、单位缩放、列宽与页眉页脚；
4. 默认严格模式：缺少 officecli、Microsoft Excel 自动化或 PDF 字体检查依赖时直接以非零退出码失败；
   仅在显式传入 --allow-skip 时才允许跳过（用于无实机环境的开发自测）。
5. 使用真实 Excel 只读打开并导出 PDF，核验 A4、无井号、图表保留、中文字体宋体、西文字体新罗马；
6. 执行一次发布，确认输出目录包含项目许可和第三方组件许可声明。
"""

from __future__ import annotations

import importlib.util
import os
import re
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import Rule
from openpyxl.styles import Font, PatternFill, Border, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles.numbers import NumberFormat

REPO_ROOT = Path(__file__).resolve().parent.parent
CORE_CSPROJ = REPO_ROOT / "Excel数值格式批处理器.Core" / "Excel数值格式批处理器.Core.csproj"
APP_CSPROJ = REPO_ROOT / "Excel数值格式批处理器.App" / "Excel数值格式批处理器.App.csproj"
# 每次验收使用独立临时目录，避免上一次真实 Excel 进程尚未完全退出时锁住旧成品。
OUT_DIR = Path(tempfile.mkdtemp(prefix="excel-report-formatter-verify-"))
SRC_XLSX = OUT_DIR / "公开综合边界样本_源表.xlsx"
OUT_XLSX = OUT_DIR / "公开综合边界样本_已排版.xlsx"
OUT_PDF = OUT_DIR / "公开综合边界样本_已排版.pdf"
EDGE_SRC = OUT_DIR / "公开边界反例_源表.xlsx"
EDGE_OUT = OUT_DIR / "公开边界反例_已排版.xlsx"
EDGE_PDF = OUT_DIR / "公开边界反例_已排版.pdf"
PRECISION_SRC = OUT_DIR / "公开显示精度_源表.xlsx"
PRECISION_OUT = OUT_DIR / "公开显示精度_已排版.xlsx"
HARD_SRC = OUT_DIR / "公开实务加固_源表.xlsx"
HARD_OUT = OUT_DIR / "公开实务加固_已排版.xlsx"
HARD_PDF = OUT_DIR / "公开实务加固_已排版.pdf"
ALT_SRC = OUT_DIR / "公开兼容分支_源表.xlsx"
ALT_OUT = OUT_DIR / "公开兼容分支_已排版.xlsx"
CELL_SRC = OUT_DIR / "公开格式依赖公式_源表.xlsx"
CELL_OUT = OUT_DIR / "公开格式依赖公式_已排版.xlsx"
NAMED_CELL_SRC = OUT_DIR / "公开格式依赖定义名_源表.xlsx"
NAMED_CELL_OUT = OUT_DIR / "公开格式依赖定义名_已排版.xlsx"
V216_SRC = OUT_DIR / "公开实务复核_源表.xlsx"
V216_OUT = OUT_DIR / "公开实务复核_已排版.xlsx"
V216_PDF = OUT_DIR / "公开实务复核_已排版.pdf"
V217_SRC = OUT_DIR / "公开格式保护宽度_源表.xlsx"
V217_OUT = OUT_DIR / "公开格式保护宽度_已排版.xlsx"
V217_PDF = OUT_DIR / "公开格式保护宽度_已排版.pdf"

NS_S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
ALLOW_SKIP = "--allow-skip" in sys.argv[1:]


def fail(message: str) -> None:
    raise SystemExit(f"FATAL: {message}")


def build_public_sample(path: Path) -> None:
    wb = openpyxl.Workbook()

    # 表 1：年度对比表（数字年份表头 + 电话费/成本中心代码/附注 + 自定义纸张 + 继承换行缩进）
    ws1 = wb.active
    ws1.title = "年度对比表"
    ws1["A1"] = "2024-2025年度费用审核汇总表"
    ws1.merge_cells("A1:H1")
    ws1["A1"].font = Font(name="微软雅黑", size=14, bold=True, color="0000FF")
    ws1["A2"] = "单位：元"
    ws1.merge_cells("A2:H2")

    headers1 = ["序号", "项目名称", "行次", 2024, 2025, "电话费", "成本中心代码", "附注"]
    blue_fill = PatternFill("solid", fgColor="1F4E78")
    zebra_fill = PatternFill("solid", fgColor="D9E1F2")
    thick_red = Side(style="medium", color="FF0000")
    box = Border(left=thick_red, right=thick_red, top=thick_red, bottom=thick_red)

    for col_idx, val in enumerate(headers1, 1):
        c = ws1.cell(3, col_idx, val)
        c.fill = blue_fill
        c.font = Font(name="微软雅黑", bold=True, color="FFFFFF")
        c.border = box

    rows1 = [
        [1, "报告ABC123办公支出", 10, 123456.78, 234567.89, 3580.5, 1001, 1],
        [2, "差旅支出", 20, 0, 8888.1, 1200, 1002, 2],
        [3, "合计", 30, "=SUM(D4:D5)", "=SUM(E4:E5)", "=SUM(F4:F5)", 1003, 5],
    ]
    for r_idx, vals in enumerate(rows1, 4):
        for c_idx, val in enumerate(vals, 1):
            c = ws1.cell(r_idx, c_idx, val)
            c.border = box
            c.font = Font(name="微软雅黑", color="FF0000" if c_idx == 4 else "000000")
            if r_idx % 2 == 1:
                c.fill = zebra_fill
    # 文字型百分号单元格（存储 12.35，格式 0.00"%"，排版后不得被放大 100 倍成 1235.00%）
    ws1["I3"] = "利润率"
    ws1["I3"].fill = blue_fill
    ws1["I3"].font = Font(name="微软雅黑", bold=True, color="FFFFFF")
    ws1["I4"] = 12.35
    ws1["I4"].number_format = '0.00"%"'
    for col_letter, w in [("B", 22), ("D", 16), ("E", 16), ("F", 14), ("I", 14)]:
        ws1.column_dimensions[col_letter].width = w

    # 表 2：各年度支出明细（多级合并表头 + 宽表横向 + 已有首页页脚）
    ws2 = wb.create_sheet("各年度支出明细")
    ws2["A1"] = "项目"
    ws2.merge_cells("A1:A2")
    ws2["B1"] = "各年度支出"
    ws2.merge_cells("B1:D1")
    ws2["E1"] = "分年度统计"
    ws2.merge_cells("E1:F1")
    for idx, letter in enumerate(["G", "H", "I", "J"], 1):
        ws2[f"{letter}1"] = f"扩展说明列{idx}"
        ws2.merge_cells(f"{letter}1:{letter}2")
    ws2["B2"], ws2["C2"], ws2["D2"], ws2["E2"], ws2["F2"] = 2023, 2024, 2025, "笔数", "金额"
    ws2.append(["主体工程", 100000.5, 200000.25, 300000, 12, 600000.75, "说明一" * 6, "说明二" * 6, "说明三" * 6, "说明四" * 6])
    for letter in ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J"]:
        ws2.column_dimensions[letter].width = 20
    ws2.HeaderFooter.differentFirst = True
    ws2.firstFooter.center.text = "自定义首页页脚"

    # 表 3：合并标题下紧跟“材料、12、8、30”小整数金额数据行
    ws3 = wb.create_sheet("小整数数据防误吞")
    ws3["A1"] = "项目"
    ws3["B1"] = "审核金额"
    ws3.merge_cells("B1:D1")
    ws3.append(["材料", 12, 8, 30])
    ws3.append(["人工", 45, 60, 90])

    # 表 4：隐藏测算表
    ws4 = wb.create_sheet("隐藏测算表")
    ws4.sheet_state = "hidden"
    ws4["A1"] = "测算项"
    ws4["B1"] = 0

    wb.save(path)

    # 补充注入表 1 自定义纸宽纸高，以及 cellStyleXfs[0] 继承对齐（居中、换行、缩进 2）
    ET.register_namespace("", NS_S)
    patched = path.with_suffix(".patched.xlsx")
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(patched, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                s = data.decode("utf-8")
                if "<pageSetup" in s:
                    s = s.replace("<pageSetup ", '<pageSetup paperWidth="200mm" paperHeight="300mm" ')
                else:
                    s = s.replace("</worksheet>", '<pageSetup paperWidth="200mm" paperHeight="300mm" orientation="portrait"/></worksheet>')
                data = s.encode("utf-8")
            elif item.filename == "xl/styles.xml":
                root = ET.fromstring(data)
                csx = root.find(f"{{{NS_S}}}cellStyleXfs/{{{NS_S}}}xf")
                if csx is not None and csx.find(f"{{{NS_S}}}alignment") is None:
                    csx.insert(0, ET.Element(f"{{{NS_S}}}alignment", {"vertical": "center", "wrapText": "1", "indent": "2"}))
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            zout.writestr(item, data)
    os.replace(patched, path)


def build_edge_sample(path: Path) -> None:
    wb = openpyxl.Workbook()

    # 表 1：千元单位缩放
    ws1 = wb.active
    ws1.title = "千元缩放"
    ws1["A1"], ws1["B1"] = "支出金额（千元）", "备注"
    ws1["A2"], ws1["B2"] = 1234567.89, "保持千元口径"
    ws1["A2"].number_format = "#,##0.00,"
    ws1.column_dimensions["A"].width = 18

    # 表 2：窄列金额
    ws2 = wb.create_sheet("窄列金额")
    ws2["A1"], ws2["B1"] = "项目", "金额"
    ws2["A2"], ws2["B2"] = "甲", 999999
    ws2.column_dimensions["B"].width = 8

    # 表 3：条件格式百分比
    ws3 = wb.create_sheet("完成率")
    ws3["A1"], ws3["B1"] = "项目", "完成率"
    ws3["A2"], ws3["B2"] = "甲", 0.125
    ws3["A3"], ws3["B3"] = "乙", 0.175
    ws3.column_dimensions["B"].width = 15
    red_percent = DifferentialStyle(
        font=Font(color="FF0000"),
        numFmt=NumberFormat(numFmtId=201, formatCode="[Red]0.00%"),
    )
    ws3.conditional_formatting.add("B2:B3", Rule(type="expression", formula=["TRUE"], dxf=red_percent))

    # 表 4：含逗号的表名与窄打印区
    ws4 = wb.create_sheet("预算,结余")
    ws4["A1"], ws4["B1"] = "项目", "金额"
    ws4["A2"], ws4["B2"] = "甲", 85
    ws4["Z2"] = "内部备注"
    ws4.print_area = "A1:B2"

    # 表 5：已有彩色页眉页脚
    ws5 = wb.create_sheet("现有页眉")
    ws5["A1"], ws5["B1"] = "项目", "金额"
    ws5["A2"], ws5["B2"] = "设备", 12
    ws5.oddHeader.center.text = '&"Calibri"&KFF0000报告ABC123'
    ws5.oddFooter.center.text = '&"Calibri"&K0000FF复核ABC123'

    # 表 6：无显式列宽且默认列宽充足，排版后不得留下空列宽容器
    ws6 = wb.create_sheet("默认宽度充足")
    ws6["A1"], ws6["B1"] = "项目", "金额"
    ws6["A2"], ws6["B2"] = "甲", 123456.78
    ws6.sheet_format.defaultColWidth = 24

    wb.save(path)


def build_precision_sample(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "比例分摊"
    ws["A1"], ws["B1"], ws["C1"], ws["D1"] = "项目", "比例", "比例合计", "预算分摊金额"
    ws["A2"], ws["B2"] = "甲", 0.0049
    ws["A3"], ws["B3"] = "乙", 0.0049
    ws["C2"] = "=SUM(B2:B3)"
    ws["D2"] = "=C2*100000000"
    ws["B2"].number_format = "0.0000"
    ws["B3"].number_format = "0.0000"
    ws["C2"].number_format = "0.0000"
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)

    patched = path.with_suffix(".patched.xlsx")
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(patched, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/workbook.xml":
                s = data.decode("utf-8")
                if "fullPrecision" not in s:
                    s = re.sub(r"<calcPr([^>]*)/>", r'<calcPr\1 fullPrecision="0"/>', s, count=1)
                data = s.encode("utf-8")
            zout.writestr(item, data)
    os.replace(patched, path)


def build_hard_sample(path: Path) -> None:
    wb = openpyxl.Workbook()

    # 表 1：小数点前单位缩放（千元、百万元）与末尾缩放
    ws1 = wb.active
    ws1.title = "单位缩放"
    for column, header in enumerate(["千元金额", "百万元金额", "千元尾", "百万元尾"], 1):
        ws1.cell(1, column, header)
    for column, code in enumerate(["#,##0,.00", "#,##0,,.00", "#,##0.00,", "#,##0.00,,"], 1):
        cell = ws1.cell(2, column, 1234567.89)
        cell.number_format = code
        ws1.column_dimensions[cell.column_letter].width = 18

    # 表 2：直接隐藏与条件格式隐藏
    ws2 = wb.create_sheet("隐藏金额")
    ws2["A1"], ws2["B1"], ws2["C1"] = "项目", "薪酬", "奖金"
    ws2["A2"], ws2["B2"] = "甲", 987654.32
    ws2["B2"].number_format = ";;;"
    ws2["C2"] = 543210.12
    hidden_rule = DifferentialStyle(numFmt=NumberFormat(numFmtId=202, formatCode=";;;"))
    ws2.conditional_formatting.add("C2", Rule(type="expression", formula=["TRUE"], dxf=hidden_rule))
    ws2["D1"], ws2["D2"] = "负数金额", -987654.32
    ws2["D2"].number_format = "0.00;;0.00"
    ws2.column_dimensions["B"].width = 18
    ws2.column_dimensions["C"].width = 18
    ws2.column_dimensions["D"].width = 18

    # 表 3：已有打印区，前四行是打印区外备注
    ws3 = wb.create_sheet("打印区保护")
    ws3["A1"] = "打印区外内部备注一"
    ws3["A2"] = "打印区外内部备注二"
    ws3["A5"], ws3["B5"] = "项目", "金额"
    for row in range(6, 12):
        ws3.cell(row, 1, f"项目{row}")
        ws3.cell(row, 2, row * 100)
    ws3.print_area = "A5:B11"

    # 表 4：无缓存金额公式与窄列
    ws4 = wb.create_sheet("未缓存公式")
    ws4["A1"], ws4["B1"] = "项目", "金额"
    ws4["A2"], ws4["B2"] = "甲", "=123456789"
    ws4.column_dimensions["B"].width = 11

    # 表 5：页脚双写与号转义
    ws5 = wb.create_sheet("页脚转义")
    ws5["A1"], ws5["B1"] = "项目", "金额"
    ws5["A2"], ws5["B2"] = "甲", 100
    ws5.oddFooter.center.text = "批注&&KFF0000 审阅"

    # 表 6：数字格式指定红色的日期
    ws6 = wb.create_sheet("红色日期")
    ws6["A1"], ws6["B1"] = "项目", "日期"
    ws6["A2"], ws6["B2"] = "甲", 45292
    ws6["B2"].number_format = "[Red]yyyy-mm-dd"
    ws6.column_dimensions["B"].width = 16

    # 表 7：原来只设置重复列，排版后应保留重复列并补入重复行
    ws7 = wb.create_sheet("仅重复列")
    ws7["A1"], ws7["B1"] = "项目", "金额"
    for row in range(2, 20):
        ws7.cell(row, 1, f"项目{row}")
        ws7.cell(row, 2, row * 10)
    ws7.print_title_cols = "A:B"

    ws8 = wb.create_sheet("大字号金额")
    ws8.append(["项目", "金额"])
    ws8.append(["甲", 1234567890123])
    ws8["B2"].font = Font(name="Calibri", size=28, bold=True)
    ws8.column_dimensions["B"].width = 35.36
    ws8.row_dimensions[2].height = 40

    wb.save(path)


def build_v216_sample(path: Path) -> None:
    wb = openpyxl.Workbook()

    # 表 1：带图表且没有显式打印区，排版后必须保留默认打印范围，PDF 不得裁掉图表。
    ws1 = wb.active
    ws1.title = "图表打印"
    ws1["A1"], ws1["B1"] = "月份", "费用"
    for row, (month, amount) in enumerate([("1月", 1000), ("2月", 1200), ("3月", 900)], 2):
        ws1.cell(row, 1, month)
        ws1.cell(row, 2, amount)
    chart = BarChart()
    chart.title = "各月费用分析"
    chart.add_data(Reference(ws1, min_col=2, min_row=1, max_row=4), titles_from_data=True)
    chart.set_categories(Reference(ws1, min_col=1, min_row=2, max_row=4))
    # 图表放在第 120 行：排版后只限制一页宽、不限制页高，数据页字体不得被压到几磅。
    ws1.add_chart(chart, "A120")

    # 表 2：横向年度对比的金额列。
    ws2 = wb.create_sheet("横向年度金额")
    ws2["A1"], ws2["B1"], ws2["C1"] = "项目", "2025年度", "2024年度"
    ws2["A2"], ws2["B2"], ws2["C2"] = "主营业务收入", 8523512.55, 8746580.55
    ws2["A3"], ws2["B3"], ws2["C3"] = "合计", 8523512.55, 8746580.55

    # 表 3：表前信息行 + 科目编码、凭证字号、会计年月与补零单据号。
    ws3 = wb.create_sheet("表前信息与编号")
    for column, value in enumerate(["编制单位", "公开样本单位", "日期", "2025-12-31", "币种", "人民币", "单位", "元"], 1):
        ws3.cell(1, column, value)
    for column, value in enumerate(
        ["科目编码", "科目名称", "期初余额", "借方发生额", "贷方发生额", "期末余额", "凭证字号", "会计年月", "单据号", "金额"], 1
    ):
        ws3.cell(2, column, value)
    for column, value in enumerate([1001, "库存现金", 1000, 500, 200, 1300, 1002, 202511, 1002, 100234], 1):
        cell = ws3.cell(3, column, value)
        if column in (7, 9, 10):
            cell.number_format = "000000"

    # 表 4：复合词“成本分摊系数”不是金额列，分摊金额仍按金额排版。
    ws4 = wb.create_sheet("分摊系数")
    ws4["A1"], ws4["B1"], ws4["C1"] = "项目", "成本分摊系数", "分摊金额"
    ws4["A2"], ws4["B2"], ws4["C2"] = "甲", 0.0049, 490000

    # 表 5：保留原格式的千元金额与日期在换字体后不得变成井号。
    ws5 = wb.create_sheet("千元日期防井号")
    ws5["A1"], ws5["B1"], ws5["C1"] = "项目", "金额（千元）", "日期"
    ws5["A2"] = "甲"
    ws5["B2"] = 1234567.89
    ws5["B2"].number_format = "#,##0.00,"
    ws5["C2"] = datetime(2025, 12, 31)
    ws5["C2"].number_format = "yyyy-mm-dd"
    for column in ("A", "B", "C"):
        ws5.column_dimensions[column].width = 8
    ws5["B2"].font = Font(name="微软雅黑", size=10)
    ws5["C2"].font = Font(name="微软雅黑", size=12)

    # 表 6：主题色页眉页脚与双写与号字面量。
    ws6 = wb.create_sheet("主题色页眉")
    ws6["A1"], ws6["B1"] = "项目", "金额"
    ws6["A2"], ws6["B2"] = "甲", 100
    ws6.oddHeader.center.text = "&K05+000审计复核页眉"
    ws6.oddFooter.center.text = "&K04-025审计复核页脚"
    ws6.firstHeader.center.text = "&&K05+000字面量"

    # 表 7：表前只有日期和单位时，下方业务表头仍应胜出。
    ws7 = wb.create_sheet("表前日期单位")
    for column, value in enumerate(["日期", "2025-12-31", "单位", "元"], 1):
        ws7.cell(1, column, value)
    for column, value in enumerate(["科目编码", "科目名称", "期初余额", "分摊系数", "分摊金额"], 1):
        ws7.cell(2, column, value)
    for column, value in enumerate([1001, "库存现金", 1000, 0.0049, 490000], 1):
        ws7.cell(3, column, value)

    # 表 8：首列直接以具体年度开头，数据恰好为 1、2、3 也不得当作序号。
    ws8 = wb.create_sheet("首列具体年度")
    ws8["A1"], ws8["B1"] = "2025年度", "2024年度"
    for row in range(2, 5):
        ws8.cell(row, 1, row - 1)
        ws8.cell(row, 2, (row - 1) * 100)

    wb.save(path)


def build_v217_sample(path: Path) -> None:
    wb = openpyxl.Workbook()

    # 表 1：CELL 公式保护整本原格式，四位小数加千元后缀和十二磅日期仍要按显示宽度拓宽。
    ws1 = wb.active
    ws1.title = "格式保护宽度"
    ws1["A1"], ws1["B1"], ws1["C1"] = "项目", "金额（千元）", "日期"
    ws1["A2"] = "甲"
    ws1["B2"] = 1234567890.1234
    ws1["B2"].number_format = '#,##0.0000,"千元"'
    ws1["C2"] = datetime(2025, 12, 31)
    ws1["C2"].number_format = "yyyy-mm-dd"
    ws1["B2"].font = Font(name="微软雅黑", size=12)
    ws1["C2"].font = Font(name="微软雅黑", size=12)
    ws1.column_dimensions["B"].width = 8
    ws1.column_dimensions["C"].width = 8
    # 依赖显示格式的公式会让核心引擎整本保留原数字格式。
    ws1["E2"] = '=CELL("format",B2)'

    # 表 2：复合系数与年限、编号列保持原值，分摊金额仍按金额排版。
    ws2 = wb.create_sheet("复合系数")
    ws2["A1"], ws2["B1"], ws2["C1"], ws2["D1"], ws2["E1"] = (
        "项目", "成本分摊系数", "费用分摊系数", "收入确认年限", "分摊金额"
    )
    ws2["A2"], ws2["B2"], ws2["C2"], ws2["D2"], ws2["E2"] = ("甲", 0.0049, 0.0051, 10, 490000)

    # 表 3：受保护工作簿的表前十二磅日期位于业务表头上方，窄列也必须拓宽防井号。
    ws3 = wb.create_sheet("表前日期保护")
    ws3["A1"], ws3["B1"] = "编制日期", datetime(2025, 12, 31)
    ws3["B1"].number_format = "yyyy-mm-dd"
    ws3["B1"].font = Font(name="微软雅黑", size=12)
    ws3["A2"], ws3["B2"] = "项目", "日期"
    ws3["A3"] = "甲"
    ws3.column_dimensions["B"].width = 8

    wb.save(path)


def build_alt_branch_sample(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "分支表"
    ws["A1"], ws["B1"] = "项目", "金额"
    ws["A2"], ws["B2"] = "甲", 100
    wb.save(path)

    patched = path.with_suffix(".patched.xlsx")
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(patched, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/workbook.xml":
                text = data.decode("utf-8")
                text = text.replace("<workbook ", f'<workbook xmlns:mc="{NS_MC}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" ', 1)
                match = re.search(r"<bookViews>.*?</bookViews>", text, re.DOTALL)
                if not match:
                    fail("兼容分支样本缺少 bookViews，无法构造反例")
                views = match.group(0)
                replacement = (
                    "<mc:AlternateContent>"
                    f'<mc:Choice Requires="x14">{views}</mc:Choice>'
                    f"<mc:Fallback>{views}</mc:Fallback>"
                    "</mc:AlternateContent>"
                )
                text = text[: match.start()] + replacement + text[match.end() :]
                data = text.encode("utf-8")
            zout.writestr(item, data)
    os.replace(patched, path)


def build_cell_formula_sample(path: Path, *, use_defined_name: bool) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "格式依赖公式"
    ws["A1"], ws["B1"], ws["C1"] = "项目", "基数", "换算"
    ws["A2"] = "甲"
    ws.column_dimensions["B"].width = 20
    if use_defined_name:
        ws["B2"] = 10000.25
        ws["B2"].number_format = "0.00"
        wb.defined_names.add(openpyxl.workbook.defined_name.DefinedName(
            "显示格式", attr_text=f"""CELL("format",'{ws.title}'!$B$2)"""
        ))
        ws["C2"] = '=IF(显示格式="F2",B2,B2*1000)'
    else:
        ws["B2"] = -10000.25
        ws["B2"].number_format = "0.00;[Red]-0.00"
        ws["C2"] = '=CELL("color",B2)*10000'
        ws.append(["乙", 10000.25, '=IF(CELL("format",B3)="F2",B3,B3*1000)'])
        ws["B3"].number_format = "0.00"
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)


def build_runner() -> Path:
    runner_dir = OUT_DIR / "runner"
    runner_dir.mkdir(parents=True, exist_ok=True)
    csproj = runner_dir / "Runner.csproj"
    program = runner_dir / "Program.cs"
    csproj.write_text(
        f"""<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <OutputType>Exe</OutputType>
    <TargetFramework>net9.0</TargetFramework>
    <ImplicitUsings>enable</ImplicitUsings>
    <Nullable>enable</Nullable>
  </PropertyGroup>
  <ItemGroup>
    <ProjectReference Include="{CORE_CSPROJ}" />
  </ItemGroup>
</Project>
""",
        encoding="utf-8",
    )
    program.write_text(
        """using Excel数值格式批处理器.Core;
var sw = System.Diagnostics.Stopwatch.StartNew();
var result = new ExcelWorkbookFormatter().FormatFile(
    args[0], args[1],
    ProcessingMode.NumberFormat | ProcessingMode.BorderUniform);
sw.Stop();
Console.WriteLine($"FORMAT_OK elapsedMs={sw.ElapsedMilliseconds} sheets={result.SheetCount} formattedCells={result.FormattedCellCount} bordersTouched={result.BorderTouchedCount} warnings={result.Warnings.Count}");
foreach (var warning in result.Warnings) Console.WriteLine($"WARNING {warning}");
""",
        encoding="utf-8",
    )
    subprocess.run(["dotnet", "build", str(csproj), "-v", "q"], capture_output=True, text=True, check=True)
    return csproj


def run_core_formatter(csproj: Path, src: Path, dst: Path) -> str:
    proc = subprocess.run(
        ["dotnet", "run", "--no-build", "--project", str(csproj), "--", str(src), str(dst)],
        capture_output=True,
        text=True,
        check=True,
    )
    output = proc.stdout.strip()
    print(output)
    return output


def run_core_formatter_expect_skip(csproj: Path, src: Path, dst: Path) -> str:
    proc = subprocess.run(
        ["dotnet", "run", "--no-build", "--project", str(csproj), "--", str(src), str(dst)],
        capture_output=True,
        text=True,
    )
    combined = (proc.stdout + proc.stderr).strip()
    print(combined)
    assert proc.returncode != 0, "核心结构位于兼容分支的工作簿不应被报告为成功"
    assert not dst.exists(), "核心结构位于兼容分支的工作簿不应生成成品"
    assert "核心结构位于特殊兼容分支" in combined, f"安全跳过提示不清晰: {combined!r}"
    return combined


def verify_xml_and_cells(path: Path) -> None:
    wb = openpyxl.load_workbook(path, data_only=False)

    # 表 1 断言
    s1 = wb["年度对比表"]
    assert s1["D3"].number_format == "General", f"年份表头 2024 被误改: {s1['D3'].number_format}"
    assert s1["E3"].number_format == "General", f"年份表头 2025 被误改: {s1['E3'].number_format}"
    for coord in ("A4", "C4", "G4", "H4"):
        assert s1[coord].number_format == "General", f"非金额列 {coord} 被误改: {s1[coord].number_format}"
    for coord in ("D4", "E4", "F4"):
        cell = s1[coord]
        assert cell.number_format == "#,##0.00;-#,##0.00", f"金额/电话费 {coord} 未按金额排版: {cell.number_format}"
        assert cell.alignment.horizontal == "right"
        assert cell.alignment.vertical == "center" and cell.alignment.wrap_text is True and cell.alignment.indent == 2.0
    assert s1["I4"].number_format == '0.00"%"', f"文字型百分号被误改: {s1['I4'].number_format}"
    assert s1["I4"].alignment.horizontal == "right"

    # 表 2 断言
    s2 = wb["各年度支出明细"]
    for coord in ("B2", "C2", "D2", "E3"):
        assert s2[coord].number_format == "General", f"表2 {coord} 被误改: {s2[coord].number_format}"
    for coord in ("B3", "C3", "D3", "F3"):
        assert s2[coord].number_format == "#,##0.00;-#,##0.00", f"表2 金额 {coord} 未格式化: {s2[coord].number_format}"

    # 表 3 断言：材料 12, 8, 30 必须作为数据行格式化，且 Print_Titles 仅 $1:$1
    s3 = wb["小整数数据防误吞"]
    for coord in ("B2", "C2", "D2", "B3", "C3", "D3"):
        assert s3[coord].number_format == "#,##0.00;-#,##0.00", f"表3 小整数金额 {coord} 被误吞进表头: {s3[coord].number_format}"

    # XML 级断言
    with zipfile.ZipFile(path, "r") as z:
        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
        titles = {
            int(dn.attrib["localSheetId"]): dn.text
            for dn in wb_xml.findall(f".//{{{NS_S}}}definedNames/{{{NS_S}}}definedName")
            if dn.attrib.get("name") == "_xlnm.Print_Titles"
        }
        assert titles.get(0) == "'年度对比表'!$1:$3", f"表1 重复表头错误: {titles.get(0)}"
        assert titles.get(1) == "'各年度支出明细'!$1:$2", f"表2 重复表头错误: {titles.get(1)}"
        assert titles.get(2) == "'小整数数据防误吞'!$1:$1", f"表3 重复表头错误: {titles.get(2)}"
        assert 3 not in titles, f"隐藏表不应生成重复表头: {titles.get(3)}"

        s1_ps = ET.fromstring(z.read("xl/worksheets/sheet1.xml")).find(f"{{{NS_S}}}pageSetup").attrib
        assert s1_ps.get("paperSize") == "9" and "paperWidth" not in s1_ps and "paperHeight" not in s1_ps

        s2_hf = ET.fromstring(z.read("xl/worksheets/sheet2.xml")).find(f"{{{NS_S}}}headerFooter")
        assert s2_hf.attrib.get("differentFirst") == "1"
        assert "自定义首页页脚" in (s2_hf.find(f"{{{NS_S}}}firstFooter").text or "")
        assert "第 &P 页" in (s2_hf.find(f"{{{NS_S}}}oddFooter").text or "")

        s4_sv = ET.fromstring(z.read("xl/worksheets/sheet4.xml")).find(f"{{{NS_S}}}sheetViews/{{{NS_S}}}sheetView").attrib
        assert s4_sv.get("showZeros") == "0"

    print("CELL_AND_XML_CHECKS=PASS")


def verify_edge_sample(path: Path) -> None:
    wb = openpyxl.load_workbook(path, data_only=False)

    scaling = wb["千元缩放"]
    assert scaling["A2"].number_format == "#,##0.00,", f"千元缩放格式被改写: {scaling['A2'].number_format}"
    assert scaling["A2"].alignment.horizontal == "right"

    narrow = wb["窄列金额"]
    assert narrow["B2"].number_format == "#,##0.00;-#,##0.00", f"窄列金额未格式化: {narrow['B2'].number_format}"
    assert narrow.column_dimensions["B"].width is not None and narrow.column_dimensions["B"].width >= 11.5, (
        f"窄列未安全拓宽: {narrow.column_dimensions['B'].width}"
    )

    comma = wb["预算,结余"]
    assert comma["B2"].number_format == "#,##0.00;-#,##0.00"

    default_width = wb["默认宽度充足"]
    assert default_width["B2"].number_format == "#,##0.00;-#,##0.00", (
        f"默认宽度充足表金额未格式化: {default_width['B2'].number_format}"
    )

    with zipfile.ZipFile(path, "r") as z:
        styles = ET.fromstring(z.read("xl/styles.xml"))
        dxf_codes = [
            node.attrib.get("formatCode", "")
            for node in styles.findall(f".//{{{NS_S}}}dxfs/{{{NS_S}}}dxf/{{{NS_S}}}numFmt")
        ]
        assert "0.00%" in dxf_codes, f"条件格式百分比语义丢失: {dxf_codes}"
        assert all("[Red]" not in code and "[Blue]" not in code for code in dxf_codes), f"条件格式颜色未剥离: {dxf_codes}"

        sheet4 = ET.fromstring(z.read("xl/worksheets/sheet4.xml"))
        page_setup = sheet4.find(f"{{{NS_S}}}pageSetup")
        assert page_setup is not None and page_setup.attrib.get("orientation") == "portrait", (
            f"含逗号表名的窄打印区方向误判: {page_setup.attrib if page_setup is not None else None}"
        )

        workbook = ET.fromstring(z.read("xl/workbook.xml"))
        names = {
            (dn.attrib.get("name"), dn.attrib.get("localSheetId")): dn.text
            for dn in workbook.findall(f".//{{{NS_S}}}definedName")
        }
        assert names.get(("_xlnm.Print_Area", "3")) == "'预算,结余'!$A$1:$B$2", (
            f"Print_Area 被破坏: {names.get(('_xlnm.Print_Area', '3'))}"
        )
        assert names.get(("_xlnm.Print_Titles", "3")) == "'预算,结余'!$1:$1", (
            f"Print_Titles 未生成: {names.get(('_xlnm.Print_Titles', '3'))}"
        )

        sheet6 = ET.fromstring(z.read("xl/worksheets/sheet6.xml"))
        sheet_format6 = sheet6.find(f"{{{NS_S}}}sheetFormatPr")
        assert sheet_format6 is not None and float(sheet_format6.attrib.get("defaultColWidth", "0")) == 24.0, (
            f"默认列宽未保留: {sheet_format6.attrib if sheet_format6 is not None else None}"
        )
        cols6 = sheet6.find(f"{{{NS_S}}}cols")
        assert cols6 is None or len(cols6) > 0, "默认列宽充足时生成了空列宽容器"

        header_footer = ET.fromstring(z.read("xl/worksheets/sheet5.xml")).find(f"{{{NS_S}}}headerFooter")
        header = header_footer.find(f"{{{NS_S}}}oddHeader").text or ""
        footer = header_footer.find(f"{{{NS_S}}}oddFooter").text or ""
        assert "报告ABC123" in header and "复核ABC123" in footer, f"页眉页脚文字丢失: {header!r} {footer!r}"
        assert "&K" not in header + footer, f"页眉页脚颜色未清除: {header!r} {footer!r}"
        assert "Times New Roman" in header and "Times New Roman" in footer, f"页眉页脚字体未统一: {header!r} {footer!r}"
        assert "Calibri" not in header + footer, f"页眉页脚残留旧字体: {header!r} {footer!r}"

    print("EDGE_XML_CHECKS=PASS")


def verify_precision_sample(path: Path, formatted_stdout: str) -> None:
    wb = openpyxl.load_workbook(path, data_only=False)
    ws = wb["比例分摊"]
    for coord in ("B2", "B3", "C2"):
        assert ws[coord].number_format == "0.0000", f"显示精度工作簿的数字格式被改写: {coord}={ws[coord].number_format}"
    assert ws["D2"].number_format == "General", f"显示精度工作簿的公式格式被改写: {ws['D2'].number_format}"
    assert "warnings=1" in formatted_stdout, f"未记录显示精度保护提示: {formatted_stdout}"
    print("PRECISION_XML_CHECKS=PASS")


def verify_v216_sample(path: Path) -> None:
    wb = openpyxl.load_workbook(path, data_only=False)

    chart_sheet = wb["图表打印"]
    assert chart_sheet["A2"].number_format == "General", f"月份列被误改: {chart_sheet['A2'].number_format}"
    for coord in ("B2", "B3", "B4"):
        assert chart_sheet[coord].number_format == "#,##0.00;-#,##0.00", (
            f"图表数据金额未格式化: {coord}={chart_sheet[coord].number_format}"
        )

    horizontal = wb["横向年度金额"]
    for coord in ("B2", "C2", "B3", "C3"):
        assert horizontal[coord].number_format == "#,##0.00;-#,##0.00", (
            f"横向年度金额未格式化: {coord}={horizontal[coord].number_format}"
        )
    assert horizontal["A2"].number_format == "General"

    meta = wb["表前信息与编号"]
    for coord in ("A3", "H3"):
        assert meta[coord].number_format == "General", f"科目编码或会计年月被误改: {coord}={meta[coord].number_format}"
    for coord in ("G3", "I3"):
        assert meta[coord].number_format == "000000", f"补零编号格式被改写: {coord}={meta[coord].number_format}"
    for coord in ("C3", "D3", "E3", "F3"):
        assert meta[coord].number_format == "#,##0.00;-#,##0.00", (
            f"科目余额金额未格式化: {coord}={meta[coord].number_format}"
        )
    assert meta["J3"].number_format == "#,##0.00;-#,##0.00", (
        f"明确金额列补零格式未按金额排版: J3={meta['J3'].number_format}"
    )

    pre_header = wb["表前日期单位"]
    assert pre_header["A3"].number_format == "General", f"科目编码被误改: {pre_header['A3'].number_format}"
    assert pre_header["D3"].number_format == "General", f"分摊系数被误改: {pre_header['D3'].number_format}"
    for coord in ("C3", "E3"):
        assert pre_header[coord].number_format == "#,##0.00;-#,##0.00", (
            f"表前日期单位行压过了业务表头: {coord}={pre_header[coord].number_format}"
        )

    year_first = wb["首列具体年度"]
    for coord in ("A2", "A3", "A4"):
        assert year_first[coord].number_format == "#,##0.00;-#,##0.00", (
            f"首列具体年度金额被当作序号跳过: {coord}={year_first[coord].number_format}"
        )

    allocation = wb["分摊系数"]
    assert allocation["B1"].value == "成本分摊系数"
    assert allocation["B2"].number_format == "General", f"分摊系数被误改: {allocation['B2'].number_format}"
    assert allocation["C2"].number_format == "#,##0.00;-#,##0.00", (
        f"分摊金额未格式化: {allocation['C2'].number_format}"
    )

    date_sheet = wb["千元日期防井号"]
    assert date_sheet["B2"].number_format == "#,##0.00,", f"千元缩放格式被改写: {date_sheet['B2'].number_format}"
    assert date_sheet["C2"].number_format == "yyyy-mm-dd", f"日期格式被改写: {date_sheet['C2'].number_format}"
    assert date_sheet.column_dimensions["B"].width >= 10.5, (
        f"千元缩放列未按显示长度拓宽: {date_sheet.column_dimensions['B'].width}"
    )
    assert date_sheet.column_dimensions["C"].width >= 14.5, (
        f"日期列未按显示长度拓宽: {date_sheet.column_dimensions['C'].width}"
    )

    with zipfile.ZipFile(path, "r") as z:
        workbook = ET.fromstring(z.read("xl/workbook.xml"))
        names = {
            (dn.attrib.get("name"), dn.attrib.get("localSheetId")): dn.text
            for dn in workbook.findall(f".//{{{NS_S}}}definedName")
        }
        assert ("_xlnm.Print_Area", "0") not in names, "带图表工作表被强行新建打印区"
        assert names.get(("_xlnm.Print_Titles", "0")) == "'图表打印'!$1:$1", (
            f"图表表重复表头错误: {names.get(('_xlnm.Print_Titles', '0'))}"
        )

        chart_setup = ET.fromstring(z.read("xl/worksheets/sheet1.xml")).find(f"{{{NS_S}}}pageSetup")
        assert chart_setup is not None
        assert chart_setup.attrib.get("fitToWidth") == "1", (
            f"带图表工作表未限制一页宽: {chart_setup.attrib}"
        )
        assert chart_setup.attrib.get("fitToHeight") == "0", (
            f"带图表工作表仍被强行压成一页高: {chart_setup.attrib}"
        )

        header_footer = ET.fromstring(z.read("xl/worksheets/sheet6.xml")).find(f"{{{NS_S}}}headerFooter")
        header = header_footer.find(f"{{{NS_S}}}oddHeader").text or ""
        footer = header_footer.find(f"{{{NS_S}}}oddFooter").text or ""
        assert "审计复核页眉" in header and "05+000" not in header, f"主题色页眉未清理: {header!r}"
        assert "审计复核页脚" in footer and "04-025" not in footer, f"主题色页脚未清理: {footer!r}"
        first_header = header_footer.find(f"{{{NS_S}}}firstHeader")
        if first_header is not None and first_header.text:
            assert "&&K05+000" in first_header.text, f"双写与号字面量被误删: {first_header.text!r}"

    print("V216_XML_CHECKS=PASS")


def verify_v217_sample(path: Path, formatted_stdout: str) -> None:
    assert "依赖显示格式的公式" in formatted_stdout, f"未提示依赖显示格式的公式: {formatted_stdout}"
    wb = openpyxl.load_workbook(path, data_only=False)

    width_sheet = wb["格式保护宽度"]
    assert width_sheet["B2"].number_format == '#,##0.0000,"千元"', (
        f"四位小数千元格式被改写: {width_sheet['B2'].number_format}"
    )
    assert width_sheet["C2"].number_format == "yyyy-mm-dd", f"日期格式被改写: {width_sheet['C2'].number_format}"
    assert width_sheet["E2"].value == '=CELL("format",B2)', f"格式依赖公式被改写: {width_sheet['E2'].value!r}"
    assert width_sheet.column_dimensions["B"].width >= 19, (
        f"四位小数加千元后缀列宽不足: {width_sheet.column_dimensions['B'].width}"
    )
    assert width_sheet.column_dimensions["C"].width >= 14.5, (
        f"十二磅日期列宽不足: {width_sheet.column_dimensions['C'].width}"
    )

    coefficients = wb["复合系数"]
    for coord in ("B2", "C2", "D2"):
        assert coefficients[coord].number_format == "General", (
            f"复合系数或年限被误改: {coord}={coefficients[coord].number_format}"
        )

    pre_header = wb["表前日期保护"]
    assert pre_header["B1"].number_format == "yyyy-mm-dd", (
        f"表前日期格式被改写: {pre_header['B1'].number_format}"
    )
    assert pre_header.column_dimensions["B"].width >= 14.5, (
        f"表前十二磅日期列宽不足: {pre_header.column_dimensions['B'].width}"
    )

    print("V217_XML_CHECKS=PASS")


def verify_hard_sample(path: Path) -> None:
    wb = openpyxl.load_workbook(path, data_only=False)

    scaling = wb["单位缩放"]
    assert scaling["A2"].number_format == "#,##0,.00", f"千元缩放被改写: {scaling['A2'].number_format}"
    assert scaling["B2"].number_format == "#,##0,,.00", f"百万元缩放被改写: {scaling['B2'].number_format}"
    assert scaling["C2"].number_format == "#,##0.00,", f"末尾千元缩放被改写: {scaling['C2'].number_format}"
    assert scaling["D2"].number_format == "#,##0.00,,", f"末尾百万元缩放被改写: {scaling['D2'].number_format}"

    hidden = wb["隐藏金额"]
    assert hidden["B2"].number_format == ";;;", f"直接隐藏格式被覆盖: {hidden['B2'].number_format}"
    assert hidden["D2"].number_format == "0.00;;0.00" and hidden["D2"].value == -987654.32
    formula = wb["未缓存公式"]
    assert formula["B2"].number_format == "#,##0.00;-#,##0.00", f"无缓存公式未套金额格式: {formula['B2'].number_format}"
    assert formula.column_dimensions["B"].width is not None and formula.column_dimensions["B"].width >= 16.5, (
        f"无缓存公式列未按保守宽度拓宽: {formula.column_dimensions['B'].width}"
    )
    assert wb["红色日期"]["B2"].number_format == "yyyy-mm-dd", (
        f"红色日期格式未剥离颜色: {wb['红色日期']['B2'].number_format}"
    )
    large = wb["大字号金额"]
    assert large["B2"].font.sz == 28 and large["B2"].font.b
    assert large["B2"].number_format == "#,##0.00;-#,##0.00"
    assert 60 <= large.column_dimensions["B"].width <= 255

    with zipfile.ZipFile(path, "r") as z:
        styles = ET.fromstring(z.read("xl/styles.xml"))
        codes = [node.attrib.get("formatCode", "") for node in styles.findall(f".//{{{NS_S}}}numFmt")]
        assert ";;;" in codes, f"隐藏格式代码丢失: {codes}"
        assert all("[Red]" not in code for code in codes), f"普通数字格式颜色未剥离: {codes}"
        dxf_codes = [
            node.attrib.get("formatCode", "")
            for node in styles.findall(f".//{{{NS_S}}}dxfs/{{{NS_S}}}dxf/{{{NS_S}}}numFmt")
        ]
        assert ";;;" in dxf_codes, f"条件格式隐藏代码丢失: {dxf_codes}"

        workbook = ET.fromstring(z.read("xl/workbook.xml"))
        names = {
            (dn.attrib.get("name"), dn.attrib.get("localSheetId")): dn.text
            for dn in workbook.findall(f".//{{{NS_S}}}definedName")
        }
        assert names.get(("_xlnm.Print_Area", "2")) == "'打印区保护'!$A$5:$B$11", (
            f"已有打印区被改动: {names.get(('_xlnm.Print_Area', '2'))}"
        )
        assert names.get(("_xlnm.Print_Titles", "2")) == "'打印区保护'!$5:$5", (
            f"重复表头越过打印区首行: {names.get(('_xlnm.Print_Titles', '2'))}"
        )
        merged_titles = names.get(("_xlnm.Print_Titles", "6")) or ""
        assert "'仅重复列'!$A:$B" in merged_titles and "'仅重复列'!$1:$1" in merged_titles, (
            f"仅重复列未补入重复行: {merged_titles!r}"
        )

        footer = ET.fromstring(z.read("xl/worksheets/sheet5.xml")).find(f"{{{NS_S}}}headerFooter")
        footer_text = footer.find(f"{{{NS_S}}}oddFooter").text or ""
        assert "&&KFF0000" in footer_text, f"页脚双写与号被误删: {footer_text!r}"

        page_setup = ET.fromstring(z.read("xl/worksheets/sheet1.xml")).find(f"{{{NS_S}}}pageSetup")
        assert page_setup is not None and page_setup.attrib.get("paperSize") == "9"

    print("HARD_XML_CHECKS=PASS")


def verify_cell_formula_sample(path: Path, formatted_stdout: str, *, use_defined_name: bool) -> None:
    assert "依赖显示格式的公式" in formatted_stdout, f"未提示依赖显示格式的公式: {formatted_stdout}"
    wb = openpyxl.load_workbook(path, data_only=False)
    ws = wb["格式依赖公式"]
    if use_defined_name:
        assert ws["B2"].number_format == "0.00"
        assert ws["C2"].value == '=IF(显示格式="F2",B2,B2*1000)'
        assert wb.defined_names["显示格式"].attr_text == f"""CELL("format",'{ws.title}'!$B$2)"""
    else:
        assert ws["B2"].number_format == "0.00;[Red]-0.00"
        assert ws["C2"].value == '=CELL("color",B2)*10000'
        assert ws["B3"].number_format == "0.00"
    print(f"CELL_FORMULA_XML_CHECKS=PASS ({path.name})")


def verify_officecli(path: Path) -> None:
    exe = shutil.which("officecli")
    if not exe:
        if ALLOW_SKIP:
            print("OFFICECLI_VALIDATE=SKIPPED (--allow-skip)")
            return
        fail("正式验收要求 officecli 在 PATH 中，但未找到；如仅做开发自测请显式传入 --allow-skip")
    proc = subprocess.run([exe, "validate", str(path)], capture_output=True, text=True)
    print(f"OFFICECLI_VALIDATE {path.name} (exit={proc.returncode}): {proc.stdout.strip()} {proc.stderr.strip()}".strip())
    assert proc.returncode == 0, f"officecli validate 未通过：{path.name}"


def collect_char_fonts(spans: list[tuple[str, str]]) -> tuple[set[str], set[str]]:
    """逐字符归类字体，避免中英混排在同一 span 时漏检拉丁字符使用宋体。"""
    cjk_fonts: set[str] = set()
    latin_fonts: set[str] = set()
    for text, font_name in spans:
        for ch in text:
            if "\u4e00" <= ch <= "\u9fff":
                cjk_fonts.add(font_name)
            elif ch.isdigit() or (ch.isascii() and ch.isalpha()):
                latin_fonts.add(font_name)
    return cjk_fonts, latin_fonts


def verify_font_checker_catches_mixed_simsun() -> None:
    """自检反例：若混排“报告ABC123”整段渲染为 SimSun，必须被识别为拉丁字体违规。"""
    cjk, latin = collect_char_fonts([("报告ABC123", "SimSun"), ("XYZ456", "TimesNewRomanPSMT")])
    assert cjk == {"SimSun"}
    assert "SimSun" in latin, "逐字符字体校验未能捕获混排 SimSun 拉丁字符反例"


def require_python_dependency(module_name: str, purpose: str) -> bool:
    if importlib.util.find_spec(module_name) is not None:
        return True
    if ALLOW_SKIP:
        print(f"{purpose}=SKIPPED (--allow-skip)")
        return False
    fail(f"正式验收要求 {purpose}，但缺少 {module_name}；如仅做开发自测请显式传入 --allow-skip")
    return False


def export_pdf_via_excel(xlsx_path: Path, pdf_path: Path) -> None:
    import win32com.client  # type: ignore

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(str(xlsx_path), ReadOnly=True)
        try:
            if pdf_path.exists():
                pdf_path.unlink()
            wb.ExportAsFixedFormat(0, str(pdf_path))
        finally:
            wb.Close(SaveChanges=False)
    finally:
        excel.Quit()


def verify_excel_and_pdf(xlsx_path: Path, pdf_path: Path) -> None:
    verify_font_checker_catches_mixed_simsun()
    if not require_python_dependency("win32com.client", "EXCEL_COM_CHECK"):
        return
    if not require_python_dependency("pymupdf", "PDF_FONT_A4_CHECK"):
        return

    import win32com.client  # type: ignore
    import pymupdf  # type: ignore

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(str(xlsx_path), ReadOnly=True)
        try:
            visible = 0
            for ws in wb.Worksheets:
                if ws.Visible != -1:
                    continue
                visible += 1
                ws.Activate()
                assert not excel.ActiveWindow.DisplayZeros, f"{ws.Name} 未隐藏零值"
                assert int(ws.PageSetup.PaperSize) == 9, f"{ws.Name} 纸张非 A4"
                assert ws.PageSetup.FitToPagesWide == 1, f"{ws.Name} 未设一页宽"
            assert wb.Worksheets("年度对比表").Range("I4").Text.strip() == "12.35%", (
                f"文字百分号在 Excel 显示异常: {wb.Worksheets('年度对比表').Range('I4').Text!r}"
            )
            if pdf_path.exists():
                pdf_path.unlink()
            wb.ExportAsFixedFormat(0, str(pdf_path))
        finally:
            wb.Close(SaveChanges=False)
    finally:
        excel.Quit()
    print(f"EXCEL_COM_CHECK=PASS (visible_sheets={visible})")

    doc = pymupdf.open(str(pdf_path))
    all_spans: list[tuple[str, str]] = []
    for idx, page in enumerate(doc, 1):
        w, h = round(page.rect.width, 1), round(page.rect.height, 1)
        is_a4 = (abs(w - 595.3) <= 3.0 and abs(h - 841.9) <= 3.0) or (abs(w - 841.9) <= 3.0 and abs(h - 595.3) <= 3.0)
        assert is_a4, f"第 {idx} 页非标准 A4: {w}x{h}"
        for b in page.get_text("dict")["blocks"]:
            for line in b.get("lines", []):
                for span in line.get("spans", []):
                    if span["text"].strip():
                        all_spans.append((span["text"], span["font"]))
    pages = len(doc)
    doc.close()
    cjk_fonts, latin_fonts = collect_char_fonts(all_spans)
    print(f"PDF_FONT_A4_CHECK=PASS pages={pages} cjk_fonts={sorted(cjk_fonts)} latin_fonts={sorted(latin_fonts)}")
    assert cjk_fonts, "PDF 未提取到任何中文字体"
    assert latin_fonts, "PDF 未提取到任何数字或英文字体"
    assert cjk_fonts == {"SimSun"}, f"中文渲染字体非纯宋体: {cjk_fonts}"
    assert all("TimesNewRoman" in f for f in latin_fonts), f"数字/英文渲染字体非新罗马: {latin_fonts}"


def verify_edge_excel_and_pdf(xlsx_path: Path, pdf_path: Path) -> None:
    if not require_python_dependency("win32com.client", "EDGE_EXCEL_COM_CHECK"):
        return
    if not require_python_dependency("pymupdf", "EDGE_PDF_CHECK"):
        return

    import win32com.client  # type: ignore
    import pymupdf  # type: ignore

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(str(xlsx_path), ReadOnly=True)
        try:
            assert wb.Worksheets("千元缩放").Range("A2").Text.strip() == "1,234.57", (
                f"千元缩放显示异常: {wb.Worksheets('千元缩放').Range('A2').Text!r}"
            )
            narrow_text = wb.Worksheets("窄列金额").Range("B2").Text.strip()
            assert "#" not in narrow_text and narrow_text == "999,999.00", f"窄列金额显示异常: {narrow_text!r}"
            assert wb.Worksheets("完成率").Range("B2").Text.strip() == "12.50%", (
                f"条件格式百分比显示异常: {wb.Worksheets('完成率').Range('B2').Text!r}"
            )
            assert int(wb.Worksheets("预算,结余").PageSetup.Orientation) == 1, "含逗号表名的窄表未保持竖向 A4"
            default_width_text = wb.Worksheets("默认宽度充足").Range("B2").Text.strip()
            assert default_width_text == "123,456.78", f"默认宽度充足表显示异常: {default_width_text!r}"
            if pdf_path.exists():
                pdf_path.unlink()
            wb.ExportAsFixedFormat(0, str(pdf_path))
        finally:
            wb.Close(SaveChanges=False)
    finally:
        excel.Quit()
    print("EDGE_EXCEL_COM_CHECK=PASS")

    doc = pymupdf.open(str(pdf_path))
    text = "\n".join(page.get_text() for page in doc)
    doc.close()
    assert "###" not in text, "边界样本 PDF 仍出现井号"
    assert "999,999" in text.replace(" ", ""), f"PDF 未找到窄列金额文本: {text[:500]!r}"
    print("EDGE_PDF_CHECK=PASS")


def verify_hard_excel_and_pdf(xlsx_path: Path, pdf_path: Path) -> None:
    if not require_python_dependency("win32com.client", "HARD_EXCEL_COM_CHECK"):
        return
    if not require_python_dependency("pymupdf", "HARD_PDF_CHECK"):
        return

    import win32com.client  # type: ignore
    import pymupdf  # type: ignore

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(str(xlsx_path), ReadOnly=True)
        try:
            scaling = wb.Worksheets("单位缩放")
            assert scaling.Range("A2").Text.strip() == "1,234.57", f"千元显示异常: {scaling.Range('A2').Text!r}"
            assert scaling.Range("B2").Text.strip() == "1.23", f"百万元显示异常: {scaling.Range('B2').Text!r}"
            assert scaling.Range("C2").Text.strip() == "1,234.57", f"末尾千元显示异常: {scaling.Range('C2').Text!r}"
            assert scaling.Range("D2").Text.strip() == "1.23", f"末尾百万元显示异常: {scaling.Range('D2').Text!r}"

            hidden = wb.Worksheets("隐藏金额")
            assert hidden.Range("B2").Text.strip() == "", f"直接隐藏金额被暴露: {hidden.Range('B2').Text!r}"
            assert hidden.Range("C2").Text.strip() == "", f"条件格式隐藏金额被暴露: {hidden.Range('C2').Text!r}"
            assert hidden.Range("D2").Text.strip() == "", f"局部隐藏的负数被暴露: {hidden.Range('D2').Text!r}"

            large_text = wb.Worksheets("大字号金额").Range("B2").Text.strip()
            assert large_text == "1,234,567,890,123.00", f"大字号金额显示异常: {large_text!r}"

            formula_text = wb.Worksheets("未缓存公式").Range("B2").Text.strip()
            assert "#" not in formula_text and formula_text == "123,456,789.00", (
                f"无缓存金额公式仍显示井号: {formula_text!r}"
            )
            print_area = wb.Worksheets("打印区保护").PageSetup.PrintArea
            assert "$A$5:$B$11" in print_area, f"已有打印区被改动: {print_area!r}"
            titles = wb.Worksheets("仅重复列").PageSetup
            assert "$A:$B" in titles.PrintTitleColumns, f"重复列丢失: {titles.PrintTitleColumns!r}"
            assert "$1:$1" in titles.PrintTitleRows, f"重复行未补入: {titles.PrintTitleRows!r}"

            if pdf_path.exists():
                pdf_path.unlink()
            wb.ExportAsFixedFormat(0, str(pdf_path))
        finally:
            wb.Close(SaveChanges=False)
    finally:
        excel.Quit()
    print("HARD_EXCEL_COM_CHECK=PASS")

    doc = pymupdf.open(str(pdf_path))
    pages = [page.get_text() for page in doc]
    spans = [
        span
        for page in doc
        for block in page.get_text("dict")["blocks"]
        for line in block.get("lines", [])
        for span in line.get("spans", [])
        if span["text"].strip()
    ]
    doc.close()
    text = "\n".join(pages)
    assert "###" not in text, "实务加固样本 PDF 仍出现井号"
    assert "打印区外内部备注" not in text, "打印区外备注被带入 PDF"
    assert "批注&KFF0000 审阅" in text.replace("\n", ""), f"页脚转义文字未完整显示: {text[:800]!r}"
    compact_text = re.sub(r"\s+", "", text)
    assert all(value not in compact_text for value in ("987,654.32", "987654.32", "543,210.12", "543210.12")), "隐藏金额出现在 PDF"
    assert "1,234,567,890,123.00" in compact_text, "PDF 未完整显示 28 磅大字号金额"
    date_spans = [span for span in spans if "2024-01-01" in span["text"]]
    assert date_spans, "PDF 未找到日期文本"
    assert all(span["color"] == 0 for span in date_spans), f"红色日期未去色: {[span['color'] for span in date_spans]}"
    print("HARD_PDF_CHECK=PASS")


def verify_v216_excel_and_pdf(xlsx_path: Path, pdf_path: Path) -> None:
    if not require_python_dependency("win32com.client", "V216_EXCEL_COM_CHECK"):
        return
    if not require_python_dependency("pymupdf", "V216_PDF_CHECK"):
        return

    import win32com.client  # type: ignore
    import pymupdf  # type: ignore

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(str(xlsx_path), ReadOnly=True)
        try:
            chart_sheet = wb.Worksheets("图表打印")
            assert chart_sheet.ChartObjects().Count >= 1, "带图表工作表的图表丢失"
            assert (chart_sheet.PageSetup.PrintArea or "") == "", (
                f"带图表工作表被强行新建打印区: {chart_sheet.PageSetup.PrintArea!r}"
            )

            horizontal = wb.Worksheets("横向年度金额")
            assert horizontal.Range("B2").Text.strip() == "8,523,512.55", (
                f"横向年度金额显示异常: {horizontal.Range('B2').Text!r}"
            )

            meta = wb.Worksheets("表前信息与编号")
            assert meta.Range("A3").Text.strip() == "1001", f"科目编码显示异常: {meta.Range('A3').Text!r}"
            assert meta.Range("C3").Text.strip() == "1,000.00", f"期初余额显示异常: {meta.Range('C3').Text!r}"
            assert meta.Range("G3").Text.strip() == "001002", f"凭证字号显示异常: {meta.Range('G3').Text!r}"
            assert meta.Range("H3").Text.strip() == "202511", f"会计年月显示异常: {meta.Range('H3').Text!r}"
            assert meta.Range("I3").Text.strip() == "001002", f"补零单据号显示异常: {meta.Range('I3').Text!r}"
            assert meta.Range("J3").Text.strip() == "100,234.00", f"明确金额列补零格式显示异常: {meta.Range('J3').Text!r}"

            pre_header = wb.Worksheets("表前日期单位")
            assert pre_header.Range("A3").Text.strip() == "1001", f"表前日期单位表科目编码显示异常: {pre_header.Range('A3').Text!r}"
            assert pre_header.Range("C3").Text.strip() == "1,000.00", f"表前日期单位表期初余额显示异常: {pre_header.Range('C3').Text!r}"
            assert pre_header.Range("D3").Text.strip() == "0.0049", f"表前日期单位表分摊系数显示异常: {pre_header.Range('D3').Text!r}"
            assert pre_header.Range("E3").Text.strip() == "490,000.00", f"表前日期单位表分摊金额显示异常: {pre_header.Range('E3').Text!r}"

            year_first = wb.Worksheets("首列具体年度")
            for row in (2, 3, 4):
                expected = f"{row - 1}.00"
                assert year_first.Range(f"A{row}").Text.strip() == expected, (
                    f"首列具体年度第 {row} 行显示异常: {year_first.Range(f'A{row}').Text!r}"
                )

            allocation = wb.Worksheets("分摊系数")
            assert allocation.Range("B2").Text.strip() == "0.0049", (
                f"分摊系数显示异常: {allocation.Range('B2').Text!r}"
            )
            assert allocation.Range("C2").Text.strip() == "490,000.00", (
                f"分摊金额显示异常: {allocation.Range('C2').Text!r}"
            )

            date_sheet = wb.Worksheets("千元日期防井号")
            scaling_text = date_sheet.Range("B2").Text.strip()
            date_text = date_sheet.Range("C2").Text.strip()
            assert "#" not in scaling_text and scaling_text == "1,234.57", f"千元缩放显示异常: {scaling_text!r}"
            assert "#" not in date_text and date_text == "2025-12-31", f"日期显示异常: {date_text!r}"

            themed = wb.Worksheets("主题色页眉")
            center_header = themed.PageSetup.CenterHeader or ""
            assert "审计复核页眉" in center_header and "05+000" not in center_header, (
                f"主题色页眉显示异常: {center_header!r}"
            )

            if pdf_path.exists():
                pdf_path.unlink()
            wb.ExportAsFixedFormat(0, str(pdf_path))
        finally:
            wb.Close(SaveChanges=False)
    finally:
        excel.Quit()
    print("V216_EXCEL_COM_CHECK=PASS")

    doc = pymupdf.open(str(pdf_path))
    text = "\n".join(page.get_text() for page in doc)
    amount_span_sizes: list[float] = []
    # 图表工作表固定排在第一张，只看第一页即可隔离它，避免其他表的正常字号掩盖缩字问题。
    for block in doc[0].get_text("dict")["blocks"]:
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                compact_span = re.sub(r"\s+", "", span.get("text", ""))
                if "1,200.00" in compact_span or "1,000.00" in compact_span:
                    amount_span_sizes.append(float(span.get("size", 0)))
    doc.close()
    compact_text = re.sub(r"\s+", "", text)
    assert "###" not in text, "实务复核样本 PDF 仍出现井号"
    assert "各月费用分析" in text, "带图表工作表导出的 PDF 未保留图表标题"
    assert "8,523,512.55" in compact_text, "PDF 未显示横向年度金额"
    assert "001002" in compact_text and "202511" in compact_text, "PDF 未保留补零凭证号或会计年月"
    assert "100,234.00" in compact_text, "PDF 未将明确金额列的补零格式按金额显示"
    assert "0.0049" in compact_text, "PDF 未保留分摊系数原值"
    assert "490,000.00" in compact_text, "PDF 未显示分摊金额"
    assert "1,234.57" in compact_text and "2025-12-31" in compact_text, "PDF 未显示千元金额或日期"
    assert amount_span_sizes, "PDF 未找到图表工作表的金额文本"
    assert min(amount_span_sizes) >= 9, f"第 120 行图表把金额文字压缩到 {min(amount_span_sizes):.2f} 磅"
    assert "审计复核页眉" in text and "05+000" not in text, "PDF 主题色页眉未正确渲染"
    print("V216_PDF_CHECK=PASS")


def verify_v217_excel_and_pdf(xlsx_path: Path, pdf_path: Path) -> None:
    if not require_python_dependency("win32com.client", "V217_EXCEL_COM_CHECK"):
        return
    if not require_python_dependency("pymupdf", "V217_PDF_CHECK"):
        return

    import win32com.client  # type: ignore
    import pymupdf  # type: ignore

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(str(xlsx_path), ReadOnly=True)
        try:
            width_sheet = wb.Worksheets("格式保护宽度")
            scaling_text = width_sheet.Range("B2").Text.strip()
            date_text = width_sheet.Range("C2").Text.strip()
            assert "#" not in scaling_text and "1,234,567.8901" in scaling_text, (
                f"四位小数千元显示异常: {scaling_text!r}"
            )
            assert "#" not in date_text and date_text == "2025-12-31", f"十二磅日期显示异常: {date_text!r}"
            coefficients = wb.Worksheets("复合系数")
            assert coefficients.Range("B2").Text.strip() == "0.0049", (
                f"成本分摊系数显示异常: {coefficients.Range('B2').Text!r}"
            )
            assert coefficients.Range("C2").Text.strip() == "0.0051", (
                f"费用分摊系数显示异常: {coefficients.Range('C2').Text!r}"
            )
            pre_header = wb.Worksheets("表前日期保护")
            pre_header_date = pre_header.Range("B1").Text.strip()
            assert "#" not in pre_header_date and pre_header_date == "2025-12-31", (
                f"表前十二磅日期显示异常: {pre_header_date!r}"
            )

            if pdf_path.exists():
                pdf_path.unlink()
            wb.ExportAsFixedFormat(0, str(pdf_path))
        finally:
            wb.Close(SaveChanges=False)
    finally:
        excel.Quit()
    print("V217_EXCEL_COM_CHECK=PASS")

    doc = pymupdf.open(str(pdf_path))
    text = "\n".join(page.get_text() for page in doc)
    amount_sizes: list[float] = []
    date_sizes: list[float] = []
    for page in doc:
        for block in page.get_text("dict")["blocks"]:
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    compact_span = re.sub(r"\s+", "", span.get("text", ""))
                    if "1,234,567.8901" in compact_span:
                        amount_sizes.append(float(span.get("size", 0)))
                    if "2025-12-31" in compact_span:
                        date_sizes.append(float(span.get("size", 0)))
    doc.close()
    compact_text = re.sub(r"\s+", "", text)
    assert "###" not in text, "格式保护宽度样本 PDF 仍出现井号"
    assert "1,234,567.8901" in compact_text, "PDF 未显示四位小数千元金额"
    assert "2025-12-31" in compact_text, "PDF 未显示十二磅日期"
    assert "0.0049" in compact_text and "0.0051" in compact_text, "PDF 未保留复合分摊系数"
    assert amount_sizes and min(amount_sizes) >= 9, f"千元金额字体被压缩: {amount_sizes}"
    assert date_sizes and min(date_sizes) >= 9, f"日期字体被压缩: {date_sizes}"
    print("V217_PDF_CHECK=PASS")


def verify_cell_formula_excel(src: Path, dst: Path, *, use_defined_name: bool) -> None:
    if not require_python_dependency("win32com.client", "CELL_FORMULA_EXCEL_CHECK"):
        return

    import win32com.client  # type: ignore

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        expected = {"C2": 10000.25} if use_defined_name else {"C2": 10000, "C3": 10000.25}
        for xlsx_path in (src, dst):
            wb = excel.Workbooks.Open(str(xlsx_path), ReadOnly=True)
            try:
                excel.CalculateFull()
                ws = wb.Worksheets("格式依赖公式")
                for address, expected_value in expected.items():
                    actual = ws.Range(address).Value
                    assert actual == expected_value, f"{xlsx_path.name} {address} 重算值 {actual!r}，预期 {expected_value}"
            finally:
                wb.Close(SaveChanges=False)
    finally:
        excel.Quit()
    print(f"CELL_FORMULA_EXCEL_CHECK=PASS ({dst.name}, expected={expected})")


def verify_precision_excel(xlsx_path: Path) -> None:
    if not require_python_dependency("win32com.client", "PRECISION_EXCEL_CHECK"):
        return

    import win32com.client  # type: ignore

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(str(xlsx_path), ReadOnly=True)
        try:
            excel.CalculateFull()
            ws = wb.Worksheets("比例分摊")
            combined = float(ws.Range("C2").Value)
            allocated = float(ws.Range("D2").Value)
            assert abs(combined - 0.0098) < 1e-9, f"比例合计被按显示精度截断: {combined}"
            assert abs(allocated - 980000) < 0.5, f"公式重算结果被改变: {allocated}"
        finally:
            wb.Close(SaveChanges=False)
    finally:
        excel.Quit()
    print("PRECISION_EXCEL_CHECK=PASS")


def verify_publish_licenses() -> None:
    publish_dir = OUT_DIR / "publish"
    if publish_dir.exists():
        shutil.rmtree(publish_dir)
    proc = subprocess.run(
        ["dotnet", "publish", str(APP_CSPROJ), "-c", "Release", "-o", str(publish_dir)],
        capture_output=True,
        text=True,
        check=True,
    )
    for name in ("LICENSE", "THIRD-PARTY-LICENSES.txt"):
        target = publish_dir / name
        assert target.is_file(), f"发布目录缺少 {name}: {publish_dir}"
        assert target.read_bytes() == (REPO_ROOT / name).read_bytes(), f"发布目录的 {name} 与仓库内容不一致"
    print("PUBLISH_LICENSE_CHECK=PASS")


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    build_public_sample(SRC_XLSX)
    build_edge_sample(EDGE_SRC)
    build_precision_sample(PRECISION_SRC)
    build_hard_sample(HARD_SRC)
    build_v216_sample(V216_SRC)
    build_v217_sample(V217_SRC)
    build_alt_branch_sample(ALT_SRC)
    build_cell_formula_sample(CELL_SRC, use_defined_name=False)
    build_cell_formula_sample(NAMED_CELL_SRC, use_defined_name=True)

    csproj = build_runner()
    run_core_formatter(csproj, SRC_XLSX, OUT_XLSX)
    run_core_formatter(csproj, EDGE_SRC, EDGE_OUT)
    precision_stdout = run_core_formatter(csproj, PRECISION_SRC, PRECISION_OUT)
    run_core_formatter(csproj, HARD_SRC, HARD_OUT)
    run_core_formatter(csproj, V216_SRC, V216_OUT)
    v217_stdout = run_core_formatter(csproj, V217_SRC, V217_OUT)
    cell_stdout = run_core_formatter(csproj, CELL_SRC, CELL_OUT)
    named_cell_stdout = run_core_formatter(csproj, NAMED_CELL_SRC, NAMED_CELL_OUT)
    run_core_formatter_expect_skip(csproj, ALT_SRC, ALT_OUT)

    verify_xml_and_cells(OUT_XLSX)
    verify_edge_sample(EDGE_OUT)
    verify_precision_sample(PRECISION_OUT, precision_stdout)
    verify_hard_sample(HARD_OUT)
    verify_v216_sample(V216_OUT)
    verify_v217_sample(V217_OUT, v217_stdout)
    verify_cell_formula_sample(CELL_OUT, cell_stdout, use_defined_name=False)
    verify_cell_formula_sample(NAMED_CELL_OUT, named_cell_stdout, use_defined_name=True)

    for output in (OUT_XLSX, EDGE_OUT, PRECISION_OUT, HARD_OUT, V216_OUT, V217_OUT, CELL_OUT, NAMED_CELL_OUT):
        verify_officecli(output)

    verify_excel_and_pdf(OUT_XLSX, OUT_PDF)
    verify_edge_excel_and_pdf(EDGE_OUT, EDGE_PDF)
    verify_precision_excel(PRECISION_OUT)
    verify_hard_excel_and_pdf(HARD_OUT, HARD_PDF)
    verify_v216_excel_and_pdf(V216_OUT, V216_PDF)
    verify_v217_excel_and_pdf(V217_OUT, V217_PDF)
    verify_cell_formula_excel(CELL_SRC, CELL_OUT, use_defined_name=False)
    verify_cell_formula_excel(NAMED_CELL_SRC, NAMED_CELL_OUT, use_defined_name=True)
    verify_publish_licenses()
    print(f"ARTIFACTS_DIR={OUT_DIR}")
    print("ALL_CHECKS=PASS")


if __name__ == "__main__":
    main()
