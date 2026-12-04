"""Excel出报告排版器 — 公开综合边界样本实机验收脚本。

用途：
1. 在系统临时目录中自动生成不含任何涉密数据的 4 张表综合边界工作簿：
   - 表1（年度对比表）：含数字年份表头 2024/2025、序号、行次、电话费、成本中心代码、附注、
     彩色底纹与红字、零值、公式、旧自定义纸宽纸高，以及从上级样式继承的换行与缩进；
   - 表2（各年度支出明细）：含多级合并父表头（各年度支出 -> 2023/2024/2025；分年度统计 -> 笔数/金额）、
     宽表横向布局、已设置的首页页脚（differentFirst="1"）；
   - 表3（小整数数据防误吞）：含合并表头“审核金额”下紧跟“材料、12、8、30”小整数数据行，
     验证不会被误收入表头；
   - 表4（隐藏测算表）：隐藏工作表含零值，验证同步开启隐藏零值且不写入打印定义名。
2. 调用仓库内当前编译的 Excel数值格式批处理器.Core 引擎完成排版；
3. 校验排版后单元格格式、对齐继承、打印设置与隐藏表视图；
4. 若本机安装了 officecli，执行 OpenXML 结构零错误校验；
5. 若本机安装了 Microsoft Excel 与 pywin32，使用真实 Excel 只读打开并导出 PDF，
   核验全部可见表为 A4、隐藏零值、一页宽；若安装 pymupdf，进一步核验 PDF 每页为标准 A4
   且中文渲染为 SimSun（宋体）、数字与英文渲染为 Times New Roman。
"""

from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.styles import Border, Font, PatternFill, Side

REPO_ROOT = Path(__file__).resolve().parent.parent
CORE_CSPROJ = REPO_ROOT / "Excel数值格式批处理器.Core" / "Excel数值格式批处理器.Core.csproj"
OUT_DIR = Path(tempfile.gettempdir()) / "excel-report-formatter-verify"
SRC_XLSX = OUT_DIR / "公开综合边界样本_源表.xlsx"
OUT_XLSX = OUT_DIR / "公开综合边界样本_已排版.xlsx"
OUT_PDF = OUT_DIR / "公开综合边界样本_已排版.pdf"

NS_S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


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
    # 增加一个文字型百分号单元格（存储 12.35，格式 0.00"%"，排版后不得被放大 100 倍成 1235.00%）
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


def run_core_formatter(src: Path, dst: Path) -> None:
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
    ProcessingMode.NumberFormat | ProcessingMode.BorderUniform,
    BorderUniformMode.ExistingBordersOnly);
sw.Stop();
Console.WriteLine($"FORMAT_OK elapsedMs={sw.ElapsedMilliseconds} sheets={result.SheetCount} formattedCells={result.FormattedCellCount} bordersTouched={result.BorderTouchedCount}");
""",
        encoding="utf-8",
    )
    if dst.exists():
        dst.unlink()
    proc = subprocess.run(
        ["dotnet", "run", "--project", str(csproj), "--", str(src), str(dst)],
        capture_output=True,
        text=True,
        check=True,
    )
    print(proc.stdout.strip())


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


def verify_officecli(path: Path) -> None:
    exe = shutil.which("officecli")
    if not exe:
        print("OFFICECLI_VALIDATE=SKIPPED (not on PATH)")
        return
    proc = subprocess.run([exe, "validate", str(path)], capture_output=True, text=True)
    print(f"OFFICECLI_VALIDATE (exit={proc.returncode}): {proc.stdout.strip()} {proc.stderr.strip()}".strip())
    assert proc.returncode == 0, "officecli validate 未通过"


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


def verify_excel_and_pdf(xlsx_path: Path, pdf_path: Path) -> None:
    verify_font_checker_catches_mixed_simsun()
    try:
        import win32com.client  # type: ignore
    except ImportError:
        print("EXCEL_COM_CHECK=SKIPPED (pywin32 not installed)")
        return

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

    try:
        import pymupdf  # type: ignore
    except ImportError:
        print("PDF_FONT_A4_CHECK=SKIPPED (pymupdf not installed)")
        return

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
    assert cjk_fonts == {"SimSun"}, f"中文渲染字体非纯宋体: {cjk_fonts}"
    assert all("TimesNewRoman" in f for f in latin_fonts), f"数字/英文渲染字体非新罗马: {latin_fonts}"


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    build_public_sample(SRC_XLSX)
    run_core_formatter(SRC_XLSX, OUT_XLSX)
    verify_xml_and_cells(OUT_XLSX)
    verify_officecli(OUT_XLSX)
    verify_excel_and_pdf(OUT_XLSX, OUT_PDF)
    print(f"ARTIFACTS_DIR={OUT_DIR}")


if __name__ == "__main__":
    main()
