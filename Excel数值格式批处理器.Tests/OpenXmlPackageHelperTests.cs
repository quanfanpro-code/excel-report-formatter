using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using Excel数值格式批处理器.Core.OpenXml;

namespace Excel数值格式批处理器.Tests;

public sealed class OpenXmlPackageHelperTests
{
    private const string SpreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string RelationshipNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string PackageRelationshipNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace Ns = SpreadsheetNamespace;

    [Theory]
    [InlineData("A", 1)]
    [InlineData("Z", 26)]
    [InlineData("AA", 27)]
    [InlineData("AZ", 52)]
    [InlineData("XFD", 16384)]
    public void 列字母和索引_应能双向换算(string column, int index)
    {
        Assert.Equal(index, OpenXmlPackageHelper.ColumnNameToIndex(column));
        Assert.Equal(column, OpenXmlPackageHelper.IndexToColumnName(index));
    }

    [Theory]
    [InlineData("B12", 12, 2)]
    [InlineData("$az$13", 13, 52)]
    [InlineData("XFD1048576", 1048576, 16384)]
    public void 单元格地址_应解析行号和列号(string address, int row, int column)
    {
        Assert.Equal((row, column), OpenXmlPackageHelper.ParseCellReference(address));
    }

    [Theory]
    [InlineData("12A")]
    [InlineData("A0")]
    [InlineData("A1048577")]
    [InlineData("XFE1")]
    public void 无效单元格地址_应明确报错(string address)
    {
        Assert.Throws<FormatException>(() => OpenXmlPackageHelper.ParseCellReference(address));
    }

    [Fact]
    public void 区域地址_应支持单格和带绝对引用的矩形()
    {
        Assert.Equal((2, 1, 6, 27), OpenXmlPackageHelper.ParseRangeReference("$A$2:$AA$6"));
        Assert.Equal((7, 3, 7, 3), OpenXmlPackageHelper.ParseRangeReference("C7"));
    }

    [Fact]
    public void 工作表名称_应加引号并转义名称中的单引号()
    {
        Assert.Equal("'表2-1 O''Brien'", OpenXmlPackageHelper.FormatSheetPrefix("表2-1 O'Brien"));
    }

    [Fact]
    public void OLE2文件_应识别完整文件头并提示加密或旧格式()
    {
        WithTempWorkbook(path =>
        {
            File.WriteAllBytes(path, [0xD0, 0xCF, 0x11, 0xE0]);
            Assert.False(OpenXmlPackageHelper.IsOle2EncryptedOrLegacyFile(path));

            File.WriteAllBytes(path, [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]);
            Assert.True(OpenXmlPackageHelper.IsOle2EncryptedOrLegacyFile(path));
            var exception = Assert.Throws<InvalidDataException>(() => OpenXmlPackageHelper.EnsureValidXlsxFile(path));
            Assert.Contains("加密", exception.Message);
        });
    }

    [Fact]
    public void 工作簿预检_应校验扩展名压缩包和工作簿部件是否存在()
    {
        WithTempWorkbook(path =>
        {
            Assert.Throws<FileNotFoundException>(() => OpenXmlPackageHelper.EnsureValidXlsxFile(path));

            File.WriteAllText(path, "不是压缩包");
            Assert.Throws<InvalidDataException>(() => OpenXmlPackageHelper.EnsureValidXlsxFile(path));

            using (var file = File.Create(path))
            using (var archive = new ZipArchive(file, ZipArchiveMode.Create))
            {
                WriteEntry(archive, "其他.xml", "<other/>");
            }
            Assert.Throws<InvalidDataException>(() => OpenXmlPackageHelper.EnsureValidXlsxFile(path));

            using (var archive = ZipFile.Open(path, ZipArchiveMode.Update))
            {
                WriteEntry(archive, "xl/workbook.xml", $"<workbook xmlns='{SpreadsheetNamespace}'/>");
            }
            OpenXmlPackageHelper.EnsureValidXlsxFile(path);

            var oldFormat = Path.ChangeExtension(path, ".xls");
            File.Copy(path, oldFormat);
            Assert.Throws<InvalidDataException>(() => OpenXmlPackageHelper.EnsureValidXlsxFile(oldFormat));

            var locked = Path.Combine(Path.GetDirectoryName(path)!, "~$测试.xlsx");
            File.Copy(path, locked);
            Assert.Throws<InvalidDataException>(() => OpenXmlPackageHelper.EnsureValidXlsxFile(locked));
        });
    }

    [Fact]
    public void 保存XML_应以无BOM编码完整替换原部件并保留文本空格()
    {
        using var bytes = new MemoryStream();
        using (var archive = new ZipArchive(bytes, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteEntry(archive, "xl/part.xml", $"<原值>{new string('旧', 256)}</原值>");
        }

        using (var archive = new ZipArchive(bytes, ZipArchiveMode.Update, leaveOpen: true))
        {
            var updated = XDocument.Parse("<数据><文字> 表名 &#13;换行</文字><空格>   </空格></数据>",
                LoadOptions.PreserveWhitespace);
            OpenXmlPackageHelper.SaveXmlEntry(archive, "xl/part.xml", updated);
        }

        using var result = new ZipArchive(bytes, ZipArchiveMode.Read);
        Assert.Single(result.Entries);
        using var stream = result.Entries[0].Open();
        Assert.Equal((int)'<', stream.ReadByte());
        var document = OpenXmlPackageHelper.LoadXmlEntry(result, "xl/part.xml");
        Assert.Equal(" 表名 \r换行", document.Root!.Element("文字")!.Value);
        Assert.Equal("   ", document.Root.Element("空格")!.Value);
    }

    [Fact]
    public void 读取XML_缺少部件或包含文档类型声明时应报错()
    {
        using var archive = new ZipArchive(new MemoryStream(), ZipArchiveMode.Update);
        Assert.Throws<InvalidDataException>(() => OpenXmlPackageHelper.LoadXmlEntry(archive, "xl/missing.xml"));
        WriteEntry(archive, "xl/part.xml", "<!DOCTYPE data [<!ENTITY x '文字'>]><data>&x;</data>");

        Assert.Throws<XmlException>(() => OpenXmlPackageHelper.LoadXmlEntry(archive, "xl/part.xml"));
    }

    [Fact]
    public void 工作表部件_应按工作簿位置读取绝对和相对路径()
    {
        using var archive = new ZipArchive(new MemoryStream(), ZipArchiveMode.Update);
        WriteEntry(archive, "xl/workbook.xml", $"""
            <workbook xmlns="{SpreadsheetNamespace}" xmlns:r="{RelationshipNamespace}">
              <sheets>
                <sheet name="预算表" sheetId="8" r:id="rId2"/>
                <sheet name="图表页" sheetId="9" r:id="rId3"/>
                <sheet name="附表" sheetId="3" r:id="rId1" state="hidden"/>
              </sheets>
            </workbook>
            """);
        WriteEntry(archive, "xl/_rels/workbook.xml.rels", $"""
            <Relationships xmlns="{PackageRelationshipNamespace}">
              <Relationship Id="rId1" Type="{RelationshipNamespace}/worksheet" Target="./worksheets/sheet%201.xml"/>
              <Relationship Id="rId2" Type="{RelationshipNamespace}/worksheet" Target="/xl/worksheets/sheet2.xml"/>
              <Relationship Id="rId3" Type="{RelationshipNamespace}/chartsheet" Target="chartsheets/sheet1.xml"/>
            </Relationships>
            """);

        var parts = OpenXmlPackageHelper.ReadWorksheetParts(archive);

        Assert.Collection(parts,
            first => Assert.Equal(new WorksheetPartInfo(0, "8", "预算表", "visible", "xl/worksheets/sheet2.xml"), first),
            second => Assert.Equal(new WorksheetPartInfo(2, "3", "附表", "hidden", "xl/worksheets/sheet%201.xml"), second));
    }

    [Fact]
    public void 共享字符串_应保留富文本顺序和空格并忽略注音()
    {
        using var archive = new ZipArchive(new MemoryStream(), ZipArchiveMode.Update);
        Assert.Empty(OpenXmlPackageHelper.ReadSharedStrings(archive));
        WriteEntry(archive, "xl/sharedStrings.xml", $"""
            <sst xmlns="{SpreadsheetNamespace}">
              <si><t>普通文本</t></si>
              <si><r><t>期初</t></r><r><t xml:space="preserve"> 余额</t></r><rPh><t>注音</t></rPh></si>
              <si><t/></si>
            </sst>
            """);

        Assert.Equal(["普通文本", "期初 余额", ""], OpenXmlPackageHelper.ReadSharedStrings(archive));
    }

    [Fact]
    public void 写入模式_应能创建可回读的新XML部件()
    {
        const string fileName = "输入资料.xlsx";
        using var bytes = new MemoryStream();
        using (var archive = new ZipArchive(bytes, ZipArchiveMode.Create, leaveOpen: true))
        {
            OpenXmlPackageHelper.SaveXmlEntry(archive, "xl/part.xml", new XDocument(new XElement("名称", fileName)));
        }
        using var result = new ZipArchive(bytes, ZipArchiveMode.Read);

        Assert.Equal(fileName, OpenXmlPackageHelper.LoadXmlEntry(result, "xl/part.xml").Root!.Value);
    }

    [Fact]
    public void 工作表打印节点_应插在数据和扩展节点之间并保持架构顺序()
    {
        var root = new XElement(Ns + "worksheet", new XElement(Ns + "sheetData"), new XElement(Ns + "extLst"));

        foreach (var name in new[] { "pageSetup", "printOptions", "headerFooter", "pageMargins", "sheetViews" })
        {
            OpenXmlPackageHelper.InsertWorksheetElementInOrder(root, new XElement(Ns + name));
        }

        Assert.Equal(["sheetViews", "sheetData", "printOptions", "pageMargins", "pageSetup", "headerFooter", "extLst"],
            root.Elements().Select(element => element.Name.LocalName));
    }

    [Fact]
    public void 工作簿定义名称_应放在工作表清单与计算属性之间()
    {
        var root = new XElement(Ns + "workbook", new XElement(Ns + "sheets"), new XElement(Ns + "calcPr"));

        OpenXmlPackageHelper.InsertWorkbookElementInOrder(root, new XElement(Ns + "definedNames"));

        Assert.Equal(["sheets", "definedNames", "calcPr"], root.Elements().Select(element => element.Name.LocalName));
    }

    [Fact]
    public void 字体子节点_应按约定顺序插入并保留原属性()
    {
        var root = new XElement(Ns + "font", new XElement(Ns + "sz", new XAttribute("val", 12)), new XElement(Ns + "family"));
        foreach (var name in new[] { "scheme", "name", "b", "color", "vertAlign" })
        {
            OpenXmlPackageHelper.InsertFontChildInOrder(root, new XElement(Ns + name));
        }

        Assert.Equal(["b", "vertAlign", "sz", "color", "name", "family", "scheme"],
            root.Elements().Select(element => element.Name.LocalName));
        Assert.Equal("12", (string?)root.Element(Ns + "sz")?.Attribute("val"));
    }

    private static void WriteEntry(ZipArchive archive, string entryPath, string xml)
    {
        using var writer = new StreamWriter(archive.CreateEntry(entryPath).Open());
        writer.Write(xml);
    }

    private static void WithTempWorkbook(Action<string> test)
    {
        var directory = Directory.CreateTempSubdirectory("Excel排版测试");
        try
        {
            test(Path.Combine(directory.FullName, "测试.xlsx"));
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }
}
