using System.IO.Compression;
using System.Xml.Linq;
using RelaxExcel.Excel;
using RelaxExcel.Excel.Toolbox;
using Xunit;

namespace RelaxExcel.Core.Tests;

public sealed class ToolboxTests : IDisposable
{
    private readonly string root = Directory.CreateTempSubdirectory("rc-toolbox-").FullName;
    public void Dispose() => Directory.Delete(root, recursive: true);

    [Fact]
    public void NamesHandleStepsTailsAndLargeIntegers()
    {
        Assert.Equal(Enumerable.Range(1, 10).Select(i => "No." + i), SheetNames.Sequence("No.{n}", 1, 10));
        Assert.Equal("1-1-10", SheetNames.Sequence("1-1-{n}", 1, 10)[9]);
        Assert.Equal(["1-1-1", "1-1-2", "2-1-1", "2-1-2"], SheetNames.Hierarchy("{a}-{b}-{c}", 2, 1, 2));
        Assert.Equal(["2024-02-28", "2024-02-29", "2024-03-01"],
            SheetNames.Dates("{date:yyyy-MM-dd}", new(2024, 2, 28), new(2024, 3, 1)));
        Assert.Equal(["1-1-1~1-1-2", "1-1-3~1-1-4", "1-1-5~1-1-6", "1-1-7~1-1-8", "1-1-9~1-1-10"],
            SheetNames.Sequence("1-1-{start}~1-1-{end}", 1, 10, group: 2));
        Assert.Equal(["01.1-3", "02.5-7", "03.9-9"], SheetNames.Sequence("{index:00}.{start}-{end}", 1, 10, 2, 2));
        Assert.Equal(["2147483647"], SheetNames.Sequence("{n}", int.MaxValue, int.MaxValue, int.MaxValue, int.MaxValue));
        Assert.Throws<ArgumentException>(() => SheetNames.Sequence("{n}", 0, int.MaxValue));
        Assert.Throws<ArgumentException>(() => SheetNames.Sequence("{typo}", 1, 1));
        Assert.Throws<ArgumentException>(() => SheetNames.Validate(["abc", "ABC"]));
        Assert.Throws<ArgumentException>(() => SheetNames.Validate(["x/y"]));
        Assert.Throws<ArgumentException>(() => SheetNames.Validate([new string('a', 32)]));
    }

    [Fact]
    public void GeneratesEmptySheetsWithSharedStylesAndWholeColumnFormatting()
    {
        string file = Path.Combine(root, "layout.xlsx");
        var layout = new WorksheetLayout(18.75, 12, false, [("B, 5:6", "#fff2cc"), ("AA-XFD", "abcd12")]);
        WorkbookGenerator.Create(file, ["A&B", "Second"], layout);
        using (var zip = ZipFile.OpenRead(file))
        {
            XElement Read(string part)
            {
                using var stream = zip.GetEntry("xl/" + part + ".xml")!.Open();
                return XElement.Load(stream);
            }
            var styles = Read("styles");
            XNamespace s = styles.Name.Namespace;
            Assert.Equal(["FFFFF2CC", "FFABCD12"], styles.Descendants(s + "fgColor").Select(c => (string?)c.Attribute("rgb")));
            Assert.Equal(3, styles.Element(s + "cellXfs")!.Elements().Count());
            var sheet = Read("worksheets/sheet1");
            Assert.True(XNode.DeepEquals(sheet, Read("worksheets/sheet2")));
            Assert.Equal(18.75, (double)sheet.Element(s + "sheetFormatPr")!.Attribute("defaultRowHeight")!);
            Assert.Equal("0", (string?)sheet.Descendants(s + "sheetView").Single().Attribute("showGridLines"));
            Assert.Empty(sheet.Element(s + "sheetData")!.Elements());
            var columns = sheet.Descendants(s + "col").ToArray();
            Assert.All(columns, col => Assert.InRange((double)col.Attribute("width")!, 12.7, 12.72));
            Assert.Equal(["1:1/", "2:2/1", "3:4/", "5:6/1", "7:26/", "27:16384/2"],
                columns.Select(c => $"{c.Attribute("min")!.Value}:{c.Attribute("max")!.Value}/{c.Attribute("style")?.Value}"));
        }
        var before = File.ReadAllBytes(file);
        Assert.ThrowsAny<IOException>(() => WorkbookGenerator.Create(file, ["new"]));
        Assert.Equal(before, File.ReadAllBytes(file));
        Assert.Empty(Directory.GetFiles(root, "*.partial"));
    }

    [Fact]
    public void RejectsInvalidDimensionsColorsColumnsAndOverlaps()
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => new WorksheetLayout(double.NaN));
        Assert.Throws<ArgumentOutOfRangeException>(() => new WorksheetLayout(410));
        Assert.Throws<ArgumentOutOfRangeException>(() => new WorksheetLayout(columnWidth: 256));
        Assert.Throws<ArgumentOutOfRangeException>(() => new WorksheetLayout(columnWidth: 0));
        foreach (string bad in new[] { "", "A0", "0", "-1", "XFE", "16385", "B:A", "1-3:5", "A,1", "A:C,B" })
            Assert.Throws<FormatException>(() => new WorksheetLayout(rules: [(bad, "123456")]));
        Assert.Throws<FormatException>(() => new WorksheetLayout(rules: [("A:B", "#abcdef"), ("2", "ffeecc")]));
        Assert.Throws<FormatException>(() => new WorksheetLayout(rules: [("B", "#11111Z")]));
        Assert.Equal(["A:A", "AA:AB", "XFD:XFD"], new WorksheetLayout(rules: [("aa-ab，1,16384", "112233")]).Fills.Select(c => c.Address));
    }

    [Fact]
    public void FillAloneKeepsDefaultDimensionsAndGridlines()
    {
        string file = Path.Combine(root, "defaults.xlsx");
        WorkbookGenerator.Create(file, ["Only"], new WorksheetLayout(rules: [("C", "00ff00")]));
        using var zip = ZipFile.OpenRead(file);
        using var stream = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        var sheet = XElement.Load(stream);
        var ns = sheet.Name.Namespace;
        Assert.Null(sheet.Element(ns + "sheetViews"));
        Assert.Null(sheet.Element(ns + "sheetFormatPr"));
        var col = sheet.Descendants(ns + "col").Single();
        Assert.Equal(9.140625, (double)col.Attribute("width")!);
        Assert.Null(col.Attribute("customWidth"));
    }

    // Minimal test-only drawing relationships. The extractor preserves the original bytes.
    private static void CreatePictureFixture(string file, string[] names, int count = 2)
    {
        WorkbookGenerator.Create(file, names);
        using var zip = ZipFile.Open(file, ZipArchiveMode.Update);
        void Write(string path, string xml)
        {
            zip.GetEntry(path)?.Delete();
            using var writer = new StreamWriter(zip.CreateEntry(path).Open());
            writer.Write(xml);
        }
        int n = 0;
        for (int sheet = 1; sheet <= names.Length; sheet++)
        {
            Write($"xl/worksheets/sheet{sheet}.xml", "<worksheet><drawing id='d'/></worksheet>");
            Write($"xl/worksheets/_rels/sheet{sheet}.xml.rels",
                $"<Relationships><Relationship Type='rel/drawing' Id='d' Target='../drawings/drawing{sheet}.xml'/></Relationships>");
            var drawing = new XElement("drawing");
            var rels = new XElement("Relationships");
            for (int i = 1; i <= count; i++)
            {
                n++;
                drawing.Add(new XElement("pic", new XElement("blip", new XAttribute("embed", i))));
                rels.Add(new XElement("Relationship", new XAttribute("Id", i), new XAttribute("Type", "rel/image"),
                    new XAttribute("Target", $"../media/image{n}.png")));
                using var output = zip.CreateEntry($"xl/media/image{n}.png").Open();
                output.WriteByte((byte)n);
            }
            Write($"xl/drawings/drawing{sheet}.xml", drawing.ToString());
            Write($"xl/drawings/_rels/drawing{sheet}.xml.rels", rels.ToString());
        }
    }

    [Fact]
    public async Task ExtractionUsesDrawingRelationshipsPreservesBytesAndCreatesNewDirectories()
    {
        var path = Path.Combine(root, "sample.xlsx");
        CreatePictureFixture(path, ["CON", "second"]);
        var before = File.ReadAllBytes(path);
        var sheets = PictureExtractor.Inspect(path);
        Assert.Equal(2, sheets.Length);
        Assert.All(sheets, s => Assert.Equal(2, s.Count));
        var first = await PictureExtractor.ExtractAsync(path, root);
        Assert.Equal([1, 2, 3, 4], first.Files.Select(f => (int)File.ReadAllBytes(f).Single()));
        var second = await PictureExtractor.ExtractAsync(path, root, "second");
        Assert.NotEqual(first.Directory, second.Directory);
        Assert.Equal([3, 4], second.Files.Select(f => (int)File.ReadAllBytes(f).Single()));
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public async Task ExternalLinksAreSkippedAndRepeatedReferencesArePreserved()
    {
        var path = Path.Combine(root, "sample.xlsx");
        CreatePictureFixture(path, ["test"], 3);
        using (var zip = ZipFile.Open(path, ZipArchiveMode.Update))
        {
            var entry = zip.GetEntry("xl/drawings/_rels/drawing1.xml.rels")!;
            XDocument doc;
            using (var source = entry.Open()) doc = XDocument.Load(source);
            var links = doc.Root!.Elements().ToArray();
            links[1].SetAttributeValue("Target", "/xl/media/image1.png");
            links[2].SetAttributeValue("TargetMode", "External");
            links[2].SetAttributeValue("Target", "https://example.invalid/no.png");
            using var output = entry.Open();
            output.SetLength(0);
            doc.Save(output);
        }
        var result = await PictureExtractor.ExtractAsync(path, root);
        Assert.Equal(1, result.Skipped);
        Assert.Equal([1, 1], result.Files.Select(f => (int)File.ReadAllBytes(f).Single()));
    }

    [Fact]
    public async Task CancellationCleansStagingAndPreservesDestination()
    {
        string file = Path.Combine(root, "sample.xlsx");
        CreatePictureFixture(file, ["Sheet"]);
        var before = File.ReadAllBytes(file);
        using var generation = new CancellationTokenSource();
        Assert.ThrowsAny<OperationCanceledException>(() =>
            WorkbookGenerator.Create(file, ["changed"], overwrite: true, progress: new CancelAfterOne(generation), token: generation.Token));
        Assert.Equal(before, File.ReadAllBytes(file));
        using var extraction = new CancellationTokenSource();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => PictureExtractor.ExtractAsync(file, root,
            progress: new CancelAfterOne(extraction), token: extraction.Token));
        Assert.Single(Directory.GetFileSystemEntries(root));
    }

    private sealed class CancelAfterOne(CancellationTokenSource source) : IProgress<double>
    {
        public void Report(double value) => source.Cancel();
    }
}
