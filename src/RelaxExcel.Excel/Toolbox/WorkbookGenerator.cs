using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using RelaxExcel.Excel.Packaging;

namespace RelaxExcel.Excel.Toolbox;

public static class WorkbookGenerator
{
    private static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace P = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace C = "http://schemas.openxmlformats.org/package/2006/content-types";

    public static void Create(string path, IEnumerable<string> sheetNames, WorksheetLayout? layout = null,
        bool overwrite = false, IProgress<double>? progress = null, CancellationToken token = default)
    {
        var names = SheetNames.Validate(sheetNames);
        layout ??= new();
        if (!Path.GetExtension(path).Equals(".xlsx", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Expected .xlsx");
        token.ThrowIfCancellationRequested();
        using var output = new WorkbookPublisher(Path.GetFullPath(path), overwrite);
        using (var zip = ZipFile.Open(output.TemporaryPath, ZipArchiveMode.Create))
        {
            var types = new XElement(C + "Types",
                Default("rels", "application/vnd.openxmlformats-package.relationships+xml"),
                Default("xml", "application/xml"),
                Override("workbook.xml", "spreadsheetml.sheet.main"), Override("styles.xml", "spreadsheetml.styles"));
            var sheets = new XElement(S + "sheets");
            var relations = new XElement(P + "Relationships", Relation("styles", "styles", "styles.xml"));
            Save(zip, "_rels/.rels", new XElement(P + "Relationships", Relation("rId1", "officeDocument", "xl/workbook.xml")));
            var styles = layout.Fills.Select(f => f.Rgb).Distinct().Select((rgb, i) => (rgb, index: i + 1))
                .ToDictionary(item => item.rgb, item => item.index);
            Save(zip, "xl/styles.xml", Styles(styles));
            var worksheet = Sheet(layout, styles);
            for (int i = 1; i <= names.Length; i++)
            {
                token.ThrowIfCancellationRequested();
                var part = $"worksheets/sheet{i}.xml";
                types.Add(Override(part, "spreadsheetml.worksheet"));
                relations.Add(Relation($"rId{i}", "worksheet", part));
                // Escape literal SpreadsheetML escape sequences in user-supplied names.
                string name = Regex.Replace(names[i - 1], @"_(?=[xX][0-9a-fA-F]{4}_)", "_x005F_");
                sheets.Add(new XElement(S + "sheet", new XAttribute("name", name), new XAttribute("sheetId", i),
                    new XAttribute(R + "id", $"rId{i}")));
                Save(zip, "xl/" + part, worksheet);
                progress?.Report((double)i / names.Length);
            }
            Save(zip, "xl/workbook.xml", new XElement(S + "workbook", new XAttribute(XNamespace.Xmlns + "r", R), sheets));
            Save(zip, "xl/_rels/workbook.xml.rels", relations);
            Save(zip, "[Content_Types].xml", types);
        }
        output.Publish(token);
    }

    private static XElement Default(string extension, string mime) => new(C + "Default",
        new XAttribute("Extension", extension), new XAttribute("ContentType", mime));
    private static XElement Override(string part, string kind) => new(C + "Override",
        new XAttribute("PartName", "/xl/" + part),
        new XAttribute("ContentType", $"application/vnd.openxmlformats-officedocument.{kind}+xml"));
    private static XElement Relation(string id, string kind, string target) => new(P + "Relationship",
        new XAttribute("Id", id), new XAttribute("Type", $"{R}/{kind}"), new XAttribute("Target", target));
    private static void Save(ZipArchive zip, string part, XElement root)
    {
        using var stream = zip.CreateEntry(part).Open();
        root.Save(stream, SaveOptions.DisableFormatting);
    }

    private static XElement Styles(Dictionary<int, int> styles)
    {
        var root = XElement.Parse($"""
            <styleSheet xmlns="{S}">
              <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
              <fills count="{styles.Count + 2}"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
              <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
              <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
              <cellXfs count="{styles.Count + 1}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
              <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
            </styleSheet>
            """);
        foreach (var (rgb, index) in styles.OrderBy(entry => entry.Value))
        {
            root.Element(S + "fills")!.Add(new XElement(S + "fill",
                new XElement(S + "patternFill", new XAttribute("patternType", "solid"),
                    new XElement(S + "fgColor", new XAttribute("rgb", $"FF{rgb:X6}")),
                    new XElement(S + "bgColor", new XAttribute("indexed", 64)))));
            var xf = new XElement(root.Element(S + "cellXfs")!.Element(S + "xf")!);
            xf.SetAttributeValue("fillId", index + 1);
            xf.SetAttributeValue("applyFill", 1);
            root.Element(S + "cellXfs")!.Add(xf);
        }
        return root;
    }

    private static XElement Sheet(WorksheetLayout layout, Dictionary<int, int> styles)
    {
        var sheet = new XElement(S + "worksheet");
        if (layout.ShowGridlines is bool show)
            sheet.Add(new XElement(S + "sheetViews", new XElement(S + "sheetView",
                new XAttribute("workbookViewId", 0), new XAttribute("showGridLines", show ? 1 : 0))));
        if (layout.RowHeight is double height)
            sheet.Add(new XElement(S + "sheetFormatPr", new XAttribute("defaultRowHeight", height),
                new XAttribute("customHeight", 1)));

        // Store non-overlapping column spans instead of creating a million cells per fill.
        var columns = new XElement(S + "cols");
        int next = 1;
        foreach (var fill in layout.Fills)
        {
            AddColumns(next, fill.First - 1);
            AddColumns(fill.First, fill.Last, styles[fill.Rgb]);
            next = fill.Last + 1;
        }
        AddColumns(next, WorksheetLayout.MaxColumn);
        if (columns.HasElements) sheet.Add(columns);
        sheet.Add(new XElement(S + "sheetData"));
        return sheet;

        void AddColumns(int first, int last, int? style = null)
        {
            if (first > last || (style == null && layout.ColumnWidth == null)) return;
            var col = new XElement(S + "col", new XAttribute("min", first), new XAttribute("max", last));
            // Excel reads a styled col without a width as hidden. Calibri 11 defaults to 64 px
            // including 5 px padding, with 7 px digits. Only flag user overrides as custom.
            double pixels = layout.ColumnWidth is double width
                ? Math.Round(width < 1 ? width * 12 : width * 7 + 5, MidpointRounding.AwayFromZero)
                : 64;
            col.SetAttributeValue("width", Math.Floor(Math.Max(1, pixels) * 256 / 7) / 256);
            if (layout.ColumnWidth.HasValue) col.SetAttributeValue("customWidth", 1);
            if (style.HasValue) col.SetAttributeValue("style", style.Value);
            columns.Add(col);
        }
    }
}
