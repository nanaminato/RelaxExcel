using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Xml;
using RelaxExcel.Excel.Analysis;
using RelaxExcel.Excel.Optimization;

namespace RelaxExcel.Excel.Packaging;

internal static class WorkbookWriter
{
    // Retain only digests for verification. Patched XML is scoped to one ZIP entry.
    internal static (int Remapped, Dictionary<string, byte[]> Digests) Write(
        OoxmlPackage package, string input, string temporary, IReadOnlyList<WorkbookSheet> worksheets,
        StyleDeduplicationPlan plan, bool destructive, IProgress<ExcelOptimizationProgress>? progress,
        CancellationToken token)
    {
        var digests = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        token.ThrowIfCancellationRequested();
        if (destructive && !plan.Changed)
        {
            File.Copy(input, temporary, overwrite: false);
            return (0, digests);
        }

        var sheets = worksheets.ToDictionary(sheet => sheet.PartName, StringComparer.OrdinalIgnoreCase);
        var remapped = 0;
        var processed = 0;
        using var file = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None);
        using var archive = new ZipArchive(file, ZipArchiveMode.Create);
        foreach (var entry in package.Archive.Entries)
        {
            token.ThrowIfCancellationRequested();
            if (plan.Changed && entry.FullName.Equals("xl/styles.xml", StringComparison.OrdinalIgnoreCase))
                WriteEntry(archive, entry, plan.StylesXml, digests);
            else if (plan.Changed && sheets.TryGetValue(entry.FullName, out var sheet))
            {
                progress?.Report(new ExcelOptimizationProgress(ExcelOptimizationPhase.RewritingWorksheets, processed, worksheets.Count));
                remapped += WriteSheet(archive, entry, sheet, plan.Map, digests, token);
                progress?.Report(new ExcelOptimizationProgress(ExcelOptimizationPhase.RewritingWorksheets, ++processed, worksheets.Count));
            }
            else CopyEntry(archive, entry, token);
        }
        progress?.Report(new ExcelOptimizationProgress(ExcelOptimizationPhase.RewritingStyles, worksheets.Count, worksheets.Count));
        return (remapped, digests);
    }

    private static int WriteSheet(ZipArchive archive, ZipArchiveEntry entry, WorkbookSheet sheet,
        int[] map, Dictionary<string, byte[]> digests, CancellationToken token)
    {
        using var source = entry.Open();
        var patches = RemapWorksheet(source, map, sheet.Name, token);
        if (patches.Count == 0) CopyEntry(archive, entry, token);
        else
        {
            token.ThrowIfCancellationRequested();
            using var original = entry.Open();
            var bytes = new byte[checked((int)entry.Length)];
            original.ReadExactly(bytes);
            WriteEntry(archive, entry, CellXfsByteRewriter.PatchAttributes(bytes, patches), digests);
        }
        return patches.Count;
    }

    private static Dictionary<(int Element, string Attribute), int> RemapWorksheet(Stream source, int[] map, string sheetName, CancellationToken token)
    {
        var remapped = new Dictionary<(int Element, string Attribute), int>();
        var ordinal = -1;
        using var reader = XmlReader.Create(source, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
        string? sheetNamespace = null;
        while (reader.Read())
        {
            if (reader.NodeType != XmlNodeType.Element) continue;
            sheetNamespace ??= reader.NamespaceURI;
            if ((++ordinal & 1023) == 0) token.ThrowIfCancellationRequested();
            if (reader.NamespaceURI != sheetNamespace) continue;
            var attributeName = reader.LocalName switch
            {
                "c" or "row" => "s",
                "col" => "style",
                _ => null
            };
            if (attributeName is null) continue;
            var attribute = reader.GetAttribute(attributeName);
            if (attribute is null) continue;
            if (!int.TryParse(attribute, NumberStyles.Integer, CultureInfo.InvariantCulture, out var style) ||
                style < 0 || style >= map.Length)
                throw new InvalidDataException(
                    $"Worksheet '{sheetName}' references cell format '{attribute}', which the workbook does not define.");
            var replacement = map[style];
            if (replacement < 0) throw new InvalidDataException("A referenced cell format was collected.");
            if (replacement == style) continue;
            remapped[(ordinal, attributeName)] = replacement;
        }
        return remapped;
    }

    private static void WriteEntry(ZipArchive archive, ZipArchiveEntry original, byte[] bytes, Dictionary<string, byte[]> digests)
    {
        var entry = archive.CreateEntry(original.FullName, CompressionLevel.Optimal);
        CopyMetadata(original, entry);
        using var target = entry.Open();
        digests.Add(original.FullName, SHA256.HashData(bytes));
        target.Write(bytes);
    }

    private static void CopyEntry(ZipArchive archive, ZipArchiveEntry original, CancellationToken token)
    {
        var entry = archive.CreateEntry(original.FullName, CompressionLevel.Optimal);
        CopyMetadata(original, entry);
        using var source = original.Open();
        using var target = entry.Open();
        var buffer = System.Buffers.ArrayPool<byte>.Shared.Rent(81920);
        try
        {
            int read;
            while ((read = source.Read(buffer)) > 0)
            {
                token.ThrowIfCancellationRequested();
                target.Write(buffer, 0, read);
            }
        }
        finally { System.Buffers.ArrayPool<byte>.Shared.Return(buffer); }
    }

    private static void CopyMetadata(ZipArchiveEntry source, ZipArchiveEntry target)
    {
        try { target.LastWriteTime = source.LastWriteTime; }
        catch (ArgumentOutOfRangeException) { }
        target.ExternalAttributes = source.ExternalAttributes;
    }
}
