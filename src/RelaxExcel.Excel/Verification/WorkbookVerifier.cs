using System.Globalization;
using System.Xml.Linq;
using RelaxExcel.Excel.Analysis;
using RelaxExcel.Excel.Optimization;
using RelaxExcel.Excel.Packaging;

namespace RelaxExcel.Excel.Verification;

internal static class WorkbookVerifier
{
    internal static (List<OptimizationCheck> Checks, long StylesBytes, int BaseCount) Verify(
        OoxmlPackage package, string temporary, IReadOnlyList<WorkbookSheet> worksheets,
        StyleDeduplicationPlan plan, IReadOnlyDictionary<string, byte[]> digests,
        IProgress<ExcelOptimizationProgress>? progress, CancellationToken token)
    {
        using var output = new OoxmlPackage(temporary);
        var styles = StyleSheetDocument.Load(output);
        StyleDiagnostics.References(styles);
        var checks = new List<OptimizationCheck>
        {
            CheckStyleSections(plan.Document, styles.Document),
            CheckCellXfs(plan, styles),
            CheckWorksheetReferences(package, output, worksheets, plan.OriginalKeys, plan.OutputKeys, token,
                completed => progress?.Report(new ExcelOptimizationProgress(
                    ExcelOptimizationPhase.Verifying, completed, worksheets.Count))),
            CheckPreservedParts(package, output, digests, token),
            CheckOutputFile(temporary)
        };
        return (checks, output.LengthOf("xl/styles.xml"), styles.CellStyleXfs.Count);
    }

    private static OptimizationCheck CheckStyleSections(XDocument input, XDocument output)
    {
        var inputSections = Sections(input);
        var outputSections = Sections(output);
        if (inputSections.Count != outputSections.Count)
            return new OptimizationCheck("stylesSections", false, $"{inputSections.Count} → {outputSections.Count}");
        foreach (var (name, key) in inputSections)
            if (!outputSections.TryGetValue(name, out var other) || other != key)
                return new OptimizationCheck("stylesSections", false, name);
        return new OptimizationCheck("stylesSections", true, inputSections.Count.ToString(CultureInfo.InvariantCulture));

        static Dictionary<string, string> Sections(XDocument document) =>
            (document.Root?.Elements() ?? Enumerable.Empty<XElement>())
            .Where(element => element.Name.LocalName != "cellXfs")
            .ToDictionary(element => element.Name.LocalName, OoxmlXml.CanonicalKey);
    }

    private static OptimizationCheck CheckCellXfs(StyleDeduplicationPlan plan, StyleSheetDocument output)
    {
        if (output.CellXfs.Count != plan.KeptCount)
            return new OptimizationCheck("cellXfs", false, $"{plan.KeptCount} → {output.CellXfs.Count}");
        for (var index = 0; index < plan.KeptCount; index++)
            if (OoxmlXml.CanonicalKey(output.CellXfs[index]) != OoxmlXml.CanonicalKey(plan.Kept[index]))
                return new OptimizationCheck("cellXfs", false, "index " + index.ToString(CultureInfo.InvariantCulture));
        var declared = OoxmlXml.IntAttribute(OoxmlXml.Child(output.Root, "cellXfs"), "count");
        return declared == plan.KeptCount
            ? new OptimizationCheck("cellXfs", true, plan.KeptCount.ToString(CultureInfo.InvariantCulture))
            : new OptimizationCheck("cellXfs", false, $"count attribute is {declared?.ToString(CultureInfo.InvariantCulture) ?? "missing"}");
    }

    private static OptimizationCheck CheckWorksheetReferences(OoxmlPackage input, OoxmlPackage output,
        IReadOnlyList<WorkbookSheet> worksheets, IReadOnlyList<string> inputKeys, IReadOnlyList<string> outputKeys,
        CancellationToken token, Action<int> onWorksheetVerified)
    {
        var cells = 0;
        var verified = 0;
        foreach (var sheet in worksheets)
        {
            WorksheetStyleScan before, after;
            using (var stream = input.OpenPart(sheet.PartName))
                before = WorksheetStyleScanner.Scan(stream, inputKeys.Count, sheet.Name, token);
            using (var stream = output.OpenPart(sheet.PartName))
                after = WorksheetStyleScanner.Scan(stream, outputKeys.Count, sheet.Name, token);
            if (before.CellCount != after.CellCount || before.UsedRange != after.UsedRange)
                return new OptimizationCheck("references", false, sheet.Name);
            if (!before.MergedRanges.SequenceEqual(after.MergedRanges, StringComparer.Ordinal))
                return new OptimizationCheck("references", false, sheet.Name + " merged cells");
            if (!SameUsage(before.EffectiveStyleCounts, after.EffectiveStyleCounts, inputKeys, outputKeys) ||
                !SameUsage(before.RawStyleCounts, after.RawStyleCounts, inputKeys, outputKeys))
                return new OptimizationCheck("references", false, sheet.Name + " styles");
            cells += after.CellCount;
            onWorksheetVerified.Invoke(++verified);
        }
        return new OptimizationCheck("references", true, cells.ToString("N0", CultureInfo.InvariantCulture));

        static bool SameUsage(Dictionary<int, int> before, Dictionary<int, int> after,
            IReadOnlyList<string> inputKeys, IReadOnlyList<string> outputKeys)
        {
            var left = Aggregate(before, inputKeys);
            var right = Aggregate(after, outputKeys);
            return left.Count == right.Count && left.All(pair => right.GetValueOrDefault(pair.Key) == pair.Value);

            static Dictionary<string, int> Aggregate(Dictionary<int, int> counts, IReadOnlyList<string> keys)
            {
                var result = new Dictionary<string, int>(StringComparer.Ordinal);
                foreach (var (style, count) in counts)
                {
                    if (style < 0 || style >= keys.Count) return new Dictionary<string, int>(StringComparer.Ordinal);
                    var key = keys[style];
                    result[key] = result.GetValueOrDefault(key) + count;
                }
                return result;
            }
        }
    }

    private static OptimizationCheck CheckPreservedParts(OoxmlPackage input, OoxmlPackage output,
        IReadOnlyDictionary<string, byte[]> digests, CancellationToken token)
    {
        var outputParts = output.Archive.Entries.ToDictionary(entry => entry.FullName, StringComparer.OrdinalIgnoreCase);
        if (outputParts.Count != input.Archive.Entries.Count)
            return new OptimizationCheck("parts", false, $"{input.Archive.Entries.Count} → {outputParts.Count}");
        var preserved = 0;
        foreach (var entry in input.Archive.Entries)
        {
            token.ThrowIfCancellationRequested();
            if (!outputParts.TryGetValue(entry.FullName, out var other))
                return new OptimizationCheck("parts", false, "missing " + entry.FullName);
            if (digests.TryGetValue(entry.FullName, out var expected))
            {
                using var rewritten = other.Open();
                if (!expected.AsSpan().SequenceEqual(
                        System.Security.Cryptography.SHA256.HashData(rewritten)))
                    return new OptimizationCheck("parts", false, "rewritten " + entry.FullName);
                continue;
            }
            if (other.Length != entry.Length)
                return new OptimizationCheck("parts", false, entry.FullName);
            using var before = entry.Open();
            using var after = other.Open();
            if (!System.Security.Cryptography.SHA256.HashData(before).AsSpan().SequenceEqual(
                    System.Security.Cryptography.SHA256.HashData(after)))
                return new OptimizationCheck("parts", false, entry.FullName);
            preserved++;
        }
        return new OptimizationCheck("parts", true, preserved.ToString("N0", CultureInfo.InvariantCulture));
    }

    private static OptimizationCheck CheckOutputFile(string path) =>
        File.Exists(path) && new FileInfo(path).Length > 0
            ? new OptimizationCheck("package", true, "")
            : new OptimizationCheck("package", false, "missing output");
}
