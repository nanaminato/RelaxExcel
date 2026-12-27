using RelaxExcel.Excel.Analysis;
using RelaxExcel.Excel.Packaging;
using RelaxExcel.Excel.Verification;

namespace RelaxExcel.Excel.Optimization;

/// <summary>
/// Rewrites only the parts needed to merge provably identical cell formats. Every other
/// package part is copied byte-for-byte, and the result is verified before it is published.
/// </summary>
public sealed class ExcelStyleOptimizer
{
    public ExcelOptimizationResult Optimize(string inputPath, string outputPath,
        IProgress<ExcelOptimizationProgress>? progress = null, CancellationToken cancellationToken = default,
        ExcelStyleOptimizationOptions? options = null, bool overwrite = true)
    {
        if (string.IsNullOrWhiteSpace(inputPath)) throw new ArgumentException("A workbook path is required.", nameof(inputPath));
        if (string.IsNullOrWhiteSpace(outputPath)) throw new ArgumentException("An output path is required.", nameof(outputPath));
        var input = Path.GetFullPath(inputPath);
        var output = Path.GetFullPath(outputPath);
        if (!File.Exists(input)) throw new FileNotFoundException("The workbook was not found.", input);
        if (!ExcelStyleAnalyzer.IsSupported(input))
            throw new NotSupportedException("Only .xlsx and .xlsm workbooks can be optimized; .xls is a different binary format.");
        using var publisher = new WorkbookPublisher(input, output, overwrite);
        var temporary = publisher.TemporaryPath;
        using var package = new OoxmlPackage(input);
        var styles = StyleSheetDocument.Load(package);
        var worksheets = ExcelStyleAnalyzer.ReadWorksheets(package);
        var inputFileSize = new FileInfo(input).Length;
        var inputStylesBytes = package.LengthOf("xl/styles.xml");
        progress?.Report(new ExcelOptimizationProgress(ExcelOptimizationPhase.Reading, 0, worksheets.Count));
        cancellationToken.ThrowIfCancellationRequested();
        var destructive = options?.DestructiveStyleCleanup == true;
        var context = StyleOptimizationContext.Read(package, styles, worksheets, cancellationToken,
            destructiveStyleCleanup: destructive);
        var plan = StyleDeduplicationPlan.Build(styles, context: context, options: options, cancellationToken: cancellationToken);
        var (remapped, digests) = WorkbookWriter.Write(package, input, temporary, worksheets, plan,
            destructive, progress, cancellationToken);
        progress?.Report(new ExcelOptimizationProgress(ExcelOptimizationPhase.Verifying, 0, worksheets.Count));
        cancellationToken.ThrowIfCancellationRequested();
        var (checks, outputStylesBytes, outputBaseCount) = WorkbookVerifier.Verify(package, temporary,
            worksheets, plan, digests, progress, cancellationToken);
        var verified = checks.All(check => check.Passed);
        progress?.Report(new ExcelOptimizationProgress(ExcelOptimizationPhase.WritingOutput, 1, 1));
        if (!verified)
            throw new InvalidDataException(
                "The optimized workbook failed verification and was discarded: " +
                string.Join("; ", checks.Where(check => !check.Passed).Select(check => $"{check.Key} ({check.Detail})")));

        publisher.Publish(cancellationToken);
        return new ExcelOptimizationResult(input, output, inputFileSize, new FileInfo(output).Length,
            styles.CellXfs.Count, plan.KeptCount, inputStylesBytes, outputStylesBytes,
            remapped, worksheets.Count, checks, true)
        {
            IsLossy = destructive,
            VerificationScope = destructive ? ExcelStyleOptimizationOptions.DestructiveVerificationScope : "SemanticEquivalenceAndPackageIntegrity",
            Warnings = destructive ? [ExcelStyleOptimizationOptions.DestructiveStyleRisk] : [],
            CellXfMap = plan.Map,
            CellStyleXfMap = plan.BaseMap,
            NamedStyleMap = plan.NamedMap,
            InputCellStyleXfCount = styles.CellStyleXfs.Count,
            OutputCellStyleXfCount = outputBaseCount,
            TableChanges = plan.Changes,
            AdvancedOptimizationSkipReason = context.SkipReason
        };
    }
}
