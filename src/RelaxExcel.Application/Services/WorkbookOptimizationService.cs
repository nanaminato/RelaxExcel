using RelaxExcel.Excel;
using RelaxExcel.Excel.Analysis;
using RelaxExcel.Excel.Batch;
using RelaxExcel.Excel.Optimization;

namespace RelaxExcel.Application.Services;

public sealed record BatchRequest(IReadOnlyList<ExcelBatchFile> Files, string OutputFolder,
    bool Overwrite, bool AppendSuffix, ExcelStyleOptimizationOptions Options);

public sealed class WorkbookOptimizationService
{
    public Task<ExcelBatchDiscovery> ScanAsync(string input, string? output, bool recursive, CancellationToken token) =>
        Task.Run(() => ExcelWorkbookFinder.Find(input, recursive, string.IsNullOrWhiteSpace(output) ? null : output, token), token);

    public Task<ExcelBatchOutcome> RunAsync(BatchRequest request, IProgress<ExcelBatchProgress> progress,
        CancellationToken token) => Task.Run(() => new ExcelBatchOptimizer().Optimize(request.Files, request.OutputFolder,
            request.Overwrite, progress, token, request.Options, request.AppendSuffix), token);

    public Task<ExcelStyleAnalysis> AnalyzeAsync(string path, ExcelStyleOptimizationOptions options,
        IProgress<ExcelAnalysisProgress>? progress, CancellationToken token) =>
        Task.Run(() => new ExcelStyleAnalyzer().Analyze(path, token, progress, options), token);

    public Task<ExcelOptimizationResult> OptimizeAsync(string input, string output, ExcelStyleOptimizationOptions options,
        IProgress<ExcelOptimizationProgress> progress, CancellationToken token) =>
        Task.Run(() => new ExcelStyleOptimizer().Optimize(input, output, progress, token, options), token);
}
