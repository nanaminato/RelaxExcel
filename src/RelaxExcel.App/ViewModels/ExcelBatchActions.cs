using RelaxExcel.Excel;
using RelaxExcel.Excel.Batch;

namespace RelaxExcel.App.ViewModels;

internal sealed class ExcelBatchActions(WorkspaceViewModel workspace, WorkbookOptimizationService service)
{
    private WorkspaceViewModel Workspace => workspace;

    internal async Task ScanExcelBatchAsync(string inputFolder, string outputFolder, bool recursive,
        CancellationToken cancellationToken = default)
    {
        if (Workspace.IsBusy || Workspace.Closing) return;
        if (!Directory.Exists(inputFolder))
        {
            Workspace.Message = Workspace.Text["BatchInputRequired"];
            return;
        }
        using var operation = Workspace.Operations.Begin(OperationKind.Scan, cancellationToken);
        var token = operation.Token;
        Workspace.Message = Workspace.Text["BatchScanning"];
        try
        {
            var discovery = await service.ScanAsync(inputFolder, outputFolder, recursive, token);
            token.ThrowIfCancellationRequested();
            if (Workspace.Closing) return;
            Workspace.ExcelTool.Batch.ApplyDiscovery(discovery);
            Workspace.Progress = 1;
            Workspace.Message = Workspace.ExcelTool.Batch.HasIssues
                ? Workspace.ExcelTool.Batch.Summary + " · " + Workspace.ExcelTool.Batch.IssuesText
                : Workspace.ExcelTool.Batch.Summary;
        }
        catch (OperationCanceledException) { Workspace.Message = Workspace.Text["BatchScanCancelled"]; }
        catch (Exception error) { Workspace.Message = Workspace.Text["BatchScanFailed"] + error.Message; }
    }

    internal async Task RunExcelBatchAsync(CancellationToken cancellationToken = default)
    {
        if (Workspace.IsBusy || Workspace.Closing) return;
        var batch = Workspace.ExcelTool.Batch;
        if (!Directory.Exists(batch.InputFolder))
        {
            Workspace.Message = Workspace.Text["BatchInputRequired"];
            return;
        }
        if (string.IsNullOrWhiteSpace(batch.OutputFolder))
        {
            Workspace.Message = Workspace.Text["BatchOutputRequired"];
            return;
        }
        var files = batch.Files.ToArray();
        if (files.Length == 0)
        {
            Workspace.Message = Workspace.Text["BatchNoFiles"];
            return;
        }

        using var operation = Workspace.Operations.Begin(OperationKind.Batch, cancellationToken);
        var token = operation.Token;
        Workspace.Message = Workspace.Text["BatchStarting"];
        try
        {
            var reporting = operation.Progress<ExcelBatchProgress>(report =>
            {
                batch.ApplyProgress(report);
                // A completion report already counts the finished file; do not add FileProgress twice.
                var work = report.LastResult is null ? report.Completed + report.FileProgress : report.Completed;
                Workspace.Progress = report.Total > 0 ? Math.Clamp(work / report.Total, 0, 1) : 0;
                var current = Math.Min(report.Completed + (report.LastResult is null ? 1 : 0), report.Total);
                if (report.CurrentFile is { } file)
                    Workspace.Message = string.Format(Workspace.Text["BatchProcessing"], file,
                        Math.Max(1, current), report.Total);
            });
            var request = new BatchRequest(files, batch.OutputFolder, batch.Overwrite,
                Workspace.Settings.AppendOptimizationSuffix, batch.OptimizationOptions);
            batch.ResetResults();
            var result = await service.RunAsync(request, reporting, token);
            if (Workspace.Closing) return;
            batch.Complete(result);
            Workspace.Progress = 1;
            Workspace.Message = result.Cancelled ? Workspace.Text["BatchCancelled"] : batch.Summary;
        }
        catch (OperationCanceledException) { Workspace.Message = Workspace.Text["BatchCancelled"]; }
        catch (Exception error) { Workspace.Message = Workspace.Text["BatchRunFailed"] + error.Message; }
    }
}
