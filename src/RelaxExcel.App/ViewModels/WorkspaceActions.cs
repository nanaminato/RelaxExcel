using RelaxExcel.Core.Import;

namespace RelaxExcel.App.ViewModels;

internal sealed class WorkspaceActions(WorkspaceViewModel workspace, ImageImportService importer, ExcelExportService exporter)
{
    private WorkspaceViewModel Workspace => workspace;

    public Task DropPathsAsync(IReadOnlyList<string> paths, CancellationToken cancellationToken = default) =>
        ImportPathsAsync(paths, cancellationToken, expandFolders: true);

    public async Task<bool> ImportPathsAsync(IReadOnlyList<string> paths, CancellationToken cancellationToken = default,
        bool expandFolders = false)
    {
        if (Workspace.Closing || paths.Count == 0) return false;
        if (Workspace.IsBusy)
        {
            if (expandFolders) Workspace.Message = Workspace.Text["DropBusy"];
            return false;
        }
        using var operation = Workspace.Operations.Begin(OperationKind.Import, cancellationToken);
        Workspace.Message = Workspace.Text["Importing"];
        try
        {
            var result = await importer.ImportAsync(paths, expandFolders, batch =>
            {
                if (expandFolders) Workspace.ShowHome();
                Workspace.AddImages(batch.Images);
                Workspace.Progress = (double)batch.Processed / batch.Total;
                Workspace.Message = Workspace.Text["Importing"] + $" {batch.Processed}/{batch.Total}";
            }, operation.Token);
            var message = result.Errors.Count > 0 ? Workspace.Text["ImportErrors"] + string.Join("; ", result.Errors)
                : result.Count > 0 ? Workspace.Text["Imported"] : Workspace.Text["DropNoImages"];
            if (result.Issues.Count > 0)
                message = (result.Count + result.Errors.Count == 0 ? "" : message + " · ") + DescribeIssues(result.Issues);
            Workspace.Message = message;
            return result.Count > 0;
        }
        catch (OperationCanceledException) { Workspace.Message = Workspace.Text["ImportCancelled"]; }
        catch (Exception error) { Workspace.Message = Workspace.Text["ImportErrors"] + error.Message; }
        return false;
    }

    private string DescribeIssues(IReadOnlyList<DropIssue> issues) =>
        Workspace.Text["DropErrors"] + string.Join("; ", issues.Select(issue =>
            Workspace.Text[issue.Kind == DropIssueKind.NotFound ? "DropNotFound" : "DropUnreadable"] + " " + issue.Path));


    internal async Task ExportAsync()
    {
        if (Workspace.Closing || !Workspace.CanExport) return;
        var snapshot = Workspace.ExportSelection();
        using var operation = Workspace.Operations.Begin(OperationKind.Export);
        var token = operation.Token;
        Task? excelWork = null;
        try
        {
            var options = Workspace.Settings.CreateOptions(Workspace.Text);
            Workspace.Message = Workspace.Text["PreparingExcel"];
            var reporting = operation.Progress<int>(n =>
            {
                Workspace.Progress = (double)n / snapshot.Length;
                Workspace.Message = Workspace.Text["Exporting"] + $" {n}/{snapshot.Length}";
            });
            excelWork = exporter.ExportAsync(snapshot, options, reporting, token);
            await excelWork.WaitAsync(token);
            token.ThrowIfCancellationRequested();
            if (snapshot.Length > 0) Workspace.MarkExported(snapshot);
            Workspace.Progress = 1;
            Workspace.Message = Workspace.Text[snapshot.Length == 0 ? "WorkbookPrepared" : "Exported"];
        }
        catch (OperationCanceledException)
        {
            if (excelWork is not null)
            {
                Workspace.ExcelExportPending = true;
                Workspace.Message = Workspace.Text["ExportCancelWaiting"];
                _ = ObserveCancelledExcelAsync(excelWork);
            }
            else Workspace.Message = Workspace.Text["ExportCancelled"];
        }
        catch (ExcelLowIntegrityException) { Workspace.Message = Workspace.Text["ExcelLowIntegrity"]; }
        catch (ExcelExportException error) { Workspace.Message = Workspace.Text["ExportError"] + error.Describe(key => Workspace.Text[key]); }
        catch (Exception error) { Workspace.Message = Workspace.Text["ExportError"] + error.Message; }
    }

    private async Task ObserveCancelledExcelAsync(Task pending)
    {
        var waitingMessage = Workspace.Message;
        try { await pending; }
        catch (Exception) { /* The user has already cancelled this export. */ }
        if (Workspace.Closing) return;
        Workspace.ExcelExportPending = false;
        if (Workspace.Message == waitingMessage)
            Workspace.Message = Workspace.Text["ExportCancelled"];
    }
}
