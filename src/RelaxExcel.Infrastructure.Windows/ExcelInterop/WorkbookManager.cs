using System.Runtime.InteropServices;
using RelaxExcel.Core.Export;
using RelaxExcel.Core.Layout;
using static RelaxExcel.Infrastructure.Windows.ExcelInterop.ComObject;

namespace RelaxExcel.Infrastructure.Windows.ExcelInterop;

internal sealed class WorkbookManager(ExcelStaDispatcher dispatcher)
{
    private const int ExcelApplicationError = unchecked((int)0x800A03EC);
    private const int XlWbatWorksheet = -4167;
    private dynamic? app, workbook, sheet;
    internal dynamic App => app!;
    internal dynamic Workbook => workbook!;
    internal dynamic Sheet => sheet!;
    private CancellationToken ActiveCancellation => dispatcher.ActiveCancellation;

    internal void PrepareWorkbook(string? templatePath, bool createNew)
    {
        var usable = false;
        try { if (!createNew && workbook is not null && sheet is not null) { _ = workbook.Name; _ = sheet.Name; usable = true; } }
        catch (COMException) { }
        if (!usable)
        {
            if (!string.IsNullOrWhiteSpace(templatePath) && !File.Exists(templatePath))
                throw new FileNotFoundException("Excel template", templatePath);
            if (!createNew)
            {
                Release(sheet); sheet = null;
                Release(workbook); workbook = null;
            }
            try { if (app is not null) _ = app.Version; }
            catch (COMException)
            {
                Release(sheet); sheet = null;
                Release(workbook); workbook = null;
                Release(app); app = null;
            }
            if (app is null && ExcelProcessIntegrity.IsLow()) throw new ExcelLowIntegrityException();
            try
            {
                app ??= Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application")
                    ?? throw new InvalidOperationException("Microsoft Excel COM is unavailable."));
            }
            catch (Exception error) { throw new ExcelExportException("ExportStageStartExcel", error); }
            object? books = null, sheets = null, newWorkbook = null;
            var stage = "ExportStageWorkbook";
            try
            {
                books = app!.Workbooks;
                newWorkbook = CreateWorkbook(books, templatePath);
                ActiveCancellation.ThrowIfCancellationRequested();
                stage = "ExportStageWorksheet";
                sheets = ((dynamic)newWorkbook).Worksheets;
                object newSheet = ((dynamic)sheets)[1];
                Release(sheet); Release(workbook);
                sheet = newSheet;
                workbook = newWorkbook; newWorkbook = null;
            }
            catch (Exception error)
            {
                if (ActiveCancellation.IsCancellationRequested && newWorkbook is not null)
                {
                    try { ((dynamic)newWorkbook).Close(false); }
                    catch (Exception) { /* Keep the cancellation result. */ }
                }
                if (workbook is null) ReleaseFailedStartup(books);
                ActiveCancellation.ThrowIfCancellationRequested();
                throw new ExcelExportException(stage, error);
            }
            finally { Release(sheets); Release(newWorkbook); Release(books); }
        }
    }

    private object CreateWorkbook(object books, string? templatePath)
    {
        ActiveCancellation.ThrowIfCancellationRequested();
        dynamic workbooks = books;
        if (!string.IsNullOrWhiteSpace(templatePath))
            return workbooks.Add(Path.GetFullPath(templatePath));

        try { return workbooks.Add(); }
        catch (COMException error) when (error.HResult == ExcelApplicationError)
        {
            ActiveCancellation.ThrowIfCancellationRequested();
            // Only the default blank-workbook path may fall back to a single worksheet.
            return workbooks.Add(XlWbatWorksheet);
        }
    }

    private void ReleaseFailedStartup(object? books)
    {
        try
        {
            object? failedApp = app;
            if (failedApp is null || books is null) return;
            dynamic instance = failedApp;
            if ((int)((dynamic)books).Count == 0 && instance.UserControl == false)
                instance.Quit();
        }
        catch (Exception) { /* Keep the workbook creation failure. */ }
        finally { Release(app); app = null; }
    }

    internal void Close()
    {
        try
        {
            // A failed startup must not leave an invisible empty Excel process.
            if (app is not null)
            {
                object? books = null;
                try { books = app.Workbooks; if ((int)((dynamic)books).Count == 0) app.Quit(); }
                finally { Release(books); }
            }
        }
        catch (COMException) { /* Excel may already have exited. */ }
        finally { Release(sheet); Release(workbook); Release(app); sheet = workbook = app = null; }
    }
}
