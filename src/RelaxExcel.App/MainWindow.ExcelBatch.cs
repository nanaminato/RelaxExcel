using Avalonia.Controls;
using Avalonia.Interactivity;
using RelaxExcel.Excel;

namespace RelaxExcel.App;

public sealed partial class MainWindow
{
    private void ExcelBatchClicked(object? sender, RoutedEventArgs e) => Workspace.ShowExcelBatch();
    private async void ScanExcelBatchRequested(object? sender, EventArgs e) =>
        await ExcelBatchActions.ScanExcelBatchAsync(Workspace.ExcelTool.Batch.InputFolder, Workspace.ExcelTool.Batch.OutputFolder,
            Workspace.ExcelTool.Batch.Recursive);
    private async void RunExcelBatchRequested(object? sender, EventArgs e) => await ExcelBatchActions.RunExcelBatchAsync();
}
