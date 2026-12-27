using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Platform.Storage;
using RelaxExcel.App.ViewModels;
using RelaxExcel.Excel;
using RelaxExcel.Excel.Analysis;
using RelaxExcel.Excel.Batch;

namespace RelaxExcel.App;

public sealed partial class MainWindow
{
    private void ExcelToolClicked(object? sender, RoutedEventArgs e) => Workspace.ShowExcelTool();
    private async void AnalyzeExcelRequested(object? sender, EventArgs e) =>
        await ExcelToolActions.AnalyzeExcelWorkbookAsync(Workspace.ExcelTool.FilePath);
    private async void OptimizeExcelRequested(object? sender, EventArgs e) => await ChooseAndOptimizeExcelAsync();

    private async Task ChooseAndOptimizeExcelAsync()
    {
        if (Workspace.IsBusy || closed) return;
        var input = Workspace.ExcelTool.FilePath;
        if (!ExcelStyleAnalyzer.IsSupported(input) || !File.Exists(input))
        {
            Workspace.Message = Workspace.Text["ExcelNoWorkbook"];
            return;
        }
        var extension = Path.GetExtension(input);
        var file = await StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
        {
            Title = Workspace.Text["OptimizeSaveAs"],
            SuggestedFileName = ExcelBatchPaths.OutputFileName(input, Workspace.Settings.AppendOptimizationSuffix),
            DefaultExtension = extension.TrimStart('.'),
            ShowOverwritePrompt = true,
            FileTypeChoices = new[]
            {
                new FilePickerFileType(Workspace.Text["OptimizeSaveAs"]) { Patterns = new[] { "*" + extension } }
            }
        });
        if (closed || file is null) return;
        var output = file.TryGetLocalPath();
        if (output is null)
        {
            Workspace.Message = Workspace.Text["LocalOnly"];
            return;
        }
        await ExcelToolActions.OptimizeExcelWorkbookAsync(input, output);
    }
}
