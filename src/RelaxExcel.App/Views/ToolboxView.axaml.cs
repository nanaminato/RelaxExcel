using System.Globalization;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Platform.Storage;
using RelaxExcel.App.ViewModels;
using RelaxExcel.Excel.Analysis;
using RelaxExcel.Excel.Toolbox;

namespace RelaxExcel.App.Views;

public partial class ToolboxView : UserControl
{
    private WorkspaceViewModel Model => (WorkspaceViewModel)DataContext!;
    private UiText Text => Model.Text;
    private ExcelSession excel = null!;
    private WorkspaceActions actions = null!;
    private Button current = null!;
    private PictureSheet[] pictures = [];
    private bool FromTemplate => current == Generator && TemplateOption.IsChecked == true;

    public ToolboxView() => this.OnFirstShow(InitializePage);

    private void InitializePage()
    {
        InitializeComponent();
        current = Generator;
        DateStart.Text = DateTime.Today.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        DateEnd.Text = DateTime.Today.AddDays(9).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        foreach (var box in new[] { Pattern, InputStart, InputEnd, InputStep, InputGroupSize, ListInput,
                     InputA, InputB, InputC, DateStart, DateEnd })
            box.TextChanged += (_, _) => Preview();
        Manual.IsCheckedChanged += (_, _) => Preview();
        TemplateOption.IsCheckedChanged += (_, _) => ShowMode();
        DataContextChanged += (_, _) => BindWorkspace();
        BindWorkspace();

        void BindWorkspace()
        {
            if (DataContext is not WorkspaceViewModel model) return;
            model.Settings.PropertyChanged += (_, e) =>
            {
                if (e.PropertyName?.StartsWith("Generator", StringComparison.Ordinal) == true) ValidateLayout();
            };
            model.Text.PropertyChanged += (_, e) =>
            {
                if (e.PropertyName != nameof(UiText.CurrentCulture)) return;
                Preview();
                ShowPictures();
                Result.Text = "";
            };
            ShowMode();
            Preview();
        }
    }

    internal void Connect(ExcelSession session, WorkspaceActions workspaceActions)
    {
        excel = session;
        actions = workspaceActions;
    }

    private void ChangeMode(object? sender, RoutedEventArgs e)
    {
        if (Equals(sender, current)) return;
        current = (Button)sender!;
        ShowMode();
        Body.ScrollToHome();
        Inputs.ScrollToHome();
        PreviewScroll.ScrollToHome();
    }

    private void ShowMode()
    {
        foreach (Button button in Modes.Children) button.Classes.Set("active", button == current);
        // Give the larger pane to the form, whether it precedes or follows the source.
        Panes.ColumnDefinitions[0].Width = new(current == Generator ? 3 : 2, GridUnitType.Star);
        Panes.ColumnDefinitions[1].Width = new(current == Generator ? 2 : 3, GridUnitType.Star);
        Naming.IsVisible = LayoutPanel.IsVisible = CreateButton.IsVisible = current == Generator;
        SelectPanel.IsVisible = current == Selector;
        ExtractPanel.IsVisible = current == Extractor;
        TemplateOption.IsVisible = current == Generator;
        LivePanel.IsVisible = current == Selector || FromTemplate;
        TemplateHint.IsVisible = FromTemplate;
        Result.Text = "";
    }

    private void Preset(object? sender, RoutedEventArgs e)
    {
        Manual.IsChecked = false;
        Pattern.Text = (string)((Button)sender!).Tag!;
        InputGroupSize.Text = Pattern.Text.Contains("{end}") ? "2" : "1";
        Preview();
    }

    private int Number(TextBox box, int min = 0, int max = int.MaxValue)
    {
        if (int.TryParse(box.Text, out var value) && value >= min && value <= max) return value;
        var field = box.Name!["Input".Length..];
        var label = field.Length == 1 ? field.ToLowerInvariant() : Text["Box" + field];
        throw new ArgumentException($"{label}  ({min}–{max})");
    }

    private string[] Names()
    {
        if (Manual.IsChecked == true)
            return SheetNames.Validate((ListInput.Text ?? "").Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries));
        string pattern = Pattern.Text ?? "";
        if (pattern.Contains("{date:yyyy-MM-dd}"))
            return SheetNames.Dates(pattern, DateOnly.ParseExact(DateStart.Text ?? "", "yyyy-MM-dd", CultureInfo.InvariantCulture),
                DateOnly.ParseExact(DateEnd.Text ?? "", "yyyy-MM-dd", CultureInfo.InvariantCulture));
        if (pattern.Contains("{a}"))
            return SheetNames.Hierarchy(pattern, Number(InputA, 1, 1000), Number(InputB, 1, 1000), Number(InputC, 1, 1000));
        return SheetNames.Sequence(pattern, Number(InputStart), Number(InputEnd), Number(InputStep, 1), Number(InputGroupSize, 1));
    }

    private void Preview()
    {
        if (DataContext is not WorkspaceViewModel) return;
        foreach (Button preset in Presets.Children)
            preset.Classes.Set("active", Manual.IsChecked != true && Pattern.Text == (string?)preset.Tag);
        Dates.IsVisible = Pattern.Text?.Contains("{date:yyyy-MM-dd}") == true;
        Levels.IsVisible = !Dates.IsVisible && Pattern.Text?.Contains("{a}") == true;
        Sequence.IsVisible = !Dates.IsVisible && !Levels.IsVisible;
        try
        {
            var names = Names();
            PreviewTitle.Text = string.Format(Text["BoxPreview"], names.Length);
            NamesPreview.Text = string.Join("\n", names);
            if (previewRows != names.Length)
            {
                RowNumbers.Text = string.Join("\n", Enumerable.Range(1, names.Length));
                previewRows = names.Length;
            }
            validNames = true;
        }
        catch (Exception error)
        {
            PreviewTitle.Text = Text["BoxInvalid"];
            NamesPreview.Text = error.Message;
            validNames = false;
        }
        NumberGutter.IsVisible = validNames;
        PreviewPanel.Classes.Set("invalid", !validNames);
        if (!validNames) PreviewScroll.ScrollToHome();
        ValidateLayout();
    }

    private int previewRows;
    private bool validNames;
    private void ValidateLayout()
    {
        if (DataContext is not WorkspaceViewModel model) return;
        try
        {
            model.Settings.CreateLayout(Text);
            LayoutError.IsVisible = false;
        }
        catch (ArgumentException error)
        {
            LayoutError.Text = error.Message;
            LayoutError.IsVisible = true;
        }
        CreateButton.IsEnabled = validNames && !LayoutError.IsVisible;
    }

    private void AddRule(object? sender, RoutedEventArgs e) =>
        Model.Settings.GeneratorFills = [.. Model.Settings.GeneratorFills, new ColumnColorRule()];

    private void RemoveRule(object? sender, RoutedEventArgs e)
    {
        if (sender is Button { DataContext: ColumnColorRule rule })
            Model.Settings.GeneratorFills = Model.Settings.GeneratorFills.Where(item => item != rule).ToArray();
    }

    private void PickColor(object? sender, RoutedEventArgs e)
    {
        if (sender is Button { DataContext: ColumnColorRule rule, Tag: string color }) rule.Hex = color;
    }

    private static IEnumerable<string> CheckedTags(Panel panel) => panel.Children.OfType<CheckBox>()
        .Where(box => box.IsChecked == true).Select(box => (string)box.Tag!);

    private async Task Run(Func<OperationCoordinator.Lease, Task<string>> work)
    {
        if (Model.IsBusy || Model.Closing) return;
        var model = Model;
        using var operation = model.Operations.Begin(OperationKind.Toolbox);
        model.Message = Text["BoxWorking"];
        Result.Text = "";
        string message;
        try
        {
            message = await work(operation);
            model.Progress = 1;
        }
        catch (OperationCanceledException) { message = model.Text["BatchCancelled"]; }
        catch (ExcelLowIntegrityException) { message = model.Text["ExcelLowIntegrity"]; }
        catch (Exception error) { message = model.Text["BoxFailed"] + error.Message; }
        if (!model.Closing) Result.Text = model.Message = message;
    }

    private IStorageProvider Picker => TopLevel.GetTopLevel(this)!.StorageProvider;
    private (OpenWorkbook Book, string Sheet) LiveTarget() =>
        Books.SelectedItem is OpenWorkbook book && Sheets.SelectedItem is string sheet
            ? (book, sheet) : throw new ArgumentException(Text["BoxLive"]);

    private async void Generate(object? sender, RoutedEventArgs e) => await Run(async operation =>
    {
        var names = Names();
        var layout = Model.Settings.CreateLayout(Text);
        var token = operation.Token;
        if (FromTemplate)
        {
            var (book, sheet) = LiveTarget();
            await excel.Run(() => ExcelSelector.CopyTemplate(book, sheet, names, layout, token), token);
            return Text["BoxTemplateDone"];
        }
        var file = await Picker.SaveFilePickerAsync(new FilePickerSaveOptions
        {
            Title = Text["BoxCreate"], SuggestedFileName = "Workbook.xlsx",
            DefaultExtension = "xlsx", ShowOverwritePrompt = true,
            FileTypeChoices = [new FilePickerFileType("Excel") { Patterns = ["*.xlsx"] }]
        });
        if (file == null) return Text["BatchCancelled"];
        var path = file.TryGetLocalPath() ?? throw new IOException(Text["LocalOnly"]);
        await WriteAsync(path, names, layout, operation, overwrite: true);
        return Text["OutputFile"] + " · " + path;
    });

    internal Task WriteAsync(string path, string[] names, WorksheetLayout layout, OperationCoordinator.Lease operation, bool overwrite = false)
    {
        var progress = operation.Progress<double>(value => Model.Progress = value);
        return Task.Run(() => WorkbookGenerator.Create(path, names, layout, overwrite, progress, operation.Token));
    }

    private async void Refresh(object? sender, RoutedEventArgs e) => await Run(async operation =>
    {
        Books.ItemsSource = null;
        OpenWorkbook[] books = [];
        await excel.Run(() => books = ExcelSelector.Discover(operation.Token), operation.Token);
        Books.ItemsSource = books;
        Books.SelectedIndex = books.Length > 0 ? 0 : -1;
        return books.Length == 0 ? Text["BoxNoExcel"] : $"{Text["BoxBook"]} · {books.Length}";
    });

    private void BookChanged(object? sender, SelectionChangedEventArgs e)
    {
        Sheets.ItemsSource = (Books.SelectedItem as OpenWorkbook)?.Sheets;
        Sheets.SelectedIndex = Sheets.ItemCount == 0 ? -1 : 0;
    }

    private async void SelectMatches(object? sender, RoutedEventArgs e) => await Run(async operation =>
    {
        var (book, sheet) = LiveTarget();
        bool shapes = ObjectMode.IsChecked == true;
        var kinds = CheckedTags(shapes ? Objects : CellsPanel).Aggregate((SelectionKind)0,
            (flags, tag) => flags | Enum.Parse<SelectionKind>(tag));
        if (kinds == 0) return Text["BoxPickTypes"];
        var filter = new SelectionFilter(kinds, Address.Text?.Trim() ?? "", shapes ? InputName.Text ?? "" : "",
            shapes ? Number(InputMinWidth) : 0, shapes ? Number(InputMinHeight) : 0);
        bool select = Equals(sender, SelectButton);
        long count = 0;
        await excel.Run(() => count = ExcelSelector.Match(book, sheet, filter, select, operation.Token), operation.Token);
        return string.Format(Text[select ? "BoxSelected" : "BoxMatched"], count);
    });

    private async void Inspect(object? sender, RoutedEventArgs e) => await Run(async operation =>
    {
        var files = await Picker.OpenFilePickerAsync(new FilePickerOpenOptions
        {
            Title = Text["BoxSource"], AllowMultiple = false,
            FileTypeFilter = [new FilePickerFileType("Excel") { Patterns = ["*.xlsx", "*.xlsm"] }]
        });
        if (files.Count == 0) return Text["BatchCancelled"];
        var path = files[0].TryGetLocalPath() ?? throw new IOException(Text["LocalOnly"]);
        if (!ExcelStyleAnalyzer.IsSupported(path)) return Text["ExcelNoWorkbook"];
        var found = await Task.Run(() => PictureExtractor.Inspect(path, operation.Token));
        Source.Text = path;
        pictures = found;
        PictureSheets.SelectedIndex = -1;
        ShowPictures();
        return string.Format(Text["BoxFound"], pictures.Sum(s => s.Count), pictures.Sum(s => s.Skipped));
    });

    private void ShowPictures()
    {
        int index = PictureSheets.SelectedIndex;
        PictureSheets.ItemsSource = pictures.Select(s => $"{s.Name}  ·  {s.Count}")
            .Prepend($"{Text["BoxAll"]}  ·  {pictures.Sum(s => s.Count)}").ToArray();
        PictureSheets.SelectedIndex = Math.Max(index, 0);
        ExtractButton.IsEnabled = pictures.Any(s => s.Count > 0);
    }

    private async void Extract(object? sender, RoutedEventArgs e)
    {
        string[] import = [];
        await Run(async operation =>
        {
            var folders = await Picker.OpenFolderPickerAsync(new FolderPickerOpenOptions { Title = Text["BatchOutputFolder"] });
            if (folders.Count == 0) return Text["BatchCancelled"];
            var folder = folders[0].TryGetLocalPath() ?? throw new IOException(Text["LocalOnly"]);
            var selected = PictureSheets.SelectedIndex;
            string? sheet = selected > 0 ? pictures[selected - 1].Name : null;
            var path = Source.Text!;
            var progress = operation.Progress<double>(value => Model.Progress = value);
            var result = await Task.Run(() => PictureExtractor.ExtractAsync(path, folder, sheet, progress, operation.Token));
            if (ImportExtracted.IsChecked == true)
                import = result.Files.Where(f => Path.GetExtension(f) is ".png" or ".jpg" or ".jpeg" or ".bmp").ToArray();
            return string.Format(Text["BoxFound"], result.Files.Length, result.Skipped) + "  " + result.Directory;
        });
        if (import.Length > 0 && !Model.Closing)
        {
            Model.ShowHome();
            await actions.ImportPathsAsync(import);
        }
    }
}
