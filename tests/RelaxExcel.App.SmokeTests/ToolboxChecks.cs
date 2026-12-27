using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Threading;
using Avalonia.VisualTree;
using RelaxExcel.App.Views;
using RelaxExcel.Application.Operations;
using RelaxExcel.Excel;
using RelaxExcel.Excel.Toolbox;
using RelaxExcel.Infrastructure.Windows.ExcelInterop;
using static RelaxExcel.Infrastructure.Windows.ExcelInterop.ComObject;

namespace RelaxExcel.App.SmokeTests;

internal static class ToolboxChecks
{
    private static void Check(bool ok, string why)
    {
        if (!ok) throw new Exception(why);
    }

    internal static void Run(MainWindow window, Action<Button> click, Action<string> capture, Action<Task> complete, bool live)
    {
        click(window.FindControl<Button>("ToolboxButton")!);
        var page = window.FindControl<ToolboxView>("ToolboxPage")!;
        T Get<T>(string name) where T : Control => page.FindControl<T>(name)!;
        var body = Get<ScrollViewer>("Body");
        var inputs = Get<ScrollViewer>("Inputs");
        void CheckPanes(string panel, bool stacked)
        {
            Dispatcher.UIThread.RunJobs();
            var other = Get<Border>(panel);
            var left = inputs.Bounds;
            var right = other.Bounds;
            Check(other.IsEffectivelyVisible && left.Width > 0 && right.Height > 0, $"Missing {panel}");
            Check(body.Extent.Width <= body.Viewport.Width + 1 && right.Right >= body.Viewport.Width - 20,
                $"{panel} failed to use the available width at {window.ClientSize}");
            Check(stacked
                ? right.Top >= left.Bottom && right.Left == left.Left && right.Width == left.Width
                : right.Left >= left.Right && right.Top == left.Top,
                $"{panel} layout at {window.ClientSize}: {left} / {right}");
        }
        Check(page.IsEffectivelyVisible, "Toolbox not visible");
        var motion = window.Classes.Contains("motion");
        window.Classes.Set("motion", true);
        click(Get<Button>("Selector"));
        click(Get<Button>("Extractor"));
        click(Get<Button>("Generator"));
        AvaloniaHeadlessPlatform.ForceRenderTimerTick(1);
        Dispatcher.UIThread.RunJobs();
        var naming = Get<Border>("Naming");
        Check(naming.IsAnimating(Avalonia.Visual.OpacityProperty), "No pane entrance animation");
        Check(Get<WrapPanel>("Modes").Children.OfType<Button>().Single(b => b.Classes.Contains("active")).Name == "Generator",
            "Rapid switching left the wrong tool active");
        window.Classes.Set("motion", false);
        click(Get<Button>("Selector"));
        click(Get<Button>("Generator"));
        Check(!naming.IsAnimating(Avalonia.Visual.OpacityProperty) && naming.Opacity == 1, "Reduced motion left a faded panel");
        window.Classes.Set("motion", motion);
        void Preset(string pattern) => click(page.GetVisualDescendants().OfType<Button>().Single(b => (string?)b.Tag == pattern));
        var preview = Get<SelectableTextBlock>("NamesPreview");
        Preset("{a}-{b}-{c}");
        Check(preview.Text!.Split('\n').Length == 30, "Hierarchical preview");
        Preset("{date:yyyy-MM-dd}");
        Check(preview.Text!.Split('\n').Length == 10, "Date preview");
        Preset("1-1-{start}~1-1-{end}");
        var names = preview.Text!.Split('\n');
        Check(names.Length == 5 && names.Last() == "1-1-9~1-1-10", preview.Text);
        Check(Get<TextBlock>("RowNumbers").Text == "1\n2\n3\n4\n5" &&
            Get<WrapPanel>("Presets").Children.OfType<Button>().Single(b => b.Classes.Contains("active")).Tag as string == "1-1-{start}~1-1-{end}",
            "Preview numbering or preset highlight is stale");
        capture("toolbox-generator.png");
        window.Width = 2560; window.Height = 1392;
        window.Workspace.ThemeIndex = 1;
        Preset("No.{n}");
        CheckPanes("PreviewPanel", false);
        capture("toolbox-wide.png");
        Get<TextBox>("InputEnd").Text = "1000";
        window.Width = 960; window.Height = 600;
        CheckPanes("PreviewPanel", false);
        var list = Get<ScrollViewer>("PreviewScroll");
        Check(list.Viewport.Height > 0 && list.Extent.Height > list.Viewport.Height &&
            inputs.Extent.Height > inputs.Viewport.Height, "Short window must scroll input and preview independently");
        var result = Get<SelectableTextBlock>("Result");
        result.Text = string.Join("\n", names.Concat(names));
        Dispatcher.UIThread.RunJobs();
        var resultScroll = result.FindAncestorOfType<ScrollViewer>()!;
        Check(resultScroll.Viewport.Height > 0 && resultScroll.Extent.Height > resultScroll.Viewport.Height &&
            inputs.Viewport.Height > 0, "Long result should scroll without displacing the form");
        result.Text = "";
        window.Width = 959;
        CheckPanes("PreviewPanel", true);
        Check(list.Viewport.Height > 0 && list.Extent.Height > list.Viewport.Height &&
            body.Extent.Height > body.Viewport.Height, "Narrow preview should not expand to 1000 rows");
        Get<TextBox>("InputEnd").Text = "10";
        Preset("1-1-{start}~1-1-{end}");
        window.Width = 1280; window.Height = 850;
        window.Workspace.ThemeIndex = 0;
        Get<TextBox>("InputStep").Text = "0";
        Dispatcher.UIThread.RunJobs();
        Check(!Get<Button>("CreateButton").IsEnabled, "Invalid sequence allowed");
        Check(Get<Border>("PreviewPanel").Classes.Contains("invalid") && !Get<Border>("NumberGutter").IsVisible,
            "Validation message displayed as a sheet");
        Get<TextBox>("InputStep").Text = "1";
        Dispatcher.UIThread.RunJobs();
        Check(!Get<Border>("PreviewPanel").Classes.Contains("invalid") && Get<Border>("NumberGutter").IsVisible,
            "Preview did not recover after correcting the sequence");
        Check(Get<WrapPanel>("Modes").Children.Count == 3, "Unexpected toolbox entry");
        var settings = window.Workspace.Settings;
        Check(settings.CreateLayout(window.Workspace.Text) is { RowHeight: null, ColumnWidth: null, ShowGridlines: null }, "Initial layout");
        Get<TextBox>("GeneratorHeight").Text = "22.5";
        Get<TextBox>("GeneratorWidth").Text = "12";
        Get<ComboBox>("GeneratorGridlines").SelectedIndex = 2;
        Get<Expander>("ColorOptions").IsExpanded = true;
        click(Get<Button>("AddFill"));
        Check(!Get<Button>("CreateButton").IsEnabled, "Empty rule accepted");
        var fields = Get<ItemsControl>("ColorRules").GetVisualDescendants().OfType<TextBox>().ToArray();
        fields[0].Text = "B, 5:6";
        click(page.GetVisualDescendants().OfType<Button>().Single(b => b.Tag as string == "#BDD7EE"));
        click(Get<Button>("AddFill"));
        settings.GeneratorFills[1].Columns = "2";
        Check(!Get<Button>("CreateButton").IsEnabled, "Overlap accepted");
        settings.GeneratorFills[1].Columns = "AA";
        settings.GeneratorFills[1].Hex = "#FACB82";
        Dispatcher.UIThread.RunJobs();
        Check(Get<Button>("CreateButton").IsEnabled, "Valid settings rejected");
        var layout = settings.CreateLayout(window.Workspace.Text);
        Check(layout.RowHeight == 22.5 && layout.ColumnWidth == 12 && layout.ShowGridlines == false &&
              layout.Fills.Count == 3 && layout.Fills[0].Rgb == 0xBDD7EE, "Layout inputs");
        var store = new RelaxExcel.App.ViewModels.SettingsStore(Path.GetFullPath($"artifacts/generator-{Guid.NewGuid():N}.json"));
        store.Save(new(settings, window.Workspace.Capture, 0, 0));
        var restored = store.Load()!.Settings.CreateLayout(window.Workspace.Text);
        Check(restored.ShowGridlines == false && restored.RowHeight == 22.5 && restored.ColumnWidth == 12 &&
            restored.Fills.SequenceEqual(layout.Fills), "Layout persistence");
        var file = Path.GetFullPath($"artifacts/toolbox-{Guid.NewGuid():N}.xlsx");
        using (var task = window.Workspace.Operations.Begin(OperationKind.Toolbox))
            complete(page.WriteAsync(file, names, layout, task));
        Check(PictureExtractor.Inspect(file).All(s => s.Count == 0), "Unexpected generated content");
        inputs.ScrollToEnd();
        capture("toolbox-layout.png");
        click(Get<Button>("Selector"));
        CheckPanes("SelectPanel", false);
        Check(Get<WrapPanel>("Objects").IsEffectivelyVisible, "Missing object filters");
        Get<RadioButton>("CellMode").IsChecked = true;
        Dispatcher.UIThread.RunJobs();
        Check(Get<WrapPanel>("CellsPanel").IsEffectivelyVisible && !Get<WrapPanel>("Objects").IsEffectivelyVisible, "Cell mode");
        capture("toolbox-selector.png");
        click(Get<Button>("Extractor"));
        CheckPanes("ExtractOptions", false);
        Check(Get<Border>("ExtractPanel").IsEffectivelyVisible, "Extractor");
        capture("toolbox-extractor.png");
        window.Width = 640; window.Height = 480;
        window.Workspace.Text.CurrentCulture = "en-US";
        CheckPanes("ExtractOptions", true);
        capture("toolbox-narrow-extractor.png");
        click(Get<Button>("Selector"));
        CheckPanes("SelectPanel", true);
        Check(Get<RadioButton>("CellMode").IsChecked == true, "Resize lost cell mode");
        Get<RadioButton>("ObjectMode").IsChecked = true;
        Dispatcher.UIThread.RunJobs();
        body.ScrollToEnd();
        capture("toolbox-narrow-selector.png");
        click(Get<Button>("Generator"));
        CheckPanes("PreviewPanel", true);
        Check(preview.Text == string.Join("\n", names) && Get<Expander>("ColorOptions").IsExpanded,
            "Resize reset generator state");
        capture("toolbox-narrow.png");
        body.ScrollToEnd();
        capture("toolbox-narrow-layout.png");
        window.Width = 960; window.Height = 680;
        CheckPanes("PreviewPanel", false);
        inputs.ScrollToEnd();
        capture("toolbox-compact-layout.png");
        click(Get<ItemsControl>("ColorRules").GetVisualDescendants().OfType<Button>().First(b => b.Content as string == "×"));
        Check(settings.GeneratorFills.Length == 1 && settings.GeneratorFills[0].Columns == "AA", "Rule removal");
        Check(Get<TextBlock>("PreviewTitle").Text!.StartsWith("Preview"), "Language switch");
        window.Workspace.GoBack();
        Check(window.Workspace.HomeOpen, "Toolbox back");
        Console.WriteLine("PASS: toolbox responsive layout, navigation, presets, preview, validation, formatting, modes and language. " + file);
        if (!live) return;
        using var session = new ExcelSession();
        var saved = Path.ChangeExtension(file, ".excel.xlsx");
        complete(session.Run(() => Live(file, names, saved)));
        var extract = PictureExtractor.ExtractAsync(saved, Path.GetDirectoryName(file)!);
        complete(extract);
        var originals = extract.GetAwaiter().GetResult();
        Check(originals.Files.Length == 10 && originals.Skipped == 0, "Excel round-trip picture count");
        complete(window.Actions.ImportPathsAsync(originals.Files));
        Check(window.Workspace.Images.Count == 10, "Extracted PNG import");
        Console.WriteLine("PASS: all ten images from the Excel-saved copy imported into the workspace.");
    }

    private static void CheckLayout(object excel, object target, double height, double width, bool gridlines, int color)
    {
        dynamic sheet = target;
        sheet.Activate();
        object window = ((dynamic)excel).ActiveWindow;
        try
        {
            Check((bool)((dynamic)window).DisplayGridlines == gridlines, "Gridlines");
            foreach (string address in new[] { "A1", "B1", "B1048576", "F18", "AA2", "XFD22" })
            {
                object range = sheet.Range[address];
                object interior = ((dynamic)range).Interior;
                try
                {
                    double actualWidth = ((dynamic)range).ColumnWidth;
                    double actualHeight = ((dynamic)range).RowHeight;
                    Check(Math.Abs(actualWidth - width) < .15 && Math.Abs(actualHeight - height) < .4,
                        $"{address} got width {actualWidth} height {actualHeight}");
                    int expected = address switch
                    {
                        "B1" or "B1048576" => color, "F18" => 0xEED7BD, "AA2" => 0x82CBFA, _ => 0xffffff
                    };
                    int actual = (int)((dynamic)interior).Color;
                    Check(actual == expected, $"{address} fill {actual:X6}, expected {expected:X6}");
                }
                finally { Release(interior); Release(range); }
            }
        }
        finally { Release(window); }
    }

    private static void Live(string file, string[] names, string saved)
    {
        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application")!)!;
        object? books = null, book = null, sheets = null, sheet = null, shape = null, shapes = null, cell = null;
        try
        {
            app.DisplayAlerts = false;
            books = app.Workbooks;
            string fillOnly = Path.ChangeExtension(file, ".fill.xlsx");
            WorkbookGenerator.Create(fillOnly, ["Fill"], new WorksheetLayout(rules: [("B", "#123456")]));
            object defaults = ((dynamic)books).Open(fillOnly, 0, true);
            try
            {
                object first = ((dynamic)defaults).ActiveSheet;
                object a = ((dynamic)first).Range["A1"];
                object b = ((dynamic)first).Range["B1"];
                object fill = ((dynamic)b).Interior;
                try
                {
                    Check((double)((dynamic)a).ColumnWidth == (double)((dynamic)b).ColumnWidth &&
                        (int)((dynamic)fill).Color == 0x563412, "Fill changed default column width");
                }
                finally { Release(fill); Release(a); Release(b); Release(first); }
            }
            finally { ((dynamic)defaults).Close(false); Release(defaults); }
            book = ((dynamic)books).Open(file, 0, true);
            app.Visible = true;
            sheets = ((dynamic)book).Worksheets;
            sheet = ((dynamic)sheets)[1];
            shapes = ((dynamic)sheet).Shapes;
            Check((int)((dynamic)sheets).Count == 5 && (int)((dynamic)shapes).Count == 0, "Excel workbook or image count");
            var image = Path.GetFullPath("artifacts/toolbox-generator.png");
            for (int i = 1; i <= 5; i++)
            {
                object current = ((dynamic)sheets)[i];
                object objects = ((dynamic)current).Shapes;
                try
                {
                    CheckLayout((object)app, current, 22.5, 12, false, 0xEED7BD);
                    for (int j = 0; j < 2; j++)
                        Release((object)((dynamic)objects).AddPicture(image, 0, -1, 600, 150 + j * 100, 100, 70));
                }
                finally { Release(objects); Release(current); }
            }
            ((dynamic)sheet).Activate();
            shape = ((dynamic)shapes).AddShape(1, 40, 25, 50, 60);
            ((dynamic)book).SaveCopyAs(saved);
            cell = ((dynamic)sheet).Range["A2"];
            ((dynamic)cell).Value2 = "Case {sheet} {index}/{total}";
            object values = ((dynamic)sheet).Range["B2:E2"];
            object formula = ((dynamic)sheet).Range["G2"];
            try { ((dynamic)values).Value2 = 1; ((dynamic)formula).Formula = "=1+1"; }
            finally { Release(values); Release(formula); }
            var source = ExcelSelector.Discover(default).Single(b => b.FullName.Equals(file, StringComparison.OrdinalIgnoreCase));
            Check(source.Sheets.SequenceEqual(names), "Worksheet names");
            long Match(SelectionKind kind, string address = "", bool select = true) =>
                ExcelSelector.Match(source, names[0], new(kind, address), select, default);
            Check(Match(SelectionKind.Picture | SelectionKind.AutoShape) == 3, "Shape selection");
            object selected = app.Selection;
            try { Check((int)((dynamic)selected).Count == 3, "Active Excel object selection"); }
            finally { Release(selected); }
            Check(Match(SelectionKind.Picture, "A1:B5", false) == 0, "Shape range");
            Check(Match(SelectionKind.Text | SelectionKind.Number | SelectionKind.Formula, "A2:G2") == 6, "Cell union");
            selected = app.Selection;
            try { Check((int)((dynamic)selected).Count == 6, "Active Excel cell selection"); }
            finally { Release(selected); }
            Check(Match(SelectionKind.Number, "A2", false) == 0, "Single-cell range");
            ExcelSelector.CopyTemplate(source, names[0], ["Case1", "Case2"],
                new WorksheetLayout(18, 16, true, [("B", "#112233")]), default);
            object copy = app.ActiveWorkbook;
            try
            {
                dynamic copiedSheets = ((dynamic)copy).Worksheets;
                dynamic second = copiedSheets[2];
                dynamic replaced = second.Range["A2"];
                try
                {
                    CheckLayout((object)app, (object)second, 18, 16, true, 0x332211);
                    CheckLayout((object)app, sheet, 22.5, 12, false, 0xEED7BD);
                    Check((string)replaced.Value2 == "Case Case2 2/2" && (string)((dynamic)cell).Value2 == "Case {sheet} {index}/{total}", "Template substitution");
                }
                finally { Release((object)replaced); Release((object)second); Release((object)copiedSheets); }
            }
            finally { ((dynamic)copy).Close(false); Release(copy); }
            Console.WriteLine($"PASS: Excel {app.Version} opens the file, discovers sheets, selects shapes and cells, and copies templates.");
        }
        finally
        {
            Release(cell); Release(shape); Release(shapes); Release(sheet); Release(sheets);
            if (book != null) ((dynamic)book).Close(false);
            Release(book); Release(books);
            app.Quit(); Release((object)app);
        }
    }
}
