using System.Globalization;
using System.Text.Json.Serialization;
using Avalonia.Media;
using RelaxExcel.Excel;
using RelaxExcel.Excel.Toolbox;

namespace RelaxExcel.App.ViewModels;

public sealed class ColumnColorRule : ObservableModel
{
    private string columns = "", hex = "#FFF2CC";
    public string Columns { get => columns; set => Set(ref columns, value ?? ""); }
    public string Hex
    {
        get => hex;
        set { if (Set(ref hex, value ?? "")) Notify(nameof(Swatch)); }
    }

    [JsonIgnore]
    public IBrush Swatch
    {
        get
        {
            string code = Hex.Trim();
            if (!code.StartsWith('#')) code = "#" + code;
            return code.Length == 7 && Color.TryParse(code, out var color)
                ? new SolidColorBrush(color) : Brushes.Transparent;
        }
    }
}

public sealed partial class SettingsViewModel
{
    private string generatorRowHeight = "", generatorColumnWidth = "";
    private int generatorGridlines;
    private ColumnColorRule[] generatorFills = [];

    public string GeneratorRowHeight { get => generatorRowHeight; set => Set(ref generatorRowHeight, value ?? ""); }
    public string GeneratorColumnWidth { get => generatorColumnWidth; set => Set(ref generatorColumnWidth, value ?? ""); }
    public int GeneratorGridlines
    {
        get => generatorGridlines;
        set { if (value is >= 0 and <= 2) Set(ref generatorGridlines, value); }
    }

    public ColumnColorRule[] GeneratorFills
    {
        get => generatorFills;
        set
        {
            foreach (var rule in generatorFills) rule.PropertyChanged -= RuleChanged;
            generatorFills = value?.OfType<ColumnColorRule>().ToArray() ?? [];
            foreach (var rule in generatorFills) rule.PropertyChanged += RuleChanged;
            Notify();
        }
    }

    private void RuleChanged(object? sender, System.ComponentModel.PropertyChangedEventArgs e)
    {
        if (e.PropertyName != nameof(ColumnColorRule.Swatch)) Notify(nameof(GeneratorFills));
    }

    public WorksheetLayout CreateLayout(UiText text)
    {
        double? Dimension(string input, double max)
        {
            if (string.IsNullOrWhiteSpace(input)) return null;
            if (!double.TryParse(input, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) ||
                !double.IsFinite(value) || value <= 0)
                throw new ArgumentException(text["NumberError"]);
            if (value <= max) return value;
            throw new ArgumentException(text["ExcelRangeError"]);
        }
        try
        {
            return new WorksheetLayout(Dimension(GeneratorRowHeight, 409), Dimension(GeneratorColumnWidth, 255),
                GeneratorGridlines switch { 1 => true, 2 => false, _ => null },
                GeneratorFills.Select(rule => (rule.Columns, rule.Hex)));
        }
        catch (FormatException error)
        {
            throw new ArgumentException(text["BoxFillError"] + "  " + error.Message, error);
        }
    }
}
