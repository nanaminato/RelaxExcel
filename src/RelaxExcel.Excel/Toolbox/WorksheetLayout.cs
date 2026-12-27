using System.Globalization;
using RelaxExcel.Excel.Packaging;

namespace RelaxExcel.Excel.Toolbox;

/// <summary>Null dimensions and visibility leave the Excel or template defaults intact.</summary>
public sealed class WorksheetLayout
{
    public const int MaxColumn = 16384;
    public double? RowHeight { get; }
    public double? ColumnWidth { get; }
    public bool? ShowGridlines { get; }
    public IReadOnlyList<ColumnFill> Fills { get; }

    public WorksheetLayout(double? rowHeight = null, double? columnWidth = null, bool? showGridlines = null,
        IEnumerable<(string Columns, string Color)>? rules = null)
    {
        if (rowHeight is { } height && !(height > 0 && height <= 409))
            throw new ArgumentOutOfRangeException(nameof(rowHeight));
        if (columnWidth is { } width && !(width > 0 && width <= 255))
            throw new ArgumentOutOfRangeException(nameof(columnWidth));
        RowHeight = rowHeight;
        ColumnWidth = columnWidth;
        ShowGridlines = showGridlines;
        var fills = new List<ColumnFill>();
        foreach (var (columns, color) in rules ?? [])
        {
            var hex = color.Trim();
            if (hex.StartsWith('#')) hex = hex[1..];
            if (hex.Length != 6 || !int.TryParse(hex, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out int rgb))
                throw new FormatException(color);
            foreach (string part in columns.Split([',', '，'], StringSplitOptions.TrimEntries))
            {
                string[] ends = part.Split([':', '-', '：'], StringSplitOptions.TrimEntries);
                int first = Column(ends[0]), last = Column(ends[^1]);
                if (ends.Length > 2 || first > last) throw new FormatException(part);
                fills.Add(new(first, last, rgb));
            }
        }
        fills.Sort((a, b) => a.First.CompareTo(b.First));
        for (int i = 1; i < fills.Count; i++)
            if (fills[i].First <= fills[i - 1].Last) throw new FormatException(fills[i].Address);
        Fills = fills.AsReadOnly();
    }

    private static int Column(string input)
    {
        if (!int.TryParse(input, NumberStyles.None, CultureInfo.InvariantCulture, out int column))
        {
            if (input.Length is < 1 or > 3 || !input.All(char.IsAsciiLetter)) throw new FormatException(input);
            foreach (char c in input) column = column * 26 + char.ToUpperInvariant(c) - 'A' + 1;
        }
        return column is >= 1 and <= MaxColumn ? column : throw new FormatException(input);
    }
}

public sealed record ColumnFill(int First, int Last, int Rgb)
{
    public string Address => $"{OoxmlXml.CellReference(1, First)[..^1]}:{OoxmlXml.CellReference(1, Last)[..^1]}";
}
