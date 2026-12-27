using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml;

namespace RelaxExcel.Excel.Toolbox;

public static class SheetNames
{
    public const int Limit = 1000;
    private static readonly Regex Placeholder = new(@"\{(n|start|end|index)(?::(0{1,10}))?\}", RegexOptions.CultureInvariant);

    public static string[] Hierarchy(string pattern, int a, int b, int c)
    {
        if (a is < 1 or > Limit || b is < 1 or > Limit || c is < 1 or > Limit || a * b * c > Limit)
            throw new ArgumentException($"Expected 1–{Limit} worksheets.");
        return Validate(from i in Enumerable.Range(1, a)
                        from j in Enumerable.Range(1, b)
                        from k in Enumerable.Range(1, c)
                        select pattern.Replace("{a}", i.ToString()).Replace("{b}", j.ToString()).Replace("{c}", k.ToString()));
    }

    public static string[] Dates(string pattern, DateOnly start, DateOnly end)
    {
        int count = end.DayNumber - start.DayNumber + 1;
        if (count is < 1 or > Limit) throw new ArgumentException($"Expected 1–{Limit} worksheets.");
        return Validate(Enumerable.Range(0, count).Select(i =>
            pattern.Replace("{date:yyyy-MM-dd}", start.AddDays(i).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture))));
    }

    public static string[] Sequence(string pattern, int start, int end, int step = 1, int group = 1)
    {
        if (start < 0 || end < start || step < 1 || group < 1)
            throw new ArgumentException("Invalid sequence.");
        if (pattern.Length > 128 || Placeholder.Replace(pattern, "").IndexOfAny(['{', '}']) >= 0)
            throw new ArgumentException("Invalid pattern.");
        var names = new List<string>();
        long count = (end - (long)start) / step + 1;
        if ((count - 1) / group >= Limit) throw new ArgumentException($"Maximum {Limit} worksheets.");
        for (long offset = 0; offset < count; offset += group)
        {
            var first = start + offset * step;
            var last = start + (Math.Min(count, offset + group) - 1) * step;
            names.Add(Placeholder.Replace(pattern, match =>
            {
                var value = match.Groups[1].Value switch
                {
                    "index" => names.Count + 1,
                    "end" => last,
                    _ => first
                };
                return value.ToString(match.Groups[2].Value, CultureInfo.InvariantCulture);
            }));
        }
        return Validate(names);
    }

    public static string[] Validate(IEnumerable<string> names)
    {
        var result = names.Take(Limit + 1).ToArray();
        if (result.Length is 0 or > Limit) throw new ArgumentException($"Expected 1–{Limit} worksheets.");
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string name in result)
        {
            if (string.IsNullOrWhiteSpace(name) || name.Length > 31 || name.IndexOfAny([':', '\\', '/', '?', '*', '[', ']']) >= 0 ||
                name.StartsWith('\'') || name.EndsWith('\'') || name.Any(char.IsControl) ||
                name.Equals("History", StringComparison.OrdinalIgnoreCase) || !used.Add(name))
                throw new ArgumentException($"Invalid or duplicate worksheet: {name}");
            XmlConvert.VerifyXmlChars(name);
        }
        return result;
    }
}
