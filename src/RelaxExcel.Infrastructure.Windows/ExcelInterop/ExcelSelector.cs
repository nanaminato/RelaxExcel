using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using RelaxExcel.Excel;
using RelaxExcel.Excel.Toolbox;
using static RelaxExcel.Infrastructure.Windows.ExcelInterop.ComObject;

namespace RelaxExcel.Infrastructure.Windows.ExcelInterop;

public sealed record OpenWorkbook(nint Window, string FullName, string[] Sheets)
{
    public override string ToString() => FullName;
}

[Flags]
public enum SelectionKind
{
    Picture = 1, TextBox = 2, Line = 4, AutoShape = 8, Chart = 16, Group = 32, Control = 64, Other = 128,
    Text = 256, Number = 512, Boolean = 1024, Error = 2048, Formula = 4096, Blank = 8192, Note = 16384
}

public sealed record SelectionFilter(SelectionKind Kinds, string Address = "", string Name = "",
    double MinWidth = 0, double MinHeight = 0);

/// <summary>Call on the Excel STA. Keep window identities, never RCWs, across UI actions.</summary>
public static class ExcelSelector
{
    private delegate bool WindowCallback(nint hwnd, nint state);
    [DllImport("user32.dll")] private static extern bool EnumWindows(WindowCallback callback, nint state);
    [DllImport("user32.dll")] private static extern bool EnumChildWindows(nint parent, WindowCallback callback, nint state);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(nint hwnd, StringBuilder name, int length);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(nint hwnd);
    [DllImport("oleacc.dll")]
    private static extern int AccessibleObjectFromWindow(nint hwnd, uint id, ref Guid iid,
        [MarshalAs(UnmanagedType.IDispatch)] out object window);

    private static string ClassName(nint hwnd)
    {
        var name = new StringBuilder(64);
        GetClassName(hwnd, name, name.Capacity);
        return name.ToString();
    }

    private static object GetBook(nint hwnd)
    {
        var dispatch = new Guid("00020400-0000-0000-C000-000000000046");
        Marshal.ThrowExceptionForHR(AccessibleObjectFromWindow(hwnd, 0xfffffff0, ref dispatch, out var window));
        object? active = null;
        try
        {
            active = ((dynamic)window).ActiveSheet;
            return ((dynamic)active).Parent;
        }
        finally { Release(active); Release(window); }
    }

    public static OpenWorkbook[] Discover(CancellationToken token)
    {
        if (ExcelProcessIntegrity.IsLow()) throw new ExcelLowIntegrityException();
        var handles = new List<nint>();
        EnumWindows((parent, _) =>
        {
            if (IsWindowVisible(parent) && ClassName(parent) == "XLMAIN")
                EnumChildWindows(parent, (child, _) =>
                {
                    if (ClassName(child) == "EXCEL7") handles.Add(child);
                    return true;
                }, 0);
            return true;
        }, 0);
        var result = new List<OpenWorkbook>();
        COMException? failure = null;
        foreach (var hwnd in handles)
        {
            token.ThrowIfCancellationRequested();
            object? book = null, sheets = null;
            try
            {
                book = GetBook(hwnd);
                sheets = ((dynamic)book).Worksheets;
                var names = new List<string>();
                int count = ((dynamic)sheets).Count;
                for (int i = 1; i <= count; i++)
                {
                    token.ThrowIfCancellationRequested();
                    object sheet = ((dynamic)sheets)[i];
                    try { if ((int)((dynamic)sheet).Visible == -1) names.Add((string)((dynamic)sheet).Name); }
                    finally { Release(sheet); }
                }
                if (names.Count > 0) result.Add(new(hwnd, ((dynamic)book).FullName, names.ToArray()));
            }
            catch (COMException error) { failure = error; }
            finally { Release(sheets); Release(book); }
        }
        if (result.Count == 0 && failure != null) throw failure;
        return result.ToArray();
    }

    private static T WithSheet<T>(OpenWorkbook source, string name, Func<object, object, T> action)
    {
        object book = GetBook(source.Window);
        object? sheets = null, sheet = null;
        try
        {
            if ((string)((dynamic)book).FullName != source.FullName)
                throw new InvalidOperationException("Workbook changed. Refresh the list.");
            sheets = ((dynamic)book).Worksheets;
            sheet = ((dynamic)sheets)[name];
            return action(book, sheet);
        }
        finally { Release(sheet); Release(sheets); Release(book); }
    }

    public static long Match(OpenWorkbook source, string name, SelectionFilter filter, bool select, CancellationToken token) =>
        WithSheet(source, name, (book, sheet) => MatchSheet(book, sheet, filter, select, token));

    internal static long MatchSheet(object book, object sheet, SelectionFilter filter, bool select, CancellationToken token)
    {
        const SelectionKind objects = (SelectionKind)255;
        bool shapes = (filter.Kinds & objects) != 0;
        if (filter.Kinds == 0 || (shapes && (filter.Kinds & ~objects) != 0))
            throw new ArgumentException("Select either shapes or cells.");
        if (filter.Address.Length != 0 && !Regex.IsMatch(filter.Address, @"^\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6}(:\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6})?$"))
            throw new ArgumentException("A1:B20");
        object? range = null;
        try
        {
            if (filter.Address.Length != 0) range = ((dynamic)sheet).Range[filter.Address];
            token.ThrowIfCancellationRequested();
            void Activate()
            {
                token.ThrowIfCancellationRequested();
                ((dynamic)book).Activate();
                ((dynamic)sheet).Select(true);
            }
            if (shapes) return MatchShapes(sheet, range, filter, select ? Activate : null, token);
            range ??= ((dynamic)sheet).UsedRange;
            return MatchCells(range, filter.Kinds, select ? Activate : null, token);
        }
        finally { Release(range); }
    }

    private static long MatchShapes(object sheet, object? range, SelectionFilter filter, Action? activate, CancellationToken token)
    {
        object shapes = ((dynamic)sheet).Shapes;
        object? selected = null;
        try
        {
            double left = 0, top = 0, right = 0, bottom = 0;
            if (range != null)
            {
                dynamic bounds = range;
                left = bounds.Left; top = bounds.Top;
                right = left + bounds.Width; bottom = top + bounds.Height;
            }
            var matches = new List<object>();
            int count = ((dynamic)shapes).Count;
            for (int i = 1; i <= count; i++)
            {
                token.ThrowIfCancellationRequested();
                dynamic shape = ((dynamic)shapes).Item(i);
                try
                {
                    var kind = (int)shape.Type switch
                    {
                        11 or 13 => SelectionKind.Picture, 17 => SelectionKind.TextBox, 9 => SelectionKind.Line,
                        1 or 2 or 5 => SelectionKind.AutoShape, 3 => SelectionKind.Chart, 6 => SelectionKind.Group,
                        7 or 8 or 10 or 12 => SelectionKind.Control, _ => SelectionKind.Other
                    };
                    if (!filter.Kinds.HasFlag(kind) || !((string)shape.Name).Contains(filter.Name, StringComparison.OrdinalIgnoreCase) ||
                        shape.Width < filter.MinWidth || shape.Height < filter.MinHeight) continue;
                    if (range != null && (shape.Left < left || shape.Left >= right || shape.Top < top || shape.Top >= bottom)) continue;
                    matches.Add(i);
                }
                finally { Release((object)shape); }
            }
            if (matches.Count > 0 && activate != null)
            {
                activate();
                selected = ((dynamic)shapes).Range(matches.ToArray());
                ((dynamic)selected).Select();
            }
            return matches.Count;
        }
        finally { Release(selected); Release(shapes); }
    }

    private static long MatchCells(object range, SelectionKind kinds, Action? activate, CancellationToken token)
    {
        dynamic area = range;
        object app = area.Application;
        object? union = null;
        try
        {
            // SpecialCells expands a single cell to the entire sheet. Intersect every result with the requested range.
            int constants = (kinds.HasFlag(SelectionKind.Text) ? 2 : 0) | (kinds.HasFlag(SelectionKind.Number) ? 1 : 0) |
                (kinds.HasFlag(SelectionKind.Boolean) ? 4 : 0) | (kinds.HasFlag(SelectionKind.Error) ? 16 : 0);
            if (constants != 0) Add(2, constants);
            if (kinds.HasFlag(SelectionKind.Formula)) Add(-4123);
            if (kinds.HasFlag(SelectionKind.Blank)) Add(4);
            if (kinds.HasFlag(SelectionKind.Note)) Add(-4144);
            if (union == null) return 0;
            if (activate != null) { activate(); ((dynamic)union).Select(); }
            return (long)((dynamic)union).CountLarge;
        }
        finally { Release(union); Release(app); }

        void Add(int kind, int? value = null)
        {
            token.ThrowIfCancellationRequested();
            object? found = null, clipped = null;
            try
            {
                try { found = value.HasValue ? area.SpecialCells(kind, value.Value) : area.SpecialCells(kind); }
                catch (COMException e) when (e.HResult == unchecked((int)0x800A03EC)) { return; } // No matching cells.
                clipped = ((dynamic)app).Intersect(range, found);
                if (clipped == null) return;
                if (union == null) { union = clipped; clipped = null; }
                else
                {
                    object next = ((dynamic)app).Union(union, clipped);
                    Release(union);
                    union = next;
                }
            }
            finally { Release(clipped); Release(found); }
        }
    }

    public static void CopyTemplate(OpenWorkbook source, string name, string[] names, WorksheetLayout layout, CancellationToken token) =>
        WithSheet(source, name, (book, template) =>
        {
            object app = ((dynamic)book).Application;
            object? books = null, created = null, sheets = null, blank = null, previous = null;
            try
            {
                token.ThrowIfCancellationRequested();
                // Never infer ownership from ActiveWorkbook. The user may switch windows during a copy.
                books = ((dynamic)app).Workbooks;
                created = ((dynamic)books).Add(-4167); // xlWBATWorksheet
                sheets = ((dynamic)created).Worksheets;
                blank = ((dynamic)sheets)[1];
                ((dynamic)blank).Name = Guid.NewGuid().ToString("N")[..24];
                for (int i = 0; i < names.Length; i++)
                {
                    token.ThrowIfCancellationRequested();
                    ((dynamic)template).Copy(Type.Missing, previous ?? blank);
                    Release(previous); previous = null;
                    previous = ((dynamic)sheets)[i + 2];
                    ((dynamic)previous).Name = names[i];
                    FillTemplate(previous, names[i], i + 1, names.Length, token);
                    ApplyLayout(created, previous, layout, token);
                }
                token.ThrowIfCancellationRequested();
                bool alerts = ((dynamic)app).DisplayAlerts;
                try
                {
                    ((dynamic)app).DisplayAlerts = false;
                    ((dynamic)blank).Delete();
                }
                finally { ((dynamic)app).DisplayAlerts = alerts; }
                return true;
            }
            catch
            {
                if (created != null) ((dynamic)created).Close(false);
                throw;
            }
            finally { Release(previous); Release(blank); Release(sheets); Release(created); Release(books); Release(app); }
        });

    private static void ApplyLayout(object book, object target, WorksheetLayout layout, CancellationToken token)
    {
        WorksheetNormalizer.NormalizePreservingPictures(target, layout.RowHeight, layout.ColumnWidth, token);
        dynamic sheet = target;
        foreach (var fill in layout.Fills)
        {
            token.ThrowIfCancellationRequested();
            object columns = sheet.Range[fill.Address];
            object? interior = null;
            try
            {
                interior = ((dynamic)columns).Interior;
                ((dynamic)interior).Pattern = 1; // xlSolid
                int rgb = fill.Rgb;
                ((dynamic)interior).Color = ((rgb & 255) << 16) | (rgb & 0xff00) | (rgb >> 16);
            }
            finally { Release(interior); Release(columns); }
        }
        if (layout.ShowGridlines is not bool show) return;
        object windows = ((dynamic)book).Windows;
        object? window = null;
        try
        {
            window = ((dynamic)windows)[1];
            ((dynamic)window).Activate();
            sheet.Activate();
            ((dynamic)window).DisplayGridlines = show;
        }
        finally { Release(window); Release(windows); }
    }

    private static void FillTemplate(object target, string name, int index, int total, CancellationToken token)
    {
        object used = ((dynamic)target).UsedRange;
        object? text = null, cells = null;
        try
        {
            try { text = ((dynamic)used).SpecialCells(2, 2); }
            catch (COMException error) when (error.HResult == unchecked((int)0x800A03EC)) { return; }
            cells = ((dynamic)text).Cells;
            // Range.Item indexes only the first area. Enumerate all disjoint text constants.
            foreach (dynamic cell in ((dynamic)cells))
            {
                try
                {
                    token.ThrowIfCancellationRequested();
                    if (cell.Value2 is not string value || !value.Contains('{')) continue;
                    string replaced = Regex.Replace(value, @"\{(sheet|index|total|today)\}", m => m.Groups[1].Value switch
                    {
                        "sheet" => name, "index" => index.ToString(), "total" => total.ToString(),
                        _ => DateTime.Today.ToString("yyyy-MM-dd")
                    });
                    if (value != replaced) cell.Value2 = "'" + replaced;
                }
                finally { Release((object)cell); }
            }
        }
        finally { Release(cells); Release(text); Release(used); }
    }
}
