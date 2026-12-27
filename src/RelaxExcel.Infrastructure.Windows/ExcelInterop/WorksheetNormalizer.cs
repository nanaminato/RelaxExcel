using System.Runtime.InteropServices;
using RelaxExcel.Core.Export;
using RelaxExcel.Core.Layout;
using static RelaxExcel.Infrastructure.Windows.ExcelInterop.ComObject;

namespace RelaxExcel.Infrastructure.Windows.ExcelInterop;

internal sealed class WorksheetNormalizer(WorkbookManager books, ExcelStaDispatcher dispatcher)
{
    private dynamic app => books.App;
    private dynamic workbook => books.Workbook;
    private dynamic sheet => books.Sheet;
    private CancellationToken activeCancellation => dispatcher.ActiveCancellation;

    internal ExcelCellSize PrepareWorksheet(double rowHeight, double columnWidth, bool showGridlines)
    {
        ExcelCellSize size;
        NormalizePreservingPictures((object)sheet, rowHeight, columnWidth, activeCancellation);
        activeCancellation.ThrowIfCancellationRequested();
        object? cells = null, cell = null;
        try
        {
            cells = sheet!.Cells; cell = ((dynamic)cells)[1, 1];
            size = new ExcelCellSize((double)((dynamic)cell).Width, (double)((dynamic)cell).Height);
            app!.Visible = true;
            workbook!.Activate();
            sheet!.Activate();
            object? window = null;
            try
            {
                window = app.ActiveWindow;
                ((dynamic)window).DisplayGridlines = showGridlines;
            }
            finally { Release(window); }
        }
        finally { Release(cell); Release(cells); }
        return size;
    }

    public ExcelCellPosition GetCellOrigin(int row, int column)
    {
        object? cells = null, cell = null, rows = null, columns = null;
        try
        {
            rows = sheet!.Rows; columns = sheet.Columns;
            if (row < 1 || row > (int)((dynamic)rows).Count || column < 1 || column > (int)((dynamic)columns).Count)
                throw new ArgumentOutOfRangeException(nameof(row), "Start cell exceeds the target worksheet limits.");
            cells = sheet.Cells; cell = ((dynamic)cells)[row, column];
            return new ExcelCellPosition((double)((dynamic)cell).Left, (double)((dynamic)cell).Top);
        }
        catch (Exception error) { throw new ExcelExportException("ExportStageWorksheet", error); }
        finally { Release(cell); Release(cells); Release(rows); Release(columns); }
    }

    private sealed record PictureGeometry(object Shape, double Left, double Top, double Width, double Height, int Placement, int LockAspectRatio);

    internal static void NormalizePreservingPictures(object target, double? rowHeight, double? columnWidth,
        CancellationToken activeCancellation)
    {
        if (rowHeight == null && columnWidth == null) return;
        dynamic sheet = target;
        var saved = new List<PictureGeometry>();
        object? shapes = null, rows = null, columns = null;
        var normalized = false;
        try
        {
            shapes = sheet!.Shapes;
            for (var i = 1; i <= (int)((dynamic)shapes).Count; i++)
            {
                activeCancellation.ThrowIfCancellationRequested();
                object? shape = ((dynamic)shapes).Item(i);
                try
                {
                    if (!IsPicture(shape)) continue;
                    dynamic picture = shape;
                    var geometry = new PictureGeometry(shape, (double)picture.Left, (double)picture.Top,
                        (double)picture.Width, (double)picture.Height, (int)picture.Placement, (int)picture.LockAspectRatio);
                    picture.Placement = 3; // Temporarily xlFreeFloating, only during our normalization.
                    saved.Add(geometry);
                    shape = null; // The snapshot owns this RCW until restoration.
                }
                finally { Release(shape); }
            }
            activeCancellation.ThrowIfCancellationRequested();
            if (rowHeight.HasValue)
            {
                rows = sheet.Rows;
                ((dynamic)rows).RowHeight = rowHeight.Value;
            }
            activeCancellation.ThrowIfCancellationRequested();
            if (columnWidth.HasValue)
            {
                columns = sheet.Columns;
                ((dynamic)columns).ColumnWidth = columnWidth.Value;
            }
            normalized = true;
        }
        finally
        {
            Release(columns); Release(rows); Release(shapes);
            Exception? failure = null;
            foreach (var geometry in saved)
            {
                dynamic picture = geometry.Shape;
                try
                {
                    try
                    {
                        picture.LockAspectRatio = 0;
                        picture.Width = (float)geometry.Width; picture.Height = (float)geometry.Height;
                        picture.Left = (float)geometry.Left; picture.Top = (float)geometry.Top;
                    }
                    finally
                    {
                        try { picture.LockAspectRatio = geometry.LockAspectRatio; }
                        finally { picture.Placement = geometry.Placement; }
                    }
                }
                catch (Exception error) { failure ??= error; }
                finally { Release(geometry.Shape); }
            }
            if (normalized && failure is not null)
                System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw();
        }
    }
}
