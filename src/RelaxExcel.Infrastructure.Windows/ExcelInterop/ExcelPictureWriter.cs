using System.Runtime.InteropServices;
using RelaxExcel.Core.Export;
using RelaxExcel.Core.Layout;
using static RelaxExcel.Infrastructure.Windows.ExcelInterop.ComObject;

namespace RelaxExcel.Infrastructure.Windows.ExcelInterop;

internal sealed class ExcelPictureWriter(WorkbookManager books, ExcelStaDispatcher dispatcher)
{
    private dynamic sheet => books.Sheet;
    private CancellationToken activeCancellation => dispatcher.ActiveCancellation;

    public void ClearPictures()
    {
        object? shapes = null;
        try
        {
            shapes = sheet!.Shapes;
            for (var i = (int)((dynamic)shapes).Count; i >= 1; i--)
            {
                activeCancellation.ThrowIfCancellationRequested();
                object? shape = null;
                try
                {
                    shape = ((dynamic)shapes).Item(i);
                    if (IsPicture(shape)) ((dynamic)shape).Delete();
                }
                finally { Release(shape); }
            }
        }
        catch (Exception error) when (error is not OperationCanceledException)
        { throw new ExcelExportException("ExportStageClearPictures", error); }
        finally { Release(shapes); }
    }

    public void Insert(string path, ImagePlacement points)
    {
        object? shapes = null, shape = null;
        try
        {
            shapes = sheet!.Shapes;
            shape = ((dynamic)shapes).AddPicture(Path.GetFullPath(path), 0, -1,
                (float)points.X, (float)points.Y, (float)points.Width, (float)points.Height);
            ((dynamic)shape).LockAspectRatio = 0;
            ((dynamic)shape).Width = (float)points.Width; ((dynamic)shape).Height = (float)points.Height;
            ((dynamic)shape).LockAspectRatio = -1; // msoTrue, independent of cell-following placement.
            ((dynamic)shape).Placement = 1; // xlMoveAndSize, available since Excel 2007.
        }
        catch (Exception error)
        {
            try { if (shape is not null) ((dynamic)shape).Delete(); }
            catch (Exception) { /* Keep the original Excel failure. */ }
            throw new ExcelExportException("ExportStageInsertPicture", error, Path.GetFileName(path));
        }
        finally { Release(shape); Release(shapes); }
    }

    public void SelectAllPictures()
    {
        object? shapes = null, range = null;
        var names = new List<object>();
        try
        {
            shapes = sheet!.Shapes;
            var count = (int)((dynamic)shapes).Count;
            for (var i = 1; i <= count; i++)
            {
                activeCancellation.ThrowIfCancellationRequested();
                object? shape = null;
                try { shape = ((dynamic)shapes).Item(i); if (IsPicture(shape)) names.Add((string)((dynamic)shape).Name); }
                finally { Release(shape); }
            }
            if (names.Count == 0) return;
            sheet.Activate();
            range = ((dynamic)shapes).Range(names.ToArray());
            ((dynamic)range).Select();
        }
        catch (Exception error) when (error is not OperationCanceledException) { throw new ExcelExportException("ExportStageSelectPictures", error); }
        finally { Release(range); Release(shapes); }
    }
}
