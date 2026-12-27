using RelaxExcel.Application.Abstractions;
using RelaxExcel.Core.Export;
using RelaxExcel.Core.Layout;

namespace RelaxExcel.Infrastructure.Windows.ExcelInterop;

public sealed class ExcelSession : IExcelSession, IDisposable
{
    private readonly ExcelStaDispatcher dispatcher = new();
    private readonly WorksheetNormalizer normalizer;
    private readonly ExcelPictureWriter pictures;
    private int disposed;
    internal WorkbookManager Books { get; }
    public ExcelCellSize CellSize { get; private set; }

    public ExcelSession()
    {
        Books = new WorkbookManager(dispatcher);
        normalizer = new WorksheetNormalizer(Books, dispatcher);
        pictures = new ExcelPictureWriter(Books, dispatcher);
    }

    public Task Run(Action action, CancellationToken cancellationToken = default) =>
        dispatcher.Run(action, cancellationToken);

    public void Prepare(string? templatePath, double rowHeight, double columnWidth, bool showGridlines = true) =>
        Prepare(templatePath, rowHeight, columnWidth, showGridlines, createNew: false);

    public void PrepareNewWorkbook(ExportOptions options) =>
        Prepare(options.TemplatePath, options.RowHeight, options.ColumnWidth, options.ShowGridlines, createNew: true);

    private void Prepare(string? templatePath, double rowHeight, double columnWidth, bool showGridlines, bool createNew)
    {
        dispatcher.VerifyAccess();
        if (!double.IsFinite(rowHeight) || rowHeight <= 0 || rowHeight > 409 ||
            !double.IsFinite(columnWidth) || columnWidth <= 0 || columnWidth > 255)
            throw new ArgumentOutOfRangeException(nameof(rowHeight));
        Books.PrepareWorkbook(templatePath, createNew);
        dispatcher.ActiveCancellation.ThrowIfCancellationRequested();
        try { CellSize = normalizer.PrepareWorksheet(rowHeight, columnWidth, showGridlines); }
        catch (Exception error) when (error is not OperationCanceledException)
        { throw new ExcelExportException("ExportStageWorksheet", error); }
    }

    public ExcelCellPosition GetCellOrigin(int row, int column)
    {
        dispatcher.VerifyAccess();
        return normalizer.GetCellOrigin(row, column);
    }

    public void ClearPictures() { dispatcher.VerifyAccess(); pictures.ClearPictures(); }
    public void Insert(string path, ImagePlacement points) { dispatcher.VerifyAccess(); pictures.Insert(path, points); }
    public void SelectAllPictures() { dispatcher.VerifyAccess(); pictures.SelectAllPictures(); }

    public void Dispose() => Dispose(waitForWorker: true);
    public void Dispose(bool waitForWorker)
    {
        if (Interlocked.Exchange(ref disposed, 1) == 0)
            dispatcher.Stop(Books.Close, waitForWorker);
    }
}
