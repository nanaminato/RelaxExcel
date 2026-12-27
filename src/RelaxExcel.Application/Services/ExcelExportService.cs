using RelaxExcel.Application.Abstractions;
using RelaxExcel.Core.Export;

namespace RelaxExcel.Application.Services;

public sealed class ExcelExportService(IExcelSession session)
{
    private readonly ImageExporter exporter = new();

    // Return the real worker task so UI cancellation can detach without queuing another export.
    public Task ExportAsync(IReadOnlyList<ImportedImage> images, ExportOptions options,
        IProgress<int> progress, CancellationToken token) => session.Run(() =>
    {
        if (images.Count == 0) { session.PrepareNewWorkbook(options); return; }
        foreach (var image in images)
        {
            token.ThrowIfCancellationRequested();
            // A source may have been deleted since import. Check before clearing the previous pictures.
            using var source = File.OpenRead(image.Path);
        }
        exporter.Export(images, options, session, progress, token);
    }, token);
}
