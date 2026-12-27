using RelaxExcel.Core.Export;
using RelaxExcel.Core.Imaging;
using RelaxExcel.Core.Import;

namespace RelaxExcel.Application.Services;

public sealed record ImageSource(ImportedImage Image, DateTime FileTimeUtc);
public sealed record ImportBatch(IReadOnlyList<ImageSource> Images, int Processed, int Total);
public sealed record ImportResult(int Count, IReadOnlyList<DropIssue> Issues, IReadOnlyList<string> Errors);

public sealed class ImageImportService(Func<string, ImageMetadata> readMetadata)
{
    public async Task<ImportResult> ImportAsync(IReadOnlyList<string> paths, bool expandFolders,
        Action<ImportBatch> apply, CancellationToken token)
    {
        var selection = expandFolders ? await Task.Run(() => DropPathResolver.Resolve(paths, token), token) : null;
        var files = selection?.Images ?? paths;
        var errors = new List<string>();
        var count = 0;
        for (var start = 0; start < files.Count;)
        {
            var end = Math.Min(start + 24, files.Count);
            var batch = await Task.Run(() =>
            {
                var items = new List<ImageSource>();
                for (var index = start; index < end; index++)
                {
                    token.ThrowIfCancellationRequested();
                    var path = files[index];
                    try
                    {
                        items.Add(new ImageSource(new ImportedImage(Path.GetFullPath(path), readMetadata(path)),
                            File.GetLastWriteTimeUtc(path)));
                    }
                    catch (Exception error) when (error is not OperationCanceledException)
                    { errors.Add(Path.GetFileName(path) + ": " + error.Message); }
                }
                return items;
            }, token);
            token.ThrowIfCancellationRequested();
            count += batch.Count;
            apply(new ImportBatch(batch, end, files.Count));
            start = end;
        }
        return new ImportResult(count, selection?.Issues ?? [], errors);
    }
}
