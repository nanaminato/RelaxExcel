using Avalonia.Media.Imaging;

namespace RelaxExcel.App.ViewModels;

public sealed partial class WorkspaceViewModel
{
    private int previewGeneration;
    private readonly SemaphoreSlim previewDecoder = new(1, 1);

    private void ReleasePreviewBitmap()
    {
        var old = PreviewBitmap;
        PreviewBitmap = null;
        old?.Dispose();
    }

    // Preserve source pixels for ordinary screenshots, including 4K and 5K.
    // Bound both memory (~96 MiB of BGRA) and the longest side of tall captures.
    internal static int PreviewDecodeEdge(int width, int height)
    {
        var scale = Math.Min(1, Math.Sqrt(24d * 1024 * 1024 / width / height));
        return (int)Math.Min(16384, Math.Max(width, height) * scale);
    }

    internal async Task ShowPreviewAsync(ImageItem item)
    {
        var generation = ++previewGeneration;
        ReleasePreviewBitmap();
        PreviewItem = item; PreviewOpen = true;
        PreviewLoading = true;
        await previewDecoder.WaitAsync();
        try
        {
            if (generation != previewGeneration || Closing) return;
            var bitmap = await Task.Run(() =>
            {
                var width = item.Image.Metadata.PixelWidth;
                var height = item.Image.Metadata.PixelHeight;
                var edge = PreviewDecodeEdge(width, height);
                using var stream = File.OpenRead(item.Image.Path);
                if (edge == Math.Max(width, height)) return new Bitmap(stream);
                return width >= height ? Bitmap.DecodeToWidth(stream, edge) : Bitmap.DecodeToHeight(stream, edge);
            });
            if (Closing || generation != previewGeneration || !PreviewOpen) { bitmap.Dispose(); return; }
            PreviewBitmap = bitmap;
        }
        catch (Exception error) { if (generation == previewGeneration) { Message = Text["PreviewError"] + error.Message; ClosePreview(); } }
        finally
        {
            previewDecoder.Release();
            if (generation == previewGeneration) PreviewLoading = false;
        }
    }
    internal async Task NavigatePreviewAsync(int step)
    {
        if (PreviewItem is not { } item) return;
        var index = IndexOf(item) + step;
        if (index >= 0 && index < Images.Count) await ShowPreviewAsync(Images[index]);
    }
}
