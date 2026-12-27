using Avalonia.Media.Imaging;

namespace RelaxExcel.App.ViewModels;

public sealed partial class WorkspaceViewModel
{
    private int previewGeneration;

    internal async Task ShowPreviewAsync(ImageItem item)
    {
        ClosePreview();
        var generation = previewGeneration;
        PreviewItem = item; PreviewOpen = true;
        PreviewLoading = true; PreviewZoom = 1;
        try
        {
            var bitmap = await Task.Run(() =>
            {
                var metadata = item.Image.Metadata;
                var targetWidth = Math.Max(1, (int)Math.Min(metadata.PixelWidth, Math.Min(2560, 2560d * metadata.PixelWidth / metadata.PixelHeight)));
                using var stream = File.OpenRead(item.Image.Path);
                return Bitmap.DecodeToWidth(stream, targetWidth);
            });
            if (Closing || generation != previewGeneration || !PreviewOpen) { bitmap.Dispose(); return; }
            PreviewBitmap = bitmap;
        }
        catch (Exception error) { if (generation == previewGeneration) { Message = Text["PreviewError"] + error.Message; ClosePreview(); } }
        finally { if (generation == previewGeneration) PreviewLoading = false; }
    }
    internal async Task NavigatePreviewAsync(int step)
    {
        if (PreviewItem is not { } item) return;
        var index = IndexOf(item) + step;
        if (index >= 0 && index < Images.Count) await ShowPreviewAsync(Images[index]);
    }
}
