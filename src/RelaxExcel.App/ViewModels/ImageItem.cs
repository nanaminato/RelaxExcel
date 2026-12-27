using RelaxExcel.Core.Export;

namespace RelaxExcel.App.ViewModels;

public sealed class ImageItem : ObservableModel
{
    private bool includeInExport = true;
    private bool isExported;
    private static long nextImportOrder;
    public long ImportOrder { get; } = Interlocked.Increment(ref nextImportOrder);
    public DateTime FileTimeUtc { get; }
    internal ImageItem(ImageSource source, UiText text, ThumbnailCache cache)
    {
        Image = source.Image;
        Text = text;
        FileTimeUtc = source.FileTimeUtc;
        Cache = cache;
    }

    internal ThumbnailCache Cache { get; }
    public ImportedImage Image { get; }
    public UiText Text { get; }
    public string Name => Path.GetFileName(Image.Path);
    public string Details => $"{Image.Metadata.PixelWidth} × {Image.Metadata.PixelHeight}  ·  {Image.Metadata.DpiX:0.#} DPI";
    public bool IncludeInExport
    {
        get => includeInExport;
        set { if (Set(ref includeInExport, value)) Notify(nameof(ThumbnailOpacity)); }
    }
    public double ThumbnailOpacity => IncludeInExport ? 1 : .38;
    public bool IsExported { get => isExported; internal set => Set(ref isExported, value); }
}
