using Avalonia.Controls;
using Avalonia.VisualTree;
using RelaxExcel.App.ViewModels;

namespace RelaxExcel.App.Controls;

public sealed class ThumbnailImage : Image
{
    private ImageItem? item;
    private int generation;

    public ThumbnailImage()
    {
        AttachedToVisualTree += (_, _) => Bind(DataContext as ImageItem);
        DetachedFromVisualTree += (_, _) => Bind(null);
        DataContextChanged += (_, _) => { if (this.IsAttachedToVisualTree()) Bind(DataContext as ImageItem); };
    }

    private async void Bind(ImageItem? next)
    {
        if (item == next) return;
        var request = ++generation;
        Source = null;
        item?.Cache.Release(item);
        item = next;
        if (next == null) return;
        var bitmap = await next.Cache.AcquireAsync(next);
        if (request == generation) Source = bitmap;
    }
}
