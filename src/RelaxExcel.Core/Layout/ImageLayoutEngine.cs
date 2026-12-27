namespace RelaxExcel.Core.Layout;

public readonly record struct LayoutImage(string Id, double Width, double Height);
public readonly record struct ImagePlacement(string Id, double X, double Y, double Width, double Height, int Row);

public sealed record LayoutOptions(
    double StartX,
    double StartY,
    double HorizontalGap,
    double VerticalGap,
    double MaximumRowWidth,
    bool SpaceSaving,
    double? GridWidth = null,
    double? GridHeight = null);

public sealed class ImageLayoutEngine
{
    public IReadOnlyList<ImagePlacement> Layout(IEnumerable<LayoutImage> images, LayoutOptions options)
    {
        if (!double.IsFinite(options.MaximumRowWidth) || options.MaximumRowWidth <= 0 ||
            !double.IsFinite(options.StartX) || !double.IsFinite(options.StartY) ||
            !double.IsFinite(options.HorizontalGap) || options.HorizontalGap < 0 ||
            !double.IsFinite(options.VerticalGap) || options.VerticalGap < 0 ||
            options.GridWidth is double width && (!double.IsFinite(width) || width <= 0) ||
            options.GridHeight is double height && (!double.IsFinite(height) || height <= 0))
            throw new ArgumentOutOfRangeException(nameof(options));

        var result = new List<ImagePlacement>();
        var x = options.StartX;
        var y = options.StartY;
        var rowHeight = 0d;
        var row = 0;

        foreach (var image in images)
        {
            if (!double.IsFinite(image.Width) || !double.IsFinite(image.Height) || image.Width <= 0 || image.Height <= 0) throw new ArgumentOutOfRangeException(nameof(images), "Image dimensions must be positive and finite.");

            var mustWrap = result.Count > 0 && (!options.SpaceSaving || x - options.StartX + image.Width > options.MaximumRowWidth);
            if (mustWrap)
            {
                y += AlignForward(rowHeight + options.VerticalGap, options.GridHeight);
                x = options.StartX;
                rowHeight = 0;
                row++;
            }

            result.Add(new ImagePlacement(image.Id, x, y, image.Width, image.Height, row));
            x += AlignForward(image.Width + options.HorizontalGap, options.GridWidth);
            rowHeight = Math.Max(rowHeight, image.Height);
        }

        return result;
    }

    private static double AlignForward(double distance, double? gridStep)
    {
        if (gridStep is not double step) return distance;
        // A computed size can be just above an exact grid line due to floating-point rounding.
        var cells = distance / step;
        return Math.Max(1, Math.Ceiling(cells - 1e-10)) * step;
    }
}
