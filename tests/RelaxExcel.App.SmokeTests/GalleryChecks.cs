using System.Diagnostics;
using Avalonia.Controls;
using Avalonia.Threading;
using Avalonia.VisualTree;
using RelaxExcel.App.Controls;

namespace RelaxExcel.App.SmokeTests;

internal static class GalleryChecks
{
    public static void Run(MainWindow window, string[] paths, Action<Task> complete, Action<Func<bool>> until)
    {
        window.Workspace.ShowHome();
        Dispatcher.UIThread.RunJobs();
        var gallery = window.FindControl<ItemsControl>("Gallery")!;
        var scroll = gallery.GetVisualDescendants().OfType<ScrollViewer>().First();
        const int count = 1000;
        var timer = Stopwatch.StartNew();
        complete(window.Actions.ImportPathsAsync(Enumerable.Range(0, count).Select(i => paths[i % paths.Length]).ToArray()));
        var importedMs = timer.ElapsedMilliseconds;
        if (window.Workspace.Images.Count != count) throw new Exception(window.Workspace.Message);
        var first = window.Workspace.Images[0];
        first.IncludeInExport = false;
        int maxCards = 0;
        ThumbnailImage[] Realized() => gallery.GetVisualDescendants().OfType<ThumbnailImage>()
            .Where(image => image.IsEffectivelyVisible).ToArray();
        for (int step = 0; step <= 12; step++)
        {
            scroll.Offset = new(0, scroll.ScrollBarMaximum.Y * step / 12);
            Dispatcher.UIThread.RunJobs();
            until(() => Realized() is { Length: > 0 } thumbnails && thumbnails.All(image => image.Source != null));
            maxCards = Math.Max(maxCards, Realized().Length);
            if (maxCards > 60 || window.Workspace.Thumbnails.Count > 64)
                throw new Exception($"Gallery grew beyond cache budget: {maxCards} cards, {window.Workspace.Thumbnails.Count} bitmaps");
        }
        if (!Realized().Any(image => image.DataContext == window.Workspace.Images[^1]))
            throw new Exception("Last gallery item unreachable");
        scroll.Offset = default;
        Dispatcher.UIThread.RunJobs();
        until(() => Realized().Any(image => image.DataContext == first && image.Source != null));
        if (first.IncludeInExport) throw new Exception("Selection lost when recycling cards");
        var metrics = new { count, importedMs, totalMs = timer.ElapsedMilliseconds, maxCards,
            cached = window.Workspace.Thumbnails.Count, peakBytes = Process.GetCurrentProcess().PeakWorkingSet64 };
        File.WriteAllText("artifacts/gallery.json", System.Text.Json.JsonSerializer.Serialize(metrics));
        Console.WriteLine($"PASS: gallery {metrics}");
        window.Workspace.RemoveAll();
        if (window.Workspace.Thumbnails.Count != 0) throw new Exception("Thumbnail cache not cleared");
    }
}