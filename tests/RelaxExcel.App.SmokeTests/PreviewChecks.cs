using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Input;
using Avalonia.Media.Imaging;
using Avalonia.Threading;
using RelaxExcel.App.ViewModels;

namespace RelaxExcel.App.SmokeTests;

internal static class PreviewChecks
{
    public static void Run(MainWindow owner, Button thumbnail, Action<Button> click, Action<Func<bool>> until)
    {
        var model = owner.Workspace;
        var viewer = owner.Preview ?? throw new Exception("Missing independent preview");
        T Find<T>(string name) where T : Control => viewer.FindControl<T>(name) ?? throw new Exception("Missing " + name);
        void Capture(string name)
        {
            Dispatcher.UIThread.RunJobs();
            using var frame = viewer.CaptureRenderedFrame() ?? throw new Exception("Preview did not render");
            frame.Save("artifacts/desktop-preview-" + name + ".png", PngBitmapEncoderOptions.Default);
        }
        void Press(Key key)
        {
            viewer.RaiseEvent(new KeyEventArgs { RoutedEvent = InputElement.KeyDownEvent, Key = key });
            Dispatcher.UIThread.RunJobs();
        }
        var canvas = Find<Grid>("PreviewCanvas");
        var original = owner.ClientSize;
        Check(model.PreviewOpen && viewer.IsVisible && Find<Image>("LargePreview").Source is not null, "Preview did not open");
        Check(viewer.WindowState == WindowState.Maximized, "New previews should start maximized");
        Check(!model.HasPrevious && model.HasNext, "Preview boundaries incorrect");
        Check(WorkspaceViewModel.PreviewDecodeEdge(3840, 2160) == 3840 &&
              WorkspaceViewModel.PreviewDecodeEdge(800, 40000) == 16384 &&
              WorkspaceViewModel.PreviewDecodeEdge(10000, 10000) == 5016, "Preview decode budget incorrect");

        viewer.WindowState = WindowState.Normal;
        viewer.Width = 540; viewer.Height = 360;
        foreach (var culture in model.Text.AvailableLanguages)
        {
            model.Text.CurrentCulture = culture.Culture;
            Dispatcher.UIThread.RunJobs();
            var full = Find<Button>("FullScreenButton");
            Check(full.TranslatePoint(default, viewer)!.Value.X + full.Bounds.Width <= viewer.ClientSize.Width,
                "Preview actions clipped in " + culture.Culture);
        }
        model.Text.CurrentCulture = "zh-CN";
        Capture("minimum");
        Check(canvas.Bounds.Height >= 310 && owner.ClientSize == original, "Preview lost space or resized the workspace");

        viewer.Width = 960; viewer.Height = 660;
        Dispatcher.UIThread.RunJobs();
        var fit = viewer.Zoom;
        Check(Math.Abs(viewer.ImageBounds.Width - canvas.Bounds.Width) < 1, $"Fit {viewer.ImageBounds} in {canvas.Bounds}");
        click(Find<Button>("ActualSizeButton"));
        Check(viewer.Zoom == 1 && viewer.ImageBounds.Width * viewer.RenderScaling == model.PreviewItem!.Image.Metadata.PixelWidth,
            "100% must display source pixels");
        var point = new Point(260, 160);
        var source = point - viewer.ImageBounds.Position;
        viewer.MouseWheel(point, new Vector(0, 1), RawInputModifiers.None);
        Dispatcher.UIThread.RunJobs();
        var error = (point - viewer.ImageBounds.Position) / viewer.Zoom - source;
        Check(viewer.Zoom > 1 && Math.Abs(error.X) < 1 && Math.Abs(error.Y) < 1,
            "Wheel zoom lost pointer anchor");
        var before = viewer.ImageBounds.Position;
        viewer.MouseDown(point, MouseButton.Left, RawInputModifiers.None);
        viewer.MouseMove(point + new Vector(50, 30), RawInputModifiers.LeftMouseButton);
        Check(viewer.ImageBounds.Position == before + new Vector(50, 30), "Drag did not pan the image");
        viewer.MouseMove(new Point(940, 560), RawInputModifiers.LeftMouseButton);
        viewer.MouseUp(new Point(940, 560), MouseButton.Left, RawInputModifiers.None);
        Check(viewer.ImageBounds.Position == default, "Panning exceeded the image boundary");
        click(Find<Button>("FitPreviewButton"));
        Check(viewer.Zoom == fit, "Fit did not reset zoom");
        var detail = new Point(480, 320);
        for (var i = 0; i < 2; i++)
        {
            viewer.MouseDown(detail, MouseButton.Left, RawInputModifiers.None);
            viewer.MouseUp(detail, MouseButton.Left, RawInputModifiers.None);
        }
        Check(viewer.Zoom == 1, "Double-click did not switch to actual size");
        Find<Slider>("PreviewZoomSlider").Value = Math.Log2(1.5);
        Dispatcher.UIThread.RunJobs();
        Check(Math.Abs(viewer.Zoom - 1.5) < .001, "Zoom slider failed");
        Capture("dark");
        Press(Key.F11);
        Check(viewer.WindowState == WindowState.FullScreen && !Find<Border>("PreviewToolbar").IsVisible,
            "Full screen failed to hide toolbar");
        viewer.MouseMove(new Point(200, viewer.ClientSize.Height - 5), RawInputModifiers.None);
        Dispatcher.UIThread.RunJobs();
        Check(Find<Border>("PreviewToolbar").IsVisible && canvas.Bounds.Height == viewer.ClientSize.Height,
            "Full-screen controls should overlay the image without resizing it");
        Press(Key.Escape);
        Check(viewer.WindowState == WindowState.Normal && viewer.IsVisible, "Esc failed to restore preview");
        click(Find<Button>("NextPreviewButton"));
        until(() => !model.PreviewLoading);
        Check(model.PreviewItem == model.Images[1] && viewer.Zoom == fit, "Next preview failed to refit");
        var selected = model.ExportSelection().Length;
        Find<CheckBox>("PreviewInclude").IsChecked = false;
        Dispatcher.UIThread.RunJobs();
        Check(!model.Images[1].IncludeInExport && model.ExportSelection().Length == selected - 1, "Preview checkbox did not update export selection");
        model.ThemeIndex = 1;
        viewer.Width = 1280; viewer.Height = 850;
        Capture("light");
        Press(Key.Escape);
        Check(owner.Preview is null && !model.PreviewOpen && model.PreviewBitmap is null, "Esc did not close/release preview");
        click(thumbnail);
        owner.Preview!.Close();
        until(() => !model.PreviewOpen);
        Check(model.PreviewBitmap is null && owner.Preview is null, "Native close did not release preview");

        var path = Path.GetFullPath("artifacts/preview-4k.png");
        var resolution = new PixelSize(3840, 2160);
        using (var bitmap = new RenderTargetBitmap(resolution, new Vector(96, 96)))
            bitmap.Save(path, PngBitmapEncoderOptions.Default);
        var import = owner.Actions.ImportPathsAsync([path]);
        until(() => import.IsCompleted);
        import.GetAwaiter().GetResult();
        var large = model.Images.Single(item => item.Image.Path == path);
        var load = model.ShowPreviewAsync(large);
        until(() => load.IsCompleted);
        Check(model.PreviewBitmap?.PixelSize == resolution, "4K image lost source resolution");
        var pending = model.ShowPreviewAsync(large);
        model.Remove(large);
        until(() => pending.IsCompleted);
        Check(model.PreviewBitmap is null && !model.PreviewOpen, "Late decoder reopened the preview");
        Console.WriteLine("PASS: detached preview, pointer zoom, constrained drag, 1:1, fit, full screen and close.");
    }

    private static void Check(bool condition, string message)
    {
        if (!condition) throw new Exception(message);
    }
}