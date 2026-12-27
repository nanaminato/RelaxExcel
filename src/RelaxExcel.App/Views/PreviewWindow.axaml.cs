using System.ComponentModel;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using RelaxExcel.App.ViewModels;

namespace RelaxExcel.App.Views;

public sealed partial class PreviewWindow : Window
{
    private const double MaxZoom = 16;
    private WorkspaceViewModel Workspace => (WorkspaceViewModel)DataContext!;
    private readonly MatrixTransform transform = new();
    private readonly Cursor panCursor = new(StandardCursorType.SizeAll);
    private WindowState restoreState;
    private IPointer? dragging;
    private Point lastPointer;
    private Size viewport;
    private bool fitting = true, updatingSlider;
    internal double Zoom { get; private set; } = 1;
    internal Rect ImageBounds { get; private set; }

    public PreviewWindow() => InitializeComponent();

    internal PreviewWindow(WorkspaceViewModel workspace) : this()
    {
        DataContext = workspace;
        LargePreview.RenderTransform = transform;
        Workspace.PropertyChanged += PreviewChanged;
        PreviewCanvas.SizeChanged += (_, _) => ResizeImage();
        ScalingChanged += (_, _) => ResizeImage();
        SizeChanged += (_, e) => Classes.Set("compact", e.NewSize.Width < 830);
        // Equal slider distances double or halve the zoom on either side of 100%.
        PreviewZoomSlider.ValueChanged += (_, e) =>
        {
            if (!updatingSlider) ZoomAt(Math.Pow(2, e.NewValue), Center);
        };
        AddHandler(PointerMovedEvent, RevealToolbar, RoutingStrategies.Tunnel);
        Opened += (_, _) => PreviewCanvas.Focus();
        Closed += (_, _) =>
        {
            Workspace.PropertyChanged -= PreviewChanged;
            ReleasePan();
            panCursor.Dispose();
            if (Workspace.PreviewOpen) Workspace.ClosePreview();
        };
    }

    private void PreviewChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName == nameof(Workspace.PreviewOpen) && !Workspace.PreviewOpen) Close();
        if (e.PropertyName != nameof(Workspace.PreviewBitmap)) return;
        ReleasePan();
        fitting = true;
        ImageBounds = default;
        PreviewCanvas.Cursor = null;
        if (Workspace.PreviewBitmap is not null) ResizeImage();
    }

    private Point Center => new(viewport.Width / 2, viewport.Height / 2);
    private Size SourceSize => new(Workspace.PreviewItem!.Image.Metadata.PixelWidth, Workspace.PreviewItem.Image.Metadata.PixelHeight);
    private double FitZoom => Math.Min(MaxZoom, RenderScaling * Math.Min(viewport.Width / SourceSize.Width, viewport.Height / SourceSize.Height));
    private double MinZoom => Math.Min(1d / 32, FitZoom);

    private void ResizeImage()
    {
        var previousCenter = Center;
        viewport = PreviewCanvas.Bounds.Size;
        if (Workspace.PreviewBitmap is null || viewport.Width <= 0 || viewport.Height <= 0) return;
        if (fitting) Fit();
        else ZoomAt(Zoom, previousCenter, Center);
    }

    private void Fit()
    {
        if (Workspace.PreviewBitmap is null || viewport.Width <= 0 || viewport.Height <= 0) return;
        fitting = true;
        Place(FitZoom, Center, new Point(.5, .5));
    }

    private void ZoomAt(double zoom, Point anchor, Point? destination = null)
    {
        if (Workspace.PreviewBitmap is null || ImageBounds.Width <= 0) return;
        fitting = false;
        // Anchor the same source pixel, using the nearest image edge in the margins.
        var fraction = new Point(
            Math.Clamp((anchor.X - ImageBounds.X) / ImageBounds.Width, 0, 1),
            Math.Clamp((anchor.Y - ImageBounds.Y) / ImageBounds.Height, 0, 1));
        Place(Math.Clamp(zoom, MinZoom, MaxZoom), destination ?? anchor, fraction);
    }

    private void Place(double zoom, Point anchor, Point fraction)
    {
        Zoom = zoom;
        // Zoom is physical screen pixels per source pixel, independent of file DPI and monitor scaling.
        var size = SourceSize * (zoom / RenderScaling);
        PositionImage(new Point(anchor.X - fraction.X * size.Width, anchor.Y - fraction.Y * size.Height), size);
        RenderOptions.SetBitmapInterpolationMode(LargePreview,
            zoom == 1 || zoom >= 3 ? BitmapInterpolationMode.None : BitmapInterpolationMode.HighQuality);
        updatingSlider = true;
        PreviewZoomSlider.Minimum = Math.Log2(MinZoom);
        PreviewZoomSlider.Value = Math.Log2(zoom);
        updatingSlider = false;
        ActualSizeButton.Content = zoom < .1 ? $"{zoom * 100:0.##}%" : $"{zoom * 100:0}%";
        ZoomOutButton.IsEnabled = zoom > MinZoom;
        ZoomInButton.IsEnabled = zoom < MaxZoom;
    }

    private void PositionImage(Point origin, Size size)
    {
        double Align(double offset, double extent, double available)
        {
            var value = extent <= available ? (available - extent) / 2 : Math.Clamp(offset, available - extent, 0);
            return Math.Round(value * RenderScaling) / RenderScaling;
        }
        var point = new Point(Align(origin.X, size.Width, viewport.Width), Align(origin.Y, size.Height, viewport.Height));
        ImageBounds = new Rect(point, size);
        // Transform the existing bitmap instead of measuring a very large scrollable layout at every step.
        var pixels = Workspace.PreviewBitmap!.PixelSize;
        LargePreview.Width = pixels.Width;
        LargePreview.Height = pixels.Height;
        transform.Matrix = new Matrix(size.Width / pixels.Width, 0, 0, size.Height / pixels.Height, point.X, point.Y);
        PreviewCanvas.Cursor = size.Width > viewport.Width || size.Height > viewport.Height ? panCursor : null;
    }

    private void StepZoom(double steps, Point anchor)
    {
        if (Workspace.PreviewBitmap is null) return;
        var next = Zoom * Math.Pow(1.2, steps);
        if ((Zoom - 1) * (next - 1) < 0) next = 1;
        ZoomAt(next, anchor);
    }

    private void WheelZoom(object? sender, PointerWheelEventArgs e)
    {
        if (e.Delta.Y == 0) return;
        StepZoom(e.Delta.Y, e.GetPosition(PreviewCanvas));
        e.Handled = true;
    }

    private void StartPan(object? sender, PointerPressedEventArgs e)
    {
        if (!e.GetCurrentPoint(PreviewCanvas).Properties.IsLeftButtonPressed || Workspace.PreviewBitmap is null) return;
        PreviewCanvas.Focus();
        lastPointer = e.GetPosition(PreviewCanvas);
        if (e.ClickCount == 2)
        {
            if (fitting) ZoomAt(Math.Abs(Zoom - 1) < .001 ? 2 : 1, lastPointer);
            else Fit();
        }
        else if (ImageBounds.Width > viewport.Width || ImageBounds.Height > viewport.Height)
        {
            dragging = e.Pointer;
            dragging.Capture(PreviewCanvas);
        }
        e.Handled = true;
    }

    private void MovePan(object? sender, PointerEventArgs e)
    {
        if (dragging != e.Pointer) return;
        var point = e.GetPosition(PreviewCanvas);
        PositionImage(ImageBounds.Position + (point - lastPointer), ImageBounds.Size);
        lastPointer = point;
    }

    private void ReleasePan()
    {
        dragging?.Capture(null);
        dragging = null;
    }

    private void EndPan(object? sender, PointerReleasedEventArgs e)
    {
        if (dragging == e.Pointer) ReleasePan();
    }
    private void PanCaptureLost(object? sender, PointerCaptureLostEventArgs e) => dragging = null;

    private void ToggleFullScreen()
    {
        var enter = WindowState != WindowState.FullScreen;
        if (enter) restoreState = WindowState;
        WindowState = enter ? WindowState.FullScreen : restoreState;
        Grid.SetRowSpan(PreviewCanvas, enter ? 2 : 1);
        PreviewToolbar.IsVisible = !enter;
        PreviewCanvas.Focus();
    }

    private void RevealToolbar(object? sender, PointerEventArgs e)
    {
        if (WindowState == WindowState.FullScreen && e.Pointer.Captured is null)
            PreviewToolbar.IsVisible = e.GetPosition(this).Y >= Bounds.Height - Math.Max(56, PreviewToolbar.Bounds.Height + 4);
    }

    private async void PreviewKeyDown(object? sender, KeyEventArgs e)
    {
        switch (e.Key)
        {
            case Key.Escape when WindowState != WindowState.FullScreen: Close(); break;
            case Key.Escape:
            case Key.F11: ToggleFullScreen(); break;
            case Key.Left or Key.Right when e.Source is not Slider:
                await Workspace.NavigatePreviewAsync(e.Key == Key.Left ? -1 : 1);
                break;
            case Key.Add or Key.OemPlus: StepZoom(1, Center); break;
            case Key.Subtract or Key.OemMinus: StepZoom(-1, Center); break;
            case Key.D0 or Key.NumPad0: Fit(); break;
            case Key.D1 or Key.NumPad1: ZoomAt(1, Center); break;
            default: return;
        }
        e.Handled = true;
    }

    private async void PreviousClicked(object? sender, RoutedEventArgs e) => await Workspace.NavigatePreviewAsync(-1);
    private async void NextClicked(object? sender, RoutedEventArgs e) => await Workspace.NavigatePreviewAsync(1);
    private void ZoomOutClicked(object? sender, RoutedEventArgs e) => StepZoom(-1, Center);
    private void ZoomInClicked(object? sender, RoutedEventArgs e) => StepZoom(1, Center);
    private void FitClicked(object? sender, RoutedEventArgs e) => Fit();
    private void ActualSizeClicked(object? sender, RoutedEventArgs e) => ZoomAt(1, Center);
    private void FullScreenClicked(object? sender, RoutedEventArgs e) => ToggleFullScreen();
}
