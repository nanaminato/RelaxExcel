using System.Runtime.InteropServices;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Input.Platform;
using Avalonia.Interactivity;
using Avalonia.Media.Imaging;
using Avalonia.Platform.Storage;
using RelaxExcel.App.ViewModels;
using RelaxExcel.Infrastructure.Windows.Imaging;

namespace RelaxExcel.App;

public sealed partial class MainWindow : Window
{
    internal WorkspaceViewModel Workspace { get; }
    private readonly ExcelSession excel;
    internal WorkspaceActions Actions { get; }
    internal ExcelToolActions ExcelToolActions { get; }
    internal ExcelBatchActions ExcelBatchActions { get; }
    internal CaptureActions CaptureActions { get; }
    private Bitmap? clipboardBitmap;
    private Control? previewInvoker;
    private bool closed;

    [DllImport("user32.dll", EntryPoint = "SystemParametersInfoW")]
    private static extern bool SystemParametersInfo(uint action, uint param, out int value, uint flags);

    private void UpdateMotionPreference()
    {
        const uint getClientAreaAnimation = 0x1042;
        Classes.Set("motion", OperatingSystem.IsWindows() &&
            SystemParametersInfo(getClientAreaAnimation, 0, out int enabled, 0) && enabled != 0);
    }

    public MainWindow() : this(null) { }
    internal MainWindow(SettingsStore? store, ExcelSession? excelSession = null)
    {
        excel = excelSession ?? new ExcelSession();
        Workspace = new WorkspaceViewModel(store);
        var optimization = new WorkbookOptimizationService();
        ExcelToolActions = new(Workspace, optimization);
        ExcelBatchActions = new(Workspace, optimization);
        Actions = new(Workspace, new ImageImportService(ImageLoader.ReadMetadata), new ExcelExportService(excel));
        CaptureActions = new(Workspace, Actions);
        InitializeComponent();
        UpdateMotionPreference();
        Activated += (_, _) => UpdateMotionPreference();
        ToolboxPage.Connect(excel, Actions);
        AddHandler(KeyDownEvent, BackKeyDown, RoutingStrategies.Tunnel);
        SizeChanged += (_, e) =>
        {
            Classes.Set("compact", e.NewSize.Width < 1160);
            Classes.Set("narrow", e.NewSize.Width < 960);
            Classes.Set("small", e.NewSize.Width < 760);
            Classes.Set("short", e.NewSize.Height < 680);
        };
        // WorkingArea is in device pixels. Keep room for the native frame and title bar.
        if ((Screens.ScreenFromWindow(this) ?? Screens.Primary) is { } screen)
        {
            Width = Math.Clamp(screen.WorkingArea.Width / screen.Scaling - 32, MinWidth, Width);
            Height = Math.Clamp(screen.WorkingArea.Height / screen.Scaling - 56, MinHeight, Height);
        }
        // The window covers every page, so one drop target serves the whole app; files and folders both import.
        DragDrop.SetAllowDrop(this, true);
        AddHandler(DragDrop.DragEnterEvent, WindowDragOver);
        AddHandler(DragDrop.DragOverEvent, WindowDragOver);
        AddHandler(DragDrop.DragLeaveEvent, WindowDragLeave);
        AddHandler(DragDrop.DropEvent, WindowDropped);
        DataContext = Workspace;
        Opened += async (_, _) => { if (Workspace.Capture.ProviderIndex != 0) await CaptureActions.ApplyCaptureAsync(); };
        Closing += WindowClosing;
        Closed += (_, _) =>
        {
            closed = true; Workspace.Closing = true;
            Workspace.Dispose(); clipboardBitmap?.Dispose();
            excel.Dispose(waitForWorker: !Workspace.ExcelExportPending);
        };
    }

    private void GallerySizeChanged(object? sender, SizeChangedEventArgs e)
    {
        if (e.NewSize.Width <= 0) return;
        var columns = Math.Max(1, (int)(e.NewSize.Width / 264));
        Workspace.SetGalleryColumns(columns);
        Gallery.Classes.Set("dense", e.NewSize.Width / columns < 306);
    }

    private void BackClicked(object? sender, RoutedEventArgs e) => Workspace.GoBack();
    private void HomeClicked(object? sender, RoutedEventArgs e) => Workspace.ShowHome();
    private void ToolboxClicked(object? sender, RoutedEventArgs e) => Workspace.ShowToolbox();
    private void SettingsClicked(object? sender, RoutedEventArgs e) => Workspace.ShowSettings();
    private void ToggleThemeClicked(object? sender, RoutedEventArgs e) => Workspace.ThemeIndex = 1 - Workspace.ThemeIndex;
    private void CancelClicked(object? sender, RoutedEventArgs e) => Workspace.Operations.Cancel();
    private async void ImportClicked(object? sender, RoutedEventArgs e)
    {
        if (Workspace.IsBusy) return;
        try
        {
            var files = await StorageProvider.OpenFilePickerAsync(new FilePickerOpenOptions
            {
                AllowMultiple = true, Title = Workspace.Text["Import"],
                FileTypeFilter = new[] { new FilePickerFileType(Workspace.Text["Import"]) { Patterns = new[] { "*.png", "*.jpg", "*.jpeg", "*.bmp" } } }
            });
            if (closed || files.Count == 0) return;
            var paths = files.Select(file => file.TryGetLocalPath() ?? throw new IOException(Workspace.Text["LocalOnly"])).ToArray();
            Workspace.ShowHome();
            await Actions.ImportPathsAsync(paths);
        }
        catch (Exception error) { Workspace.Message = Workspace.Text["ImportErrors"] + error.Message; }
    }

    private void WindowDragOver(object? sender, DragEventArgs e)
    {
        var accepted = !closed && Workspace.IsIdle && DroppedPaths(e).Count > 0;
        e.DragEffects = accepted ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
        Workspace.DropActive = accepted;
    }
    private void WindowDragLeave(object? sender, DragEventArgs e) { Workspace.DropActive = false; e.Handled = true; }
    private async void WindowDropped(object? sender, DragEventArgs e)
    {
        Workspace.DropActive = false;
        var paths = DroppedPaths(e);
        e.Handled = true;
        e.DragEffects = !closed && Workspace.IsIdle && paths.Count > 0 ? DragDropEffects.Copy : DragDropEffects.None;
        if (closed || paths.Count == 0) return;
        await Actions.DropPathsAsync(paths);
    }
    private static List<string> DroppedPaths(DragEventArgs e)
    {
        var paths = new List<string>();
        if (e.DataTransfer is not { } transfer || transfer.TryGetFiles() is not { } files) return paths;
        foreach (var file in files) if (file.TryGetLocalPath() is { } path) paths.Add(path);
        return paths;
    }

    private async void ExportClicked(object? sender, RoutedEventArgs e) => await Actions.ExportAsync();

    private void RemoveAllClicked(object? sender, RoutedEventArgs e) { Workspace.RemoveAll(); }

    private void RemoveExportedClicked(object? sender, RoutedEventArgs e) => Workspace.RemoveExported();

    private void RemoveThroughClicked(object? sender, RoutedEventArgs e)
    {
        if ((sender as Control)?.DataContext is ImageItem item) Workspace.RemoveThrough(item);
    }

    private void RemoveFromClicked(object? sender, RoutedEventArgs e)
    {
        if ((sender as Control)?.DataContext is ImageItem item) Workspace.RemoveFrom(item);
    }

    private void RemoveImageClicked(object? sender, RoutedEventArgs e)
    {
        if ((sender as Control)?.DataContext is ImageItem item) Workspace.Remove(item);
    }
    private async void CopyImageClicked(object? sender, RoutedEventArgs e)
    {
        if ((sender as Control)?.DataContext is ImageItem item) await CopyImageAsync(item);
    }
    internal async Task CopyImageAsync(ImageItem item)
    {
        Bitmap? bitmap = null;
        try
        {
            if (Clipboard is not { } clipboard) throw new InvalidOperationException(Workspace.Text["ClipboardUnavailable"]);
            bitmap = await Task.Run(() => new Bitmap(item.Image.Path));
            if (closed) return;
            // Copy source pixels, never the reduced thumbnail. Keep it alive until replacement/close.
            await clipboard.SetBitmapAsync(bitmap);
            await clipboard.FlushAsync();
            if (closed) return;
            var previous = clipboardBitmap; clipboardBitmap = bitmap; bitmap = null; previous?.Dispose();
            Workspace.Message = Workspace.Text["Copied"];
        }
        catch (Exception error) { Workspace.Message = Workspace.Text["CopyError"] + error.Message; }
        finally { bitmap?.Dispose(); }
    }

    private async void ImagePreviewClicked(object? sender, RoutedEventArgs e)
    {
        if ((sender as Control)?.DataContext is not ImageItem item) return;
        previewInvoker = sender as Control;
        await Workspace.ShowPreviewAsync(item);
        ClosePreviewButton.Focus();
    }
    private void ClosePreview()
    {
        Workspace.ClosePreview(); previewInvoker?.Focus();
    }
    private void ClosePreviewClicked(object? sender, RoutedEventArgs e) => ClosePreview();
    private void PreviewBackdropPressed(object? sender, PointerPressedEventArgs e) { if (e.Source == PreviewOverlay) ClosePreview(); }
    private void FitPreviewClicked(object? sender, RoutedEventArgs e) => Workspace.PreviewZoom = 1;
    private async void PreviousPreviewClicked(object? sender, RoutedEventArgs e) => await Workspace.NavigatePreviewAsync(-1);
    private async void NextPreviewClicked(object? sender, RoutedEventArgs e) => await Workspace.NavigatePreviewAsync(1);
    private void BackKeyDown(object? sender, KeyEventArgs e)
    {
        if (e.Key != Key.Left || e.KeyModifiers != KeyModifiers.Alt || Workspace.PreviewOpen || !Workspace.CanGoBack) return;
        Workspace.GoBack();
        e.Handled = true;
    }

    private async void WindowKeyDown(object? sender, KeyEventArgs e)
    {
        if (!Workspace.PreviewOpen) return;
        if (e.Key == Key.Escape) { e.Handled = true; ClosePreview(); }
        else if (e.Key is Key.Left or Key.Right && e.Source is not Slider)
        { e.Handled = true; await Workspace.NavigatePreviewAsync(e.Key == Key.Left ? -1 : 1); }
    }
}
