using System.ComponentModel;
using Avalonia;
using Avalonia.Media.Imaging;
using Avalonia.Styling;
using Avalonia.Threading;
using RelaxExcel.Core.Export;

namespace RelaxExcel.App.ViewModels;

public sealed partial class WorkspaceViewModel : ObservableModel, IDisposable
{
    private bool busy, previewOpen, previewLoading, dropActive;
    private int themeIndex;
    private string message = "";
    private double progress;
    private ImageItem? previewItem;
    private Bitmap? previewBitmap;
    internal OperationCoordinator Operations { get; } = new();
    internal bool Closing { get; set; }
    public UiText Text { get; }
    public SettingsViewModel Settings { get; } = new();
    public CaptureViewModel Capture { get; } = new();
    public ExcelToolViewModel ExcelTool { get; }
    private readonly List<ImageItem> images = [];
    public IReadOnlyList<ImageItem> Images => images;
    internal ThumbnailCache Thumbnails { get; } = new();
    private int columns = 1;
    public IReadOnlyList<GalleryRow> Rows { get; private set; } = [];

    internal void SetGalleryColumns(int value)
    {
        if (value == columns) return;
        columns = value;
        RebuildRows();
    }

    private void RebuildRows()
    {
        Rows = images.Chunk(columns).Select(items => new GalleryRow(items, columns)).ToArray();
        Notify(nameof(Rows));
        UpdateCounts();
    }

    private readonly SettingsStore store;
    private readonly DispatcherTimer saveTimer = new() { Interval = TimeSpan.FromMilliseconds(400) };
    private bool settingsDirty;
    public WorkspaceViewModel(SettingsStore? store = null) : this(store, new UiText()) { }
    internal WorkspaceViewModel(SettingsStore? store, UiText text)
    {
        Text = text;
        Thumbnails.Failed += error => Message = Text["PreviewError"] + error.Message;
        Operations.BusyChanged += running =>
        {
            if (running) Progress = 0;
            IsBusy = running;
        };
        ExcelTool = new ExcelToolViewModel(Text);
        ThemeChoices = new[] { new LocalizedOption(Text, "Dark"), new LocalizedOption(Text, "Light") };
        SortOrderChoices = new[] { new LocalizedOption(Text, "ImportOrder"), new LocalizedOption(Text, "TimeAscending"), new LocalizedOption(Text, "TimeDescending") };
        GapUnitChoices = new[] { new LocalizedOption(Text, "Points"), new LocalizedOption(Text, "Cells") };
        CaptureProviderChoices = new[] { new LocalizedOption(Text, "CaptureOff"), new LocalizedOption(Text, "CaptureFolderOnly"), new LocalizedOption(Text, "CaptureGreenshot") };
        this.store = store ?? new SettingsStore();
        Message = Text["Ready"];
        try
        {
            if (this.store.Load() is { } saved)
            {
                Settings = saved.Settings; Capture = saved.Capture;
                // Old snapshots used a two-value index; new snapshots persist a stable culture ID.
                Text.CurrentCulture = saved.LanguageCulture ?? (saved.LanguageIndex == 1 ? "ja-JP" : UiText.DefaultCulture);
                ThemeIndex = saved.ThemeIndex;
                Message = Text["Ready"];
            }
        }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException or System.Text.Json.JsonException)
        { Message = Text["SettingsLoadError"] + error.Message; }
        if (this.store.RecoveredFromBackup) Message = Text["SettingsRecovered"];
        // Restoring a value equal to the field default does not raise a change, so apply the theme explicitly.
        ApplyTheme(ThemeIndex);
        saveTimer.Tick += (_, _) => FlushSettings();
        Settings.PropertyChanged += (_, e) => { if (e.PropertyName == nameof(SettingsViewModel.SortOrderIndex)) SortImages(); };
        Settings.PropertyChanged += SaveSettings;
        Capture.PropertyChanged += SaveSettings;
        Text.PropertyChanged += (_, e) =>
        {
            if (e.PropertyName != nameof(UiText.CurrentCulture)) return;
            ExcelTool.RefreshLanguage();
            Notify(nameof(LanguageIndex)); Notify(nameof(Summary)); Notify(nameof(CaptureStatus));
            Message = Text["Ready"];
        };
        PropertyChanged += (_, e) => { if (e.PropertyName is nameof(LanguageIndex) or nameof(ThemeIndex)) SaveSettings(this, e); };

    }
    private void SaveSettings(object? sender, PropertyChangedEventArgs e)
    {
        settingsDirty = true;
        saveTimer.Stop(); saveTimer.Start();
    }
    public void FlushSettings()
    {
        saveTimer.Stop();
        if (!settingsDirty) return;
        try { store.Save(new SettingsStore.Snapshot(Settings, Capture, LanguageIndex, ThemeIndex, 2, Text.CurrentCulture)); settingsDirty = false; }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException)
        { Message = Text["SettingsSaveError"] + error.Message; }
    }
    private void ItemChanged(object? sender, PropertyChangedEventArgs e) { if (e.PropertyName == nameof(ImageItem.IncludeInExport)) UpdateCounts(); }
    private void UpdateCounts()
    {
        Notify(nameof(Summary)); Notify(nameof(NoImages)); Notify(nameof(CanRemoveAll)); Notify(nameof(CanRemoveExported));
        UpdatePreviewPosition();
    }

    private void UpdatePreviewPosition()
    {
        Notify(nameof(HasPrevious)); Notify(nameof(HasNext)); Notify(nameof(PreviewPosition));
    }
    public string Summary => string.Format(Text["Count"], Images.Count, Images.Count(i => i.IncludeInExport));
    public bool NoImages => Images.Count == 0;
    public bool CanRemoveAll => IsIdle && Images.Count > 0;
    public bool CanRemoveExported => IsIdle && Images.Any(i => i.IsExported);
    private bool excelExportPending;
    internal bool ExcelExportPending
    {
        get => excelExportPending;
        set { if (Set(ref excelExportPending, value)) Notify(nameof(CanExport)); }
    }
    public bool CanExport => IsIdle && !ExcelExportPending;
    public bool IsBusy
    {
        get => busy;
        private set
        {
            if (!Set(ref busy, value)) return;
            if (value) DropActive = false;
            Notify(nameof(IsIdle)); Notify(nameof(CanExport)); Notify(nameof(CanRemoveAll));
            Notify(nameof(CanRemoveExported)); Notify(nameof(CanApplyCapture));
        }
    }
    public bool DropActive { get => dropActive; set => Set(ref dropActive, value); }
    public bool IsIdle => !IsBusy;
    private enum Page { Home, Settings, ExcelTool, ExcelBatch, Toolbox }
    private Page currentPage;
    private readonly List<Page> history = [];
    public bool SettingsOpen => currentPage == Page.Settings;
    public bool ExcelToolOpen => currentPage == Page.ExcelTool;
    public bool ExcelBatchOpen => currentPage == Page.ExcelBatch;
    public bool ToolboxOpen => currentPage == Page.Toolbox;
    public bool HomeOpen => currentPage == Page.Home;
    public bool CanGoBack => history.Count > 0;
    public void ShowHome() => Navigate(Page.Home);
    public void ShowSettings() => Navigate(Page.Settings);
    public void ShowExcelTool() => Navigate(Page.ExcelTool);
    public void ShowExcelBatch() => Navigate(Page.ExcelBatch);
    public void ShowToolbox() => Navigate(Page.Toolbox);

    public void GoBack()
    {
        if (!CanGoBack) return;
        var previous = history[^1];
        history.RemoveAt(history.Count - 1);
        Navigate(previous, remember: false);
    }

    private void Navigate(Page page, bool remember = true)
    {
        if (page == currentPage) return;
        if (remember)
        {
            if (history.Count == 32) history.RemoveAt(0);
            history.Add(currentPage);
        }
        currentPage = page;
        Notify(nameof(HomeOpen));
        Notify(nameof(SettingsOpen));
        Notify(nameof(ExcelToolOpen));
        Notify(nameof(ExcelBatchOpen));
        Notify(nameof(ToolboxOpen));
        Notify(nameof(CanGoBack));
    }
    public int LanguageIndex
    {
        get => Text.AvailableLanguages.ToList().FindIndex(language => language.Culture == Text.CurrentCulture);
        set
        {
            if (value < 0 || value >= Text.AvailableLanguages.Count) return;
            Text.CurrentCulture = Text.AvailableLanguages[value].Culture;
        }
    }
    public IReadOnlyList<string> Languages => Text.AvailableLanguages.Select(language => language.DisplayName).ToArray();
    public LocalizedOption[] ThemeChoices { get; }
    public LocalizedOption[] SortOrderChoices { get; }
    public LocalizedOption[] GapUnitChoices { get; }
    public LocalizedOption[] CaptureProviderChoices { get; }
    private bool captureBusy, captureRunning;
    private string captureStatusKey = "CaptureStopped";
    public bool CaptureBusy { get => captureBusy; set { if (Set(ref captureBusy, value)) { Notify(nameof(CanApplyCapture)); Notify(nameof(CanStopCapture)); } } }
    public bool CaptureRunning { get => captureRunning; set { if (Set(ref captureRunning, value)) Notify(nameof(CanStopCapture)); } }
    public bool CanApplyCapture => IsIdle && !CaptureBusy;
    public bool CanStopCapture => CaptureRunning || CaptureBusy;
    public string CaptureStatusKey { get => captureStatusKey; set { if (Set(ref captureStatusKey, value)) Notify(nameof(CaptureStatus)); } }
    public string CaptureStatus => Text[CaptureStatusKey];
    public int ThemeIndex
    {
        get => themeIndex;
        set
        {
            if (value is < 0 or > 1) return;
            if (!Set(ref themeIndex, value)) return;
            ApplyTheme(value);
        }
    }
    private static void ApplyTheme(int index)
    {
        if (Avalonia.Application.Current is { } app) app.RequestedThemeVariant = index == 1 ? ThemeVariant.Light : ThemeVariant.Dark;
    }
    public string Message { get => message; set => Set(ref message, value); }
    public double Progress { get => progress; set => Set(ref progress, value); }
    public bool PreviewOpen { get => previewOpen; private set => Set(ref previewOpen, value); }
    public ImageItem? PreviewItem { get => previewItem; private set { if (Set(ref previewItem, value)) UpdatePreviewPosition(); } }
    public Bitmap? PreviewBitmap { get => previewBitmap; private set => Set(ref previewBitmap, value); }
    public bool PreviewLoading { get => previewLoading; private set => Set(ref previewLoading, value); }
    public bool HasPrevious => PreviewItem is { } item && images.IndexOf(item) > 0;
    public bool HasNext => PreviewItem is { } item && images.IndexOf(item) < Images.Count - 1;
    public string PreviewPosition => PreviewItem is { } item ? $"{images.IndexOf(item) + 1} / {images.Count}" : "";
    public ImportedImage[] ExportSelection() => Images.Where(i => i.IncludeInExport).Select(i => i.Image).ToArray();
    internal void MarkExported(IEnumerable<ImportedImage> exported)
    {
        var ids = exported.Select(image => image.Id).ToHashSet(StringComparer.Ordinal);
        foreach (var item in Images)
            item.IsExported = ids.Contains(item.Image.Id);
        Notify(nameof(CanRemoveExported));
    }
    private int CompareImages(ImageItem left, ImageItem right)
    {
        var comparison = Settings.SortOrderIndex switch
        {
            1 => left.FileTimeUtc.CompareTo(right.FileTimeUtc),
            2 => right.FileTimeUtc.CompareTo(left.FileTimeUtc),
            _ => 0
        };
        return comparison != 0 ? comparison : left.ImportOrder.CompareTo(right.ImportOrder);
    }
    internal void AddImages(IReadOnlyList<ImageSource> sources)
    {
        if (sources.Count == 0) return;
        foreach (var source in sources)
        {
            var item = new ImageItem(source, Text, Thumbnails);
            item.PropertyChanged += ItemChanged;
            images.Add(item);
        }
        SortImages();
    }

    public void SortImages()
    {
        images.Sort(CompareImages);
        RebuildRows();
    }

    private void RemoveWhere(Predicate<ImageItem> remove)
    {
        if (IsBusy) return;
        var count = images.RemoveAll(item =>
        {
            if (!remove(item)) return false;
            if (PreviewItem == item) ClosePreview();
            item.PropertyChanged -= ItemChanged;
            Thumbnails.Forget(item);
            return true;
        });
        if (count != 0) RebuildRows();
    }

    public void RemoveAll()
    {
        if (!CanRemoveAll) return;
        RemoveWhere(_ => true);
        Message = Text["WorkspaceCleared"];
    }

    public void Remove(ImageItem item) => RemoveWhere(candidate => candidate == item);
    internal void RemoveExported() => RemoveWhere(item => item.IsExported);
    internal void RemoveThrough(ImageItem item) => RemoveRange(item, true);
    internal void RemoveFrom(ImageItem item) => RemoveRange(item, false);

    private void RemoveRange(ImageItem item, bool through)
    {
        var index = images.IndexOf(item);
        if (index < 0 || IsBusy) return;
        var selected = (through ? images.Take(index + 1) : images.Skip(index)).ToHashSet();
        RemoveWhere(selected.Contains);
    }

    internal int IndexOf(ImageItem item) => images.IndexOf(item);

    public void ClosePreview()
    {
        previewGeneration++;
        PreviewOpen = false; PreviewLoading = false; PreviewItem = null;
        ReleasePreviewBitmap();
    }
    public void Dispose() { FlushSettings(); ClosePreview(); Thumbnails.Dispose(); }
}

public sealed record GalleryRow(ImageItem[] Items, int Columns);
