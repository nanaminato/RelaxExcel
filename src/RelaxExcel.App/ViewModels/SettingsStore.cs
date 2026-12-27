using RelaxExcel.Infrastructure.Windows.Persistence;
using System.Text.Json;
using RelaxExcel.Infrastructure.Windows.Greenshot;

namespace RelaxExcel.App.ViewModels;

public sealed class SettingsStore
{
    private readonly JsonSettingsStore<Snapshot> store;
    public bool RecoveredFromBackup => store.RecoveredFromBackup;
    public SettingsStore(string? path = null) => store = new(path ?? Path.Combine(GreenshotBundle.DefaultStateRoot, "settings.json"), Validate);
    public sealed record Snapshot(SettingsViewModel Settings, CaptureViewModel Capture, int LanguageIndex, int ThemeIndex, int SchemaVersion = 1, string? LanguageCulture = null);
    public Snapshot? Load() => store.Load();
    public void Save(Snapshot snapshot) => store.Save(snapshot);

    private static void Validate(Snapshot snapshot)
    {
        if (snapshot is null || snapshot.Settings is null || snapshot.Capture is null || snapshot.SchemaVersion is < 0 or > 2)
            throw new JsonException("Unsupported or incomplete settings file.");
        foreach (var model in new object[] { snapshot.Settings, snapshot.Capture })
            if (model.GetType().GetProperties().Any(p => p.PropertyType == typeof(string) && p.GetValue(model) is null))
                throw new JsonException("A settings value is missing.");
    }
}
