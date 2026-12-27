using System.Text.Json;

namespace RelaxExcel.Infrastructure.Windows.Persistence;

public sealed class JsonSettingsStore<T>(string path, Action<T> validate) where T : class
{
    public bool RecoveredFromBackup { get; private set; }

    private T Read(string file)
    {
        var snapshot = JsonSerializer.Deserialize<T>(File.ReadAllText(file))
            ?? throw new JsonException("Empty settings file.");
        validate(snapshot);
        return snapshot;
    }

    public T? Load()
    {
        RecoveredFromBackup = false;
        if (!File.Exists(path) && !File.Exists(path + ".bak")) return null;
        try { return Read(path); }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException or JsonException)
        {
            var restored = Read(path + ".bak");
            RecoveredFromBackup = true;
            return restored;
        }
    }
    public void Save(T snapshot)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(path))!);
        var temporary = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            File.WriteAllText(temporary, JsonSerializer.Serialize(snapshot, new JsonSerializerOptions { WriteIndented = true }));
            if (File.Exists(path))
            {
                try { Read(path); File.Copy(path, path + ".bak", true); }
                catch (JsonException) { /* Preserve the last healthy backup. */ }
            }
            File.Move(temporary, path, true);
        }
        finally { File.Delete(temporary); }
    }
}
