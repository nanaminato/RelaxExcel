using Avalonia.Media.Imaging;

namespace RelaxExcel.App.ViewModels;

// UI-thread LRU. Only offscreen entries are evictable, so a visible Image never uses a disposed bitmap.
internal sealed class ThumbnailCache : IDisposable
{
    private const int Capacity = 64;
    private readonly Dictionary<ImageItem, Entry> entries = [];
    private readonly LinkedList<ImageItem> unused = [];
    private readonly SemaphoreSlim decoders = new(2);
    private bool disposed;
    internal int Count => entries.Count;

    private sealed class Entry
    {
        public int Users;
        public Bitmap? Bitmap;
        public LinkedListNode<ImageItem>? Node;
        public Task<Bitmap?>? Loading;
        public CancellationTokenSource Cancellation { get; } = new();
    }

    public Task<Bitmap?> AcquireAsync(ImageItem item)
    {
        if (disposed) return Task.FromResult<Bitmap?>(null);
        if (!entries.TryGetValue(item, out var entry)) entries.Add(item, entry = new());
        if (entry.Node != null) { unused.Remove(entry.Node); entry.Node = null; }
        entry.Users++;
        Trim();
        return entry.Loading ??= LoadAsync(item, entry);
    }

    private async Task<Bitmap?> LoadAsync(ImageItem item, Entry entry)
    {
        var token = entry.Cancellation.Token;
        try
        {
            await decoders.WaitAsync(token);
            try
            {
                var bitmap = await Task.Run(() =>
                {
                    var m = item.Image.Metadata;
                    var width = Math.Max(1, (int)Math.Min(m.PixelWidth, Math.Min(480, 300d * m.PixelWidth / m.PixelHeight)));
                    using var stream = File.OpenRead(item.Image.Path);
                    return Bitmap.DecodeToWidth(stream, width);
                }, token);
                if (token.IsCancellationRequested) { bitmap.Dispose(); return null; }
                return entry.Bitmap = bitmap;
            }
            finally { decoders.Release(); }
        }
        catch (OperationCanceledException) when (token.IsCancellationRequested) { return null; }
        catch (Exception error)
        {
            if (!token.IsCancellationRequested) Failed?.Invoke(error);
            return null;
        }
    }

    public event Action<Exception>? Failed;

    public void Release(ImageItem item)
    {
        if (!entries.TryGetValue(item, out var entry) || --entry.Users != 0) return;
        if (entry.Bitmap == null) { Forget(item); return; }
        entry.Node = unused.AddFirst(item);
        Trim();
    }

    private void Trim()
    {
        while (entries.Count > Capacity && unused.Last != null) Forget(unused.Last.Value);
    }

    public void Forget(ImageItem item)
    {
        if (!entries.Remove(item, out var entry)) return;
        if (entry.Node != null) unused.Remove(entry.Node);
        entry.Cancellation.Cancel();
        entry.Cancellation.Dispose();
        entry.Bitmap?.Dispose();
    }

    public void Dispose()
    {
        disposed = true;
        foreach (var item in entries.Keys.ToArray()) Forget(item);
    }
}
