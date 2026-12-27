using RelaxExcel.Application.Abstractions;
using RelaxExcel.Application.FileMonitoring;

namespace RelaxExcel.Application.Services;

public sealed class CaptureService(Func<ICaptureProvider> createProvider) : IAsyncDisposable
{
    private CaptureFolderMonitor? monitor;
    private ICaptureProvider? provider;
    public int? ProcessId => provider?.OwnedProcessId;
    public bool Running => monitor != null;

    public async Task StartAsync(CaptureOptions options, string stateRoot,
        Func<string, CancellationToken, Task<bool>> import, Action<Exception> error,
        Action exited, CancellationToken token)
    {
        if (Running) throw new InvalidOperationException("Stop capture before switching providers.");
        if (options.Provider == CaptureProviderKind.Off) return;
        token.ThrowIfCancellationRequested();
        monitor = await Task.Run(() => new CaptureFolderMonitor(options.Folder, import, error), token);
        try
        {
            token.ThrowIfCancellationRequested();
            if (options.Provider == CaptureProviderKind.Greenshot)
            {
                provider = createProvider();
                provider.UnexpectedExit += exited;
                await provider.StartAsync(options, stateRoot, token);
                token.ThrowIfCancellationRequested();
            }
        }
        catch { await DisposeAsync(); throw; }
    }

    public async ValueTask DisposeAsync()
    {
        var stopping = monitor;
        var owned = provider;
        monitor = null;
        provider = null;
        try { if (stopping != null) await stopping.DisposeAsync(); }
        finally { if (owned != null) await owned.DisposeAsync(); }
    }
}
