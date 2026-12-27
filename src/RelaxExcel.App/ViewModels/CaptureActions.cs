using Avalonia.Threading;
using RelaxExcel.Infrastructure.Windows.Greenshot;

namespace RelaxExcel.App.ViewModels;

internal sealed class CaptureActions
{
    private readonly WorkspaceViewModel workspace;
    private readonly WorkspaceActions actions;
    private readonly OperationCoordinator lifecycle = new();
    private readonly CaptureService service = new(() => new GreenshotProvider());
    private int generation;
    internal string CaptureStateRoot { get; set; } = GreenshotBundle.DefaultStateRoot;
    internal int? GreenshotProcessId => service.ProcessId;
    internal bool Active => workspace.CaptureBusy || service.Running;

    internal CaptureActions(WorkspaceViewModel workspace, WorkspaceActions actions)
    {
        this.workspace = workspace;
        this.actions = actions;
        lifecycle.BusyChanged += busy => workspace.CaptureBusy = busy;
    }

    internal async Task ApplyCaptureAsync()
    {
        if (!workspace.CanApplyCapture || workspace.Closing) return;
        CaptureOptions options;
        try
        {
            if (workspace.Capture.IsGreenshot && GreenshotProvider.ReadOutputFolder(CaptureStateRoot) is { } folder)
                workspace.Capture.Folder = folder;
            options = workspace.Capture.CreateOptions(workspace.Text);
        }
        catch (Exception error) { workspace.Message = workspace.Text["CaptureError"] + error.Message; return; }

        using var startup = lifecycle.Begin(OperationKind.CaptureStartup);
        try
        {
            await StopCoreAsync();
            if (options.Provider == CaptureProviderKind.Off) { workspace.Message = workspace.CaptureStatus; return; }
            workspace.CaptureStatusKey = "CaptureStarting";
            var current = generation;
            await service.StartAsync(options, CaptureStateRoot, ImportCapturedAsync,
                error => Dispatcher.UIThread.Post(() =>
                {
                    if (!workspace.Closing && current == generation)
                        workspace.Message = workspace.Text["CaptureError"] + error.Message;
                }),
                () => Dispatcher.UIThread.Post(async () =>
                {
                    if (workspace.Closing || current != generation) return;
                    await StopCaptureAsync();
                    workspace.Message = workspace.Text["CaptureGreenshotExited"];
                }), startup.Token);
            workspace.CaptureRunning = true;
            workspace.CaptureStatusKey = options.Provider == CaptureProviderKind.Greenshot ? "CaptureGreenshotRunning" : "CaptureFolderRunning";
            workspace.Message = workspace.CaptureStatus + " · " + options.Folder;
        }
        catch (OperationCanceledException) { Stopped(); workspace.Message = workspace.CaptureStatus; }
        catch (Exception error)
        {
            Stopped();
            workspace.Message = workspace.Text["CaptureError"] +
                (error is GreenshotAlreadyRunningException ? workspace.Text["CaptureOtherInstance"] : error.Message);
        }
    }

    internal async Task StopCaptureAsync()
    {
        if (lifecycle.Active != null)
        {
            lifecycle.Cancel();
            await lifecycle.WhenIdle;
            if (!service.Running) return;
        }
        using var stopping = lifecycle.Begin(OperationKind.CaptureStop);
        try { await StopCoreAsync(); workspace.Message = workspace.CaptureStatus; }
        catch (Exception error) { workspace.Message = workspace.Text["CaptureError"] + error.Message; }
    }

    private async Task StopCoreAsync()
    {
        generation++;
        try { await service.DisposeAsync(); }
        finally { Stopped(); }
    }

    private void Stopped()
    {
        workspace.CaptureRunning = false;
        workspace.CaptureStatusKey = "CaptureStopped";
    }

    private async Task<bool> ImportCapturedAsync(string path, CancellationToken token) =>
        await Dispatcher.UIThread.InvokeAsync(async () =>
        {
            while (workspace.IsBusy) await workspace.Operations.WhenIdle.WaitAsync(token);
            token.ThrowIfCancellationRequested();
            return await actions.ImportPathsAsync([path], token);
        });
}
