using Avalonia.Controls;
using Avalonia.Interactivity;

namespace RelaxExcel.App;

public sealed partial class MainWindow
{
    private bool closeApproved;

    private void CaptureSettingsClicked(object? sender, RoutedEventArgs e)
    { Workspace.ShowSettings(); SettingsPage.OpenCapturePage(); }
    private async void ApplyCaptureRequested(object? sender, EventArgs e) => await CaptureActions.ApplyCaptureAsync();
    private async void StopCaptureRequested(object? sender, EventArgs e) => await CaptureActions.StopCaptureAsync();

    private async void WindowClosing(object? sender, WindowClosingEventArgs e)
    {
        if (closeApproved) return;
        if (Workspace.Closing) { e.Cancel = true; return; }
        Workspace.Closing = true;
        if (Workspace.IsIdle && !CaptureActions.Active) return;
        e.Cancel = true;
        IsEnabled = false;
        Workspace.Operations.Cancel();
        await CaptureActions.StopCaptureAsync();
        await Workspace.Operations.WhenIdle;
        closeApproved = true;
        Close();
    }
}
