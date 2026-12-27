using Avalonia;
using Avalonia.Controls;
using Avalonia.Threading;
using Avalonia.VisualTree;
using RelaxExcel.App;

namespace RelaxExcel.App.SmokeTests;

internal static class ResponsiveChecks
{
    internal static void CheckSettings(MainWindow window, TabControl tabs, Action<string> capture)
    {
        var originalSize = window.ClientSize;
        var page = tabs.FindAncestorOfType<UserControl>()!;
        var heading = page.FindControl<TextBlock>("SettingsHeading")!;
        var fields = page.FindControl<Panel>("SizeFields")!;
        window.Width = 2560; window.Height = 1368;
        Dispatcher.UIThread.RunJobs();
        capture("settings-wide.png");
        if (fields.Children.Select(c => c.Bounds.Y).Distinct().Count() != 1)
            throw new Exception("Sizing fields should fit on a single row on wide screens");
        for (var i = 0; i < tabs.ItemCount; i++)
        {
            tabs.SelectedIndex = i;
            Dispatcher.UIThread.RunJobs();
            var cards = tabs.GetVisualDescendants().OfType<Border>()
                .Where(b => b.Classes.Contains("settingsGroup") && b.IsEffectivelyVisible).ToArray();
            if (cards.Length == 0 || Math.Abs(cards.Min(b => b.TranslatePoint(default, heading)!.Value.X)) > 2 ||
                cards.Max(b => b.TranslatePoint(default, heading)!.Value.X + b.Bounds.Width) > 921 ||
                heading.TranslatePoint(default, page)!.Value.X > 30)
                throw new Exception($"Settings tab {i} is not aligned with the left page margin: {tabs.Bounds}");
        }
        tabs.SelectedIndex = 0;
        window.Width = 640; window.Height = 480;
        Dispatcher.UIThread.RunJobs();
        capture("settings-sizing-minimum.png");
        var scroll = fields.FindAncestorOfType<ScrollViewer>()!;
        if (fields.Children.Select(c => c.Bounds.Y).Distinct().Count() != 2 ||
            scroll.ScrollBarMaximum.Y <= 0 || scroll.Extent.Width > scroll.Viewport.Width + 1)
            throw new Exception("Sizing settings must reflow into two rows and scroll vertically");
        window.Width = originalSize.Width; window.Height = originalSize.Height;
        Dispatcher.UIThread.RunJobs();
    }

    internal static void CheckTool(MainWindow window, ScrollViewer scroll, Action<string> capture, string name)
    {
        window.Width = 640; window.Height = 480;
        Dispatcher.UIThread.RunJobs();
        capture(name + "-minimum.png");
        var results = scroll.GetVisualDescendants().OfType<Border>().Single(b => b.Classes.Contains("toolResults"));
        if (scroll.ScrollBarMaximum.Y <= 0 || results.Bounds.Width < 480 || results.Bounds.Height < 240)
            throw new Exception($"Missing stacked results for {name}: {results.Bounds}, {scroll.Extent}");
        var page = scroll.FindAncestorOfType<UserControl>()!;
        var down = page.FindControl<Button>("GoToResults")!;
        var up = page.FindControl<Button>("GoToInputs")!;
        if (!down.IsEffectivelyVisible || !down.IsEffectivelyEnabled || !up.IsEffectivelyVisible)
            throw new Exception($"Missing navigation for {name}");
        down.Command!.Execute(null);
        Dispatcher.UIThread.RunJobs();
        capture(name + "-minimum-results.png");
        if (results.TranslatePoint(default, scroll)!.Value.Y > 20)
            throw new Exception($"Cannot reach {name} results at minimum size");
        up.Command!.Execute(null);
        Dispatcher.UIThread.RunJobs();
        if (scroll.Offset.Y != 0) throw new Exception($"Cannot return to {name} inputs");
        down.Command.Execute(null);
        Dispatcher.UIThread.RunJobs();
        window.Width = 1000; window.Height = 680;
        Dispatcher.UIThread.RunJobs();
        if (up.IsEffectivelyVisible || scroll.Offset.Y != 0 || results.TranslatePoint(default, scroll)!.Value.X < 350)
            throw new Exception($"Failed to restore {name} columns");
    }
}
