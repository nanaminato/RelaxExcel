using Avalonia;
using Avalonia.Controls;
using Avalonia.Interactivity;

namespace RelaxExcel.App.Views;

internal static class PageInitialization
{
    // Keep the page instance and its bindings after the first visit, including when navigating back.
    internal static void OnFirstShow(this UserControl page, Action initialize)
    {
        page.Loaded += Loaded;
        page.PropertyChanged += VisibilityChanged;

        void Loaded(object? sender, RoutedEventArgs e) => TryInitialize();
        void VisibilityChanged(object? sender, AvaloniaPropertyChangedEventArgs e)
        {
            if (e.Property == Visual.IsVisibleProperty) TryInitialize();
        }
        void TryInitialize()
        {
            if (!page.IsVisible) return;
            page.Loaded -= Loaded;
            page.PropertyChanged -= VisibilityChanged;
            initialize();
        }
    }
}
