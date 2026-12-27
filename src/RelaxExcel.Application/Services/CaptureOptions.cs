using RelaxExcel.Core.Capture;

namespace RelaxExcel.Application.Services;

public enum CaptureProviderKind { Off, Folder, Greenshot }
public sealed record CaptureOptions(CaptureProviderKind Provider, string Folder,
    CaptureShortcut RegionKey, CaptureShortcut WindowKey, CaptureShortcut FullscreenKey,
    string Language);
