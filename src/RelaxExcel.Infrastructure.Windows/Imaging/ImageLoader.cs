using System.Runtime.InteropServices;
using RelaxExcel.Core.Imaging;

namespace RelaxExcel.Infrastructure.Windows.Imaging;

// Windows Imaging Component reads frame size and DPI without allocating a full pixel buffer.
// The decoder and frame remain on the same import worker and never escape this call.
public static class ImageLoader
{
    private static readonly Type FactoryType = Type.GetTypeFromCLSID(new Guid("cacaf262-9370-4615-a13b-9f5539da4c0a"), true)!;

    public static ImageMetadata ReadMetadata(string path)
    {
        var factory = (IFactory)Activator.CreateInstance(FactoryType)!;
        IDecoder? decoder = null;
        IFrame? frame = null;
        try
        {
            factory.CreateDecoderFromFilename(Path.GetFullPath(path), IntPtr.Zero, 0x80000000, 0, out decoder);
            decoder.GetFrame(0, out frame);
            frame.GetSize(out var width, out var height);
            frame.GetResolution(out var x, out var y);
            if (width == 0 || height == 0) throw new InvalidDataException("Empty image frame.");
            return new ImageMetadata(checked((int)width), checked((int)height), x, y);
        }
        finally
        {
            if (frame != null) Marshal.ReleaseComObject(frame);
            if (decoder != null) Marshal.ReleaseComObject(decoder);
            Marshal.ReleaseComObject(factory);
        }
    }

    // Prefixes of the interfaces in wincodec.h. Keep unused slots in native vtable order.
    [ComImport, Guid("ec5ec8a9-c395-4314-9c77-54d7a935ff70"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IFactory
    {
        void CreateDecoderFromFilename([MarshalAs(UnmanagedType.LPWStr)] string fileName,
            IntPtr vendor, uint access, uint metadataOptions, out IDecoder decoder);
    }

    [ComImport, Guid("9edde9e7-8dee-47ea-99df-e6faf2ed44bf"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IDecoder
    {
        void QueryCapability();
        void Initialize();
        void GetContainerFormat();
        void GetDecoderInfo();
        void CopyPalette();
        void GetMetadataQueryReader();
        void GetPreview();
        void GetColorContexts();
        void GetThumbnail();
        void GetFrameCount();
        void GetFrame(uint index, out IFrame frame);
    }

    [ComImport, Guid("3b16811b-6a43-4ec9-a813-3d930c13b940"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IFrame
    {
        void GetSize(out uint width, out uint height);
        void GetPixelFormat();
        void GetResolution(out double x, out double y);
    }
}
