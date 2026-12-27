namespace RelaxExcel.Excel.Packaging;

internal sealed class OutputAlreadyExistsException(string path, IOException cause)
    : IOException($"Output already exists: {path}", cause);

// Keep the staging file on the destination volume. The move is the commit point.
internal sealed class WorkbookPublisher : IDisposable
{
    private readonly string destination;
    private readonly bool overwrite;
    public string TemporaryPath { get; }

    public WorkbookPublisher(string input, string output, bool overwrite) : this(output, overwrite)
    {
        if (string.Equals(input, output, StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("The optimized copy must be written to a different file; the original workbook is never overwritten.");
        if (!string.Equals(Path.GetExtension(input), Path.GetExtension(output), StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("The optimized copy must keep the input workbook's extension so its package type stays valid.");
    }

    internal WorkbookPublisher(string output, bool overwrite)
    {
        if (Directory.Exists(output)) throw new ArgumentException("The output path is a folder, not a workbook.", nameof(output));
        var directory = Path.GetDirectoryName(output);
        if (string.IsNullOrEmpty(directory) || !Directory.Exists(directory))
            throw new DirectoryNotFoundException("The output folder does not exist.");
        destination = output;
        this.overwrite = overwrite;
        TemporaryPath = Path.Combine(directory, $".{Path.GetFileNameWithoutExtension(output)}.{Guid.NewGuid():N}.partial");
    }

    public void Publish(CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        try { File.Move(TemporaryPath, destination, overwrite); }
        catch (IOException error) when (!overwrite && File.Exists(destination))
        { throw new OutputAlreadyExistsException(destination, error); }
    }

    public void Dispose()
    {
        try { File.Delete(TemporaryPath); }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }
}
