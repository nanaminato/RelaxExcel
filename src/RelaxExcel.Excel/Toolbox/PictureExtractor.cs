using System.Xml;
using RelaxExcel.Excel.Packaging;

namespace RelaxExcel.Excel.Toolbox;

public sealed record PictureSheet(string Name, int Count, int Skipped);
public sealed record ExtractedPictures(string Directory, string[] Files, int Skipped);

public static class PictureExtractor
{
    private sealed record Source(WorkbookSheet Sheet, List<string> Parts, int Skipped);
    private static readonly HashSet<string> Formats = new(StringComparer.OrdinalIgnoreCase)
        { ".png", ".jpeg", ".jpg", ".gif", ".bmp", ".tif", ".tiff", ".emf", ".wmf", ".svg", ".webp", ".jfif" };

    public static PictureSheet[] Inspect(string path, CancellationToken token = default)
    {
        using var package = new OoxmlPackage(path);
        return Read(package, null, token).Select(s => new PictureSheet(s.Sheet.Name, s.Parts.Count, s.Skipped)).ToArray();
    }

    public static async Task<ExtractedPictures> ExtractAsync(string path, string folder, string? sheetName = null,
        IProgress<double>? progress = null, CancellationToken token = default)
    {
        using var package = new OoxmlPackage(path);
        var sources = Read(package, sheetName, token).ToArray();
        int count = sources.Sum(s => s.Parts.Count);
        int skipped = sources.Sum(s => s.Skipped);
        if (count == 0) return new("", [], skipped);
        var root = Path.GetFullPath(folder);
        var stem = Path.Combine(root, Path.GetFileNameWithoutExtension(path) + "-images");
        string output = stem;
        for (int i = 2; Path.Exists(output); i++) output = $"{stem}-{i}";
        var staging = Path.Combine(root, $".relaxexcel-{Guid.NewGuid():N}");
        Directory.CreateDirectory(staging);
        var files = new List<string>();
        try
        {
            foreach (var (index, source) in sources.Index())
            {
                if (source.Parts.Count == 0) continue;
                // The numeric prefix keeps reserved Windows names and colliding sanitized names distinct.
                string safe = string.Concat(source.Sheet.Name.Take(64).Select(c =>
                    Path.GetInvalidFileNameChars().Contains(c) || c is '/' or '\\' ? '_' : c)).TrimEnd(' ', '.');
                string directory = $"{index + 1:000}-{safe}";
                Directory.CreateDirectory(Path.Combine(staging, directory));
                foreach (var (j, part) in source.Parts.Index())
                {
                    token.ThrowIfCancellationRequested();
                    string relative = Path.Combine(directory, $"{j + 1:000}{Path.GetExtension(part).ToLowerInvariant()}");
                    using var input = package.OpenPart(part);
                    await using var file = new FileStream(Path.Combine(staging, relative), FileMode.CreateNew, FileAccess.Write);
                    await input.CopyToAsync(file, token).ConfigureAwait(false);
                    files.Add(Path.Combine(output, relative));
                    progress?.Report((double)files.Count / count);
                }
            }
            token.ThrowIfCancellationRequested();
            Directory.Move(staging, output);
            return new(output, files.ToArray(), skipped);
        }
        finally
        {
            if (Directory.Exists(staging)) Directory.Delete(staging, recursive: true);
        }
    }

    private static IEnumerable<Source> Read(OoxmlPackage package, string? name, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        foreach (var sheet in WorkbookStructure.ReadSheets(package).Where(s => s.IsWorksheet && (name == null || s.Name == name)))
        {
            token.ThrowIfCancellationRequested();
            var parts = new List<string>();
            int skipped = 0;
            var drawings = Relationships(package, sheet.PartName, "drawing");
            if (drawings.Count == 0)
            {
                yield return new(sheet, parts, 0);
                continue;
            }
            foreach (var id in DrawingIds(package, sheet.PartName, token))
            {
                if (!drawings.TryGetValue(id, out var part)) { skipped++; continue; }
                var images = Relationships(package, part, "image");
                foreach (var picture in package.ReadXml(part).Descendants().Where(e => e.Name.LocalName == "pic"))
                {
                    token.ThrowIfCancellationRequested();
                    var blip = picture.Descendants().FirstOrDefault(e => e.Name.LocalName == "blip");
                    var embed = OoxmlXml.Attribute(blip, "embed");
                    if (embed != null && images.TryGetValue(embed, out var image) &&
                        Formats.Contains(Path.GetExtension(image)) && package.Find(image) != null)
                        parts.Add(image);
                    else skipped++;
                }
            }
            yield return new(sheet, parts, skipped);
        }
    }

    private static IEnumerable<string> DrawingIds(OoxmlPackage package, string part, CancellationToken token)
    {
        // Skip large cell tables without building a worksheet DOM.
        using var stream = package.OpenPart(part);
        using var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
        while (reader.Read())
        {
            token.ThrowIfCancellationRequested();
            if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "drawing") continue;
            while (reader.MoveToNextAttribute())
                if (reader.LocalName == "id") yield return reader.Value;
        }
    }

    private static Dictionary<string, string> Relationships(OoxmlPackage package, string part, string kind)
    {
        int last = part.LastIndexOf('/') + 1;
        var document = package.TryReadXml(part[..last] + "_rels/" + part[last..] + ".rels");
        var result = new Dictionary<string, string>();
        if (document?.Root == null) return result;
        var basis = new Uri("https://package.invalid/" + part);
        foreach (var rel in document.Root.Elements())
        {
            if ((string?)rel.Attribute("TargetMode") == "External" ||
                (string?)rel.Attribute("Id") is not { } id || (string?)rel.Attribute("Target") is not { } target ||
                (string?)rel.Attribute("Type") is not { } type || !type.EndsWith("/" + kind, StringComparison.Ordinal) ||
                !Uri.TryCreate(basis, target, out var resolved) || resolved.Host != basis.Host) continue;
            result[id] = Uri.UnescapeDataString(resolved.AbsolutePath.TrimStart('/'));
        }
        return result;
    }
}
