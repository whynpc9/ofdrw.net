using Ofdrw.Net.Converter.Pdf.Geometry;

internal static class ConversionPathIdentity
{
    private const int MaxActiveLinkDepth = 64;
    private const int MaxTotalLinkHops = 40;

    private static readonly StringComparer PathComparer = OperatingSystem.IsWindows() || OperatingSystem.IsMacOS()
        ? StringComparer.OrdinalIgnoreCase : StringComparer.Ordinal;

    internal static void RequireDifferentPaths(string inputPath, string outputPath)
    {
        if (PathComparer.Equals(ResolveCanonicalPath(inputPath), ResolveCanonicalPath(outputPath)))
            throw new ArgumentException("Conversion input and output must use different paths.");
    }

    internal static string ResolveCanonicalPath(string path, OfdPrivateGeometryFactory.OwnedPathBudget? budget = null,
        CancellationToken token = default)
    {
        token.ThrowIfCancellationRequested();
        if (string.IsNullOrEmpty(path)) _ = Path.GetFullPath(path);
        if (OperatingSystem.IsWindows())
        {
            budget?.Decompose(path.Length, token);
            return Path.GetFullPath(path);
        }

        // Anchor relative POSIX paths before walking components so '..' after a directory
        // symlink resolves against the symlink target rather than being collapsed lexically first.
        var anchored = Path.IsPathRooted(path) ? path : Path.Combine(Directory.GetCurrentDirectory(), path);
        budget?.Decompose(anchored.Length, token);
        if (Path.GetPathRoot(anchored) is not { Length: > 0 } root)
            return Path.GetFullPath(anchored);

        var totalHops = 0;
        return ResolveComponents(root, anchored[root.Length..], new HashSet<string>(PathComparer), ref totalHops, budget, token);
    }

    private static string ResolveComponents(string current, string relative, HashSet<string> activeLinks,
        ref int totalHops, OfdPrivateGeometryFactory.OwnedPathBudget? budget, CancellationToken token)
    {
        var components = relative.Split([Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar], StringSplitOptions.RemoveEmptyEntries);
        for (var index = 0; index < components.Length; index++)
        {
            token.ThrowIfCancellationRequested();
            budget?.Lookup(current.Length + components[index].Length, totalHops, token);
            if (components[index] == ".") continue;
            if (components[index] == "..")
            {
                current = Path.GetDirectoryName(current) ?? current;
                continue;
            }

            var parent = current;
            current = Path.Combine(parent, components[index]);
            FileSystemInfo entry = index == components.Length - 1 ? new FileInfo(current) : new DirectoryInfo(current);
            var target = entry.LinkTarget;
            if (target is null) continue; // Keep missing output leaves, resolving their existing ancestors.
            if (activeLinks.Count >= MaxActiveLinkDepth || totalHops >= MaxTotalLinkHops || !activeLinks.Add(current))
                throw new IOException("Conversion path contains a link cycle or too many links.");
            budget?.AdmitLink(current, token);
            totalHops++;
            var link = current;
            try
            {
                if (Path.IsPathRooted(target))
                {
                    var root = Path.GetPathRoot(target)!;
                    current = ResolveComponents(root, target[root.Length..], activeLinks, ref totalHops, budget, token);
                }
                else
                {
                    // Resolve each target component before '..'; lexical normalization would
                    // lose the identity of a preceding directory symlink.
                    current = ResolveComponents(parent, target, activeLinks, ref totalHops, budget, token);
                }
            }
            finally { activeLinks.Remove(link); }
        }
        return current;
    }
}
