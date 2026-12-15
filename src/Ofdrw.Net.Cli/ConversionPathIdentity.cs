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
        var decomposedLength = Path.IsPathRooted(path)
            ? path.Length
            : checked(Directory.GetCurrentDirectory().Length + 1 + path.Length);
        budget?.Decompose(decomposedLength, token);

        // Normalize the caller-supplied path first so top-level '..' semantics match FileStream and AtomicOutput,
        // while keeping link-before-'..' evaluation inside symlink targets inside ResolveComponents.
        var absolute = Path.GetFullPath(path);
        var root = Path.GetPathRoot(absolute)!;
        var totalHops = 0;
        return ResolveComponents(root, absolute[root.Length..], new HashSet<string>(PathComparer), ref totalHops, budget, token);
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
                    var targetRoot = Path.GetPathRoot(target)!;
                    var rootForRecursion = OperatingSystem.IsWindows()
                        && targetRoot.Length == 1
                        && (targetRoot[0] == Path.DirectorySeparatorChar || targetRoot[0] == Path.AltDirectorySeparatorChar)
                        ? (Path.GetPathRoot(current) ?? targetRoot)
                        : targetRoot;
                    current = ResolveComponents(rootForRecursion, target[targetRoot.Length..], activeLinks, ref totalHops, budget, token);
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
