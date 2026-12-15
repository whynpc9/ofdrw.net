using System;
using System.IO;
using System.Linq;
using Ofdrw.Net.Core.IO;

namespace Ofdrw.Net.Signatures.Internal;

/// <summary>
/// Single canonical package-path admission and ambiguity policy shared by OFD signature
/// creation, dependency selection, stamp placement, and verification.
/// </summary>
internal static class OfdSignaturePackagePaths
{
    /// <summary>
    /// Returns the directory prefix of a normalized entry path with a trailing slash,
    /// or <see cref="string.Empty"/> when the entry sits at the package root.
    /// </summary>
    internal static string GetDirectoryPrefix(string entryPath)
    {
        var dir = OfdPackagePath.GetDirectory(entryPath);
        return dir.Length == 0 ? string.Empty : dir + "/";
    }

    /// <summary>
    /// Resolves a relative-or-root package reference (such as <c>DocRoot</c>, <c>Signatures</c>,
    /// <c>Signature/@BaseLoc</c>, <c>SignedValue</c>, or <c>Page/@BaseLoc</c>) against
    /// <paramref name="containingEntry"/> and checks whether the package contains both the
    /// literal lookup path and a distinct canonical entry.
    /// </summary>
    internal static bool TryResolveLocation(
        string containingEntry,
        string? rawReference,
        Func<string, bool> containsEntry,
        out string resolved,
        out bool isAmbiguous)
    {
        resolved = string.Empty;
        isAmbiguous = false;
        if (string.IsNullOrWhiteSpace(rawReference)) return false;

        // Preserve leading/trailing whitespace literally to match OfdReader's untrimmed resolution.
        if (!OfdPackagePath.TryResolve(containingEntry, rawReference!, out resolved) || resolved.Length == 0)
        {
            resolved = string.Empty;
            return false;
        }

        var slashRef = rawReference!.Replace('\\', '/');
        var literalPath = slashRef.StartsWith("/", StringComparison.Ordinal)
            ? slashRef.TrimStart('/')
            : GetDirectoryPrefix(containingEntry) + slashRef;

        isAmbiguous = HasConflictingEntry(literalPath, resolved, containsEntry);
        return !isAmbiguous;
    }

    /// <summary>
    /// Resolves a relative-or-root package location or throws <see cref="InvalidDataException"/>
    /// when empty, root-escaping, or ambiguous.
    /// </summary>
    internal static string ResolveLocationOrThrow(
        string containingEntry,
        string? rawReference,
        Func<string, bool> containsEntry,
        string errorMessage)
    {
        if (!TryResolveLocation(containingEntry, rawReference, containsEntry, out var resolved, out _))
            throw new InvalidDataException(errorMessage);
        return resolved;
    }

    /// <summary>
    /// Resolves a <c>SignedInfo/References/Reference/@FileRef</c> path, which is always
    /// anchored at the package root and forbids any <c>..</c> parent segment.
    /// </summary>
    internal static bool TryResolveRootFileRef(
        string? rawFileRef,
        Func<string, bool> containsEntry,
        out string resolved,
        out bool isUnsafe,
        out bool isAmbiguous)
    {
        var value = rawFileRef ?? string.Empty;
        var literalPath = value.Replace('\\', '/').TrimStart('/');
        isAmbiguous = false;
        if (literalPath.Split('/').Any(segment => segment == "..") ||
            !OfdPackagePath.TryResolve(string.Empty, value, out resolved))
        {
            resolved = string.Empty;
            isUnsafe = true;
            return false;
        }

        isUnsafe = false;
        isAmbiguous = resolved.Length > 0 && HasConflictingEntry(literalPath, resolved, containsEntry);
        return !isAmbiguous;
    }

    private static bool HasConflictingEntry(string literalPath, string resolvedPath, Func<string, bool> containsEntry) =>
        !string.Equals(literalPath, resolvedPath, StringComparison.OrdinalIgnoreCase) &&
        containsEntry(literalPath) &&
        containsEntry(resolvedPath);
}
