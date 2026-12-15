using System;
using Ofdrw.Net.Core.IO;
using Ofdrw.Net.Core.Models;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Xml.Linq;
using Ofdrw.Net.Signatures.Internal;

namespace Ofdrw.Net.Signatures.Signing;

internal static class OfdSignatureFileSelection
{
    internal static (string[] Protected, string[] Unprotected) Select(
        IReadOnlyDictionary<string, byte[]> entries,
        XDocument ofd,
        string signaturesPath,
        string newSignaturePath,
        string? newSealPath,
        OfdSignatureOptions options,
        CancellationToken cancellationToken)
    {
        var required = options.ProtectFile is null && options.ProtectSignatureList
            ? null
            : FindRequiredFiles(entries, ofd, signaturesPath, newSignaturePath, newSealPath, cancellationToken);
        var selected = new List<string>();
        var omitted = new List<string>();
        foreach (var path in entries.Keys.OrderBy(x => x, StringComparer.Ordinal))
        {
            cancellationToken.ThrowIfCancellationRequested();
            var isList = string.Equals(path, signaturesPath, StringComparison.OrdinalIgnoreCase);
            var include = !isList || options.ProtectSignatureList;
            if (include && options.ProtectFile is not null)
            {
                include = options.ProtectFile("/" + path);
                if (!include && isList)
                    throw new InvalidDataException("ProtectSignatureList requires /" + path);
            }
            if (!include && required is not null && required.Contains(path))
                throw new InvalidDataException("Signature selection omits required document entry: /" + path);
            (include ? selected : omitted).Add(path);
        }
        if (selected.Count == 0)
            throw new InvalidDataException("Signature selection contains no package entries.");
        return (selected.ToArray(), omitted.ToArray());
    }

    private static HashSet<string> FindRequiredFiles(
        IReadOnlyDictionary<string, byte[]> entries, XDocument ofd,
        string signaturesPath, string newSignaturePath, string? newSealPath,
        CancellationToken cancellationToken)
    {
        var required = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "OFD.xml" };
        if (newSealPath is not null) required.Add(newSealPath);
        var documentPaths = ofd.Descendants().Where(e => e.Name.LocalName == "DocRoot")
            .Select(e => OfdSignaturePackagePaths.ResolveLocationOrThrow(
                "OFD.xml", e.Value, entries.ContainsKey,
                "Cannot prove scope for invalid or ambiguous DocRoot."))
            .ToArray();
        if (documentPaths.Length == 0)
            throw new InvalidDataException("OFD.xml has no DocRoot for scope validation.");
        foreach (var path in documentPaths)
        {
            if (path.Length == 0 || !entries.ContainsKey(path))
                throw new InvalidDataException("Cannot prove scope for missing DocRoot: /" + path);
            required.Add(path);
        }
        var directories = documentPaths
            .Select(OfdSignaturePackagePaths.GetDirectoryPrefix).ToArray();
        var mutableAnnotations = FindMutableAnnotations(entries, documentPaths, cancellationToken);
        var mutableSignatureFiles = FindDeclaredSignatureFiles(entries, signaturesPath, newSignaturePath, cancellationToken);
        mutableSignatureFiles.Add(signaturesPath);
        foreach (var entry in entries)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var path = entry.Key;
            if (!mutableAnnotations.Contains(path) && !mutableSignatureFiles.Contains(path) &&
                (OfdSignatureXml.IsXmlCandidate(path, entry.Value, cancellationToken) || directories.Any(dir =>
                     path.StartsWith(dir, StringComparison.OrdinalIgnoreCase))))
                required.Add(path);
        }

        // External shared resources may sit outside a DocBody directory. A path
        // explicitly named by any non-signature XML also remains protected.
        var xmlPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "OFD.xml" };
        xmlPaths.UnionWith(documentPaths);
        xmlPaths.UnionWith(mutableAnnotations);
        var pending = new Queue<string>(xmlPaths.OrderBy(path => path, StringComparer.Ordinal));
        while (pending.Count > 0)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var path = pending.Dequeue();
            var bytes = entries[path];
            var document = OfdSignatureXml.ParseOrThrow(
                bytes, "Cannot prove document dependency closure for /" + path, LoadOptions.None, cancellationToken);
            foreach (var table in document.Root!.DescendantsAndSelf().Where(node =>
                         node.Name.LocalName is "PublicRes" or "DocumentRes"))
            {
                if (string.IsNullOrWhiteSpace(table.Value) && !table.HasElements) continue;
                var location = OfdSignaturePackagePaths.ResolveLocationOrThrow(
                    path, table.Value.Trim(), entries.ContainsKey,
                    "Cannot prove resource table dependency: /" + path);
                if (!entries.ContainsKey(location))
                    throw new InvalidDataException("Cannot prove resource table dependency: /" + path);
                required.Add(location);
                if (xmlPaths.Add(location)) pending.Enqueue(location);
            }
            if (documentPaths.Contains(path, StringComparer.OrdinalIgnoreCase))
            {
                foreach (var descriptor in document.Root.Elements().Where(node =>
                             // Annotation indexes stay mutable after signing; they are handled below.
                             OfdReferenceCatalog.DocumentIndexDeclarations.Contains(node.Name.LocalName) && node.Name.LocalName != "Annotations"))
                {
                    if (string.IsNullOrWhiteSpace(descriptor.Value) && !descriptor.HasElements) continue;
                    if (descriptor.HasElements ||
                        !OfdSignaturePackagePaths.TryResolveLocation(path, descriptor.Value.Trim(), entries.ContainsKey, out var location, out _) ||
                        !entries.ContainsKey(location))
                        throw new InvalidDataException("Cannot prove XML descriptor dependency: /" + path);
                    required.Add(location);
                    if (xmlPaths.Add(location)) pending.Enqueue(location);
                }
            }
            foreach (var node in document.Root!.DescendantsAndSelf())
            {
                // Only these declared ownership links may leave annotation or
                // signature entries mutable. Any other document reference wins.
                var annotationDeclaration = documentPaths.Contains(path, StringComparer.OrdinalIgnoreCase) &&
                    node.Parent == document.Root && node.Name.LocalName == "Annotations";
                var annotationRecord = mutableAnnotations.Contains(path) &&
                    document.Root.Name.LocalName == "Annotations" && node.Name.LocalName == "FileLoc";
                var signatureDeclaration = string.Equals(path, "OFD.xml", StringComparison.OrdinalIgnoreCase) &&
                    node.Name.LocalName == "Signatures";
                if (annotationDeclaration || annotationRecord || signatureDeclaration) continue;
                foreach (var candidate in node.Attributes().Where(a => !a.IsNamespaceDeclaration)
                             .Select(a => a.Value).Concat(
                                 node.HasElements ? Array.Empty<string>() : new[] { node.Value }))
                {
                    var value = candidate.Trim();
                    if (value.Length == 0) continue;
                    // Ordinary document text/attributes may hold arbitrary punctuation (e.g. "../.."),
                    // so probe non-throwingly unless an existing entry collides ambiguously.
                    if (OfdSignaturePackagePaths.TryResolveLocation(path, value, entries.ContainsKey, out var resolved, out var resolvedAmbiguous))
                    {
                        if (entries.TryGetValue(resolved, out var resolvedBytes))
                        {
                            required.Add(resolved);
                            if (!mutableSignatureFiles.Contains(resolved) &&
                                OfdSignatureXml.IsXmlCandidate(resolved, resolvedBytes, cancellationToken) && xmlPaths.Add(resolved))
                                pending.Enqueue(resolved);
                        }
                    }
                    else if (resolvedAmbiguous)
                    {
                        throw new InvalidDataException("Cannot prove ambiguous package dependency: /" + path + " -> " + value);
                    }
                    if (OfdSignaturePackagePaths.TryResolveLocation(string.Empty, value, entries.ContainsKey, out var fromRoot, out var rootAmbiguous))
                    {
                        if (entries.TryGetValue(fromRoot, out var rootBytes))
                        {
                            required.Add(fromRoot);
                            if (!mutableSignatureFiles.Contains(fromRoot) &&
                                OfdSignatureXml.IsXmlCandidate(fromRoot, rootBytes, cancellationToken) && xmlPaths.Add(fromRoot))
                                pending.Enqueue(fromRoot);
                        }
                    }
                    else if (rootAmbiguous)
                    {
                        throw new InvalidDataException("Cannot prove ambiguous package dependency: /" + path + " -> " + value);
                    }
                }
            }
            foreach (var page in document.Root.DescendantsAndSelf().Where(node =>
                         node.Name.LocalName == "Page" || node.Name.LocalName == "TemplatePage"))
            {
                var baseLoc = page.Attribute("BaseLoc")?.Value;
                if (string.IsNullOrWhiteSpace(baseLoc)) continue;
                var pagePath = OfdSignaturePackagePaths.ResolveLocationOrThrow(
                    path, baseLoc, entries.ContainsKey,
                    "Cannot prove page dependency: /" + path + " -> " + baseLoc);
                if (!entries.ContainsKey(pagePath))
                    throw new InvalidDataException("Cannot prove page dependency: /" + path + " -> " + baseLoc);
                required.Add(pagePath);
                if (xmlPaths.Add(pagePath)) pending.Enqueue(pagePath);
                var pageResPath = OfdReferenceCatalog.ImplicitPageResPath(pagePath);
                if (entries.ContainsKey(pageResPath))
                {
                    required.Add(pageResPath);
                    if (xmlPaths.Add(pageResPath)) pending.Enqueue(pageResPath);
                }
            }
            AddComposedResourceFiles(path, document, entries, required);
        }
        var signatureAlias = required.FirstOrDefault(mutableSignatureFiles.Contains);
        if (signatureAlias is not null)
            throw new InvalidDataException("Signature entry aliases required document content: /" + signatureAlias);
        return required;
    }

    private static HashSet<string> FindDeclaredSignatureFiles(
        IReadOnlyDictionary<string, byte[]> entries, string signaturesPath, string newSignaturePath,
        CancellationToken cancellationToken)
    {
        var optional = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (!entries.TryGetValue(signaturesPath, out var listBytes)) return optional;
        var list = OfdSignatureXml.ParseOrThrow(
            listBytes, "Cannot prove document dependency closure for /" + signaturesPath, LoadOptions.None, cancellationToken);
        foreach (var record in list.Root!.Elements().Where(node => node.Name.LocalName == "Signature"))
        {
            var baseLoc = record.Attribute("BaseLoc")?.Value;
            if (string.IsNullOrWhiteSpace(baseLoc) ||
                !OfdSignaturePackagePaths.TryResolveLocation(signaturesPath, baseLoc, entries.ContainsKey, out var signaturePath, out _))
                throw new InvalidDataException("Cannot prove declared signature location in /" + signaturesPath);
            if (string.Equals(signaturePath, newSignaturePath, StringComparison.OrdinalIgnoreCase)) continue;
            if (!entries.TryGetValue(signaturePath, out var signatureBytes))
                throw new InvalidDataException("Cannot prove declared signature: /" + signaturePath);
            var signature = OfdSignatureXml.ParseOrThrow(
                signatureBytes, "Cannot prove document dependency closure for /" + signaturePath, LoadOptions.None, cancellationToken);
            var valueLoc = signature.Descendants()
                .FirstOrDefault(node => node.Name.LocalName == "SignedValue")?.Value;
            if (string.IsNullOrWhiteSpace(valueLoc) ||
                !OfdSignaturePackagePaths.TryResolveLocation(signaturePath, valueLoc!.Trim(), entries.ContainsKey, out var valuePath, out _))
                throw new InvalidDataException("Cannot prove SignedValue in /" + signaturePath);
            if (!entries.ContainsKey(valuePath))
                throw new InvalidDataException("Cannot prove SignedValue: /" + valuePath);
            optional.Add(signaturePath);
            optional.Add(valuePath);
        }
        return optional;
    }

    private static void AddComposedResourceFiles(
        string resourceXmlPath, XDocument document,
        IReadOnlyDictionary<string, byte[]> entries, HashSet<string> required)
    {
        var root = document.Root!;
        var baseLocation = root.Attribute("BaseLoc")?.Value;
        foreach (var node in root.Descendants())
        {
            string? file = null;
            if (node.Name.LocalName == "MultiMedia")
                file = node.Attribute("MediaFile")?.Value ??
                    node.Elements().FirstOrDefault(child => child.Name.LocalName == "MediaFile")?.Value;
            else if (node.Name.LocalName == "Font")
                file = node.Elements().FirstOrDefault(child => child.Name.LocalName == "FontFile")?.Value;
            if (string.IsNullOrWhiteSpace(file)) continue;
            var location = OfdPackagePath.ComposeResourceReference(baseLocation, file!);
            var resolved = OfdSignaturePackagePaths.ResolveLocationOrThrow(
                resourceXmlPath, location, entries.ContainsKey,
                "Cannot prove resource dependency: /" + resourceXmlPath + " -> " + location);
            if (!entries.ContainsKey(resolved))
                throw new InvalidDataException("Cannot prove resource dependency: /" + resourceXmlPath + " -> " + location);
            required.Add(resolved);
        }
    }

    private static HashSet<string> FindMutableAnnotations(
        IReadOnlyDictionary<string, byte[]> entries, IEnumerable<string> documentPaths,
        CancellationToken cancellationToken)
    {
        var optional = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var documentPath in documentPaths)
        {
            var document = OfdSignatureXml.ParseOrThrow(
                entries[documentPath], "Cannot prove document dependency closure for /" + documentPath, LoadOptions.None, cancellationToken);
            var ns = document.Root!.Name.Namespace;
            var pageIds = new HashSet<string>(document.Root.Descendants(ns + "Pages")
                .Elements(ns + "Page").Select(page => page.Attribute("ID")?.Value)
                .Where(id => !string.IsNullOrWhiteSpace(id)).Select(id => id!), StringComparer.Ordinal);
            foreach (var declaration in document.Root.Elements(ns + "Annotations"))
            {
                if (declaration.HasElements ||
                    declaration.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) ||
                    string.IsNullOrWhiteSpace(declaration.Value))
                    throw new InvalidDataException("Cannot prove annotation index location in /" + documentPath);
                var indexPath = OfdSignaturePackagePaths.ResolveLocationOrThrow(
                    documentPath, declaration.Value.Trim(), entries.ContainsKey,
                    "Cannot prove annotation index location in /" + documentPath);
                if (!entries.TryGetValue(indexPath, out var indexBytes))
                    throw new InvalidDataException("Cannot prove annotation index: /" + indexPath);
                var index = OfdSignatureXml.ParseOrThrow(
                    indexBytes, "Cannot prove document dependency closure for /" + indexPath, LoadOptions.None, cancellationToken);
                if (index.Root?.Name != ns + "Annotations")
                    throw new InvalidDataException("Cannot prove annotation index structure: /" + indexPath);
                if (index.Root.Elements().Any(node => node.Name != ns + "Page"))
                    throw new InvalidDataException("Cannot prove annotation index records: /" + indexPath);
                optional.Add(indexPath);
                foreach (var page in index.Root.Elements(ns + "Page"))
                {
                    var locations = page.Elements(ns + "FileLoc").ToArray();
                    if (!pageIds.Contains(page.Attribute("PageID")?.Value ?? string.Empty) ||
                        page.Attributes().Any(attribute => attribute.Name != "PageID" && !attribute.IsNamespaceDeclaration) ||
                        page.Elements().Count() != 1 || locations.Length != 1 || locations[0].HasElements ||
                        locations[0].Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) ||
                        string.IsNullOrWhiteSpace(locations[0].Value))
                        throw new InvalidDataException("Cannot prove annotation record in /" + indexPath);
                    var annotationPath = OfdSignaturePackagePaths.ResolveLocationOrThrow(
                        indexPath, locations[0].Value.Trim(), entries.ContainsKey,
                        "Cannot prove annotation record in /" + indexPath);
                    if (!entries.TryGetValue(annotationPath, out var annotationBytes) ||
                        OfdSignatureXml.ParseOrThrow(
                            annotationBytes, "Cannot prove document dependency closure for /" + annotationPath, LoadOptions.None, cancellationToken)
                            .Root?.Name != ns + "PageAnnot")
                        throw new InvalidDataException("Cannot prove annotation record: /" + annotationPath);
                    optional.Add(annotationPath);
                }
            }
        }
        return optional;
    }
}
