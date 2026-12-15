using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using System.Xml;
using System.Xml.Linq;
using Ofdrw.Net.Core.IO;
using Ofdrw.Net.Core.Models;
using Ofdrw.Net.Reader.Extraction;

namespace Ofdrw.Net.Reader.Inspection;

/// <summary>
/// Reads declared custom-tag indexes and payloads from a loaded OFD package and optionally binds
/// <c>ObjectRef</c> references to extracted visible page text.
/// </summary>
public sealed class OfdCustomTagReader
{
    private const long MaxTagXmlBytes = 64L * 1024 * 1024;
    private const int MaxObjectRefs = 100_000;

    /// <summary>Reads all declared custom-tag records from <paramref name="package"/> and binds <c>ObjectRef</c> targets.</summary>
    public IReadOnlyList<OfdCustomTagRecord> Read(
        OfdDocumentPackage package,
        CancellationToken cancellationToken = default) =>
        Read(package, bindObjectReferences: true, cancellationToken);

    /// <summary>
    /// Reads all declared custom-tag records from <paramref name="package"/>, optionally binding <c>ObjectRef</c>
    /// references against extracted page text.
    /// </summary>
    public IReadOnlyList<OfdCustomTagRecord> Read(
        OfdDocumentPackage package,
        bool bindObjectReferences,
        CancellationToken cancellationToken = default)
    {
        if (package is null)
        {
            throw new ArgumentNullException(nameof(package));
        }

        cancellationToken.ThrowIfCancellationRequested();
        var records = new List<OfdCustomTagRecord>();
        var documentPath = package.DocumentEntryPath;
        if (string.IsNullOrWhiteSpace(documentPath))
        {
            return Array.AsReadOnly(records.ToArray());
        }

        var limits = new OfdModelLimits();
        var material = new OfdModelMaterialization(limits);
        XElement? document;
        try
        {
            document = TryLoadXml(package, documentPath!, limits, cancellationToken)?.Root;
        }
        catch (Exception ex) when (ex is XmlException or InvalidDataException)
        {
            return Array.AsReadOnly(records.ToArray());
        }

        if (document is null)
        {
            return Array.AsReadOnly(records.ToArray());
        }

        var rawRecords = new List<(string IndexPath, string? TypeId, string? NameSpace, string? SchemaLoc, string? FileLoc, string? FilePath, long? PayloadBytes, XDocument? PayloadDoc, string? PayloadXml, string? Error)>();
        foreach (var declaration in document.Elements().Where(x => x.Name.LocalName == "CustomTags"))
        {
            cancellationToken.ThrowIfCancellationRequested();
            var location = declaration.Value.Trim();
            if (location.Length == 0 || !TryResolvePath(documentPath!, location, material, cancellationToken, out var indexPath))
            {
                continue;
            }

            XElement? index;
            try
            {
                index = TryLoadXml(package, indexPath, limits, cancellationToken)?.Root;
            }
            catch (Exception ex) when (ex is XmlException or InvalidDataException)
            {
                rawRecords.Add((indexPath, null, null, null, null, null, null, null, null, "Index XML: " + ex.Message));
                continue;
            }

            if (index is null)
            {
                rawRecords.Add((indexPath, null, null, null, null, null, null, null, null, "Index entry is missing."));
                continue;
            }

            foreach (var tag in index.Elements().Where(x => x.Name.LocalName == "CustomTag"))
            {
                cancellationToken.ThrowIfCancellationRequested();
                var fileLoc = ChildOrAttribute(tag, "FileLoc");
                var schemaLoc = ChildOrAttribute(tag, "SchemaLoc");
                var typeId = tag.Attribute("TypeID")?.Value;
                var nameSpace = tag.Attribute("NameSpace")?.Value;
                if (fileLoc is null)
                {
                    rawRecords.Add((indexPath, typeId, nameSpace, schemaLoc, fileLoc, null, null, null, null, "CustomTag has no FileLoc."));
                    continue;
                }

                if (!TryResolvePath(indexPath, fileLoc, material, cancellationToken, out var filePath))
                {
                    rawRecords.Add((indexPath, typeId, nameSpace, schemaLoc, fileLoc, null, null, null, null, "FileLoc escapes the package root."));
                    continue;
                }

                if (!package.PreservedEntries.TryGetValue(filePath, out var payloadData))
                {
                    rawRecords.Add((indexPath, typeId, nameSpace, schemaLoc, fileLoc, filePath, null, null, null, "Payload entry is missing."));
                    continue;
                }

                long payloadBytes = payloadData.LongLength;
                try
                {
                    var payloadDoc = ParseXml(payloadData, limits, cancellationToken);
                    rawRecords.Add((indexPath, typeId, nameSpace, schemaLoc, fileLoc, filePath, payloadBytes, payloadDoc, payloadDoc.ToString(SaveOptions.DisableFormatting), null));
                }
                catch (Exception ex) when (ex is XmlException or InvalidDataException)
                {
                    rawRecords.Add((indexPath, typeId, nameSpace, schemaLoc, fileLoc, filePath, payloadBytes, null, null, "Payload XML: " + ex.Message));
                }
            }
        }

        Dictionary<string, int>? pageById = null;
        Dictionary<(int PageIndex, string ObjectId), string?>? textByObject = null;
        Dictionary<string, (int PageIndex, string Text)?>? byObjectId = null;

        if (bindObjectReferences && rawRecords.Any(item => item.PayloadDoc?.Root is not null))
        {
            var objects = new OfdTextExtractor().ExtractObjects(package, includeTemplates: true);
            pageById = package.Pages
                .Where(page => page.Id is not null)
                .GroupBy(page => page.Id!, StringComparer.Ordinal)
                .ToDictionary(group => group.Key, group => group.First().Index, StringComparer.Ordinal);
            textByObject = TextByObject(objects.Select(item => (item.PageIndex, item.ObjectId, item.Text)));
            byObjectId = new Dictionary<string, (int PageIndex, string Text)?>(StringComparer.Ordinal);
            foreach (var pair in textByObject)
            {
                byObjectId[pair.Key.ObjectId] = byObjectId.ContainsKey(pair.Key.ObjectId) || pair.Value is null
                    ? null
                    : (pair.Key.PageIndex, pair.Value);
            }
        }

        var refCount = 0;
        foreach (var raw in rawRecords)
        {
            var boundRefs = new List<OfdCustomTagObjectReference>();
            if (bindObjectReferences && raw.PayloadDoc?.Root is { } payloadRoot)
            {
                var segments = new Dictionary<XElement, string>();
                foreach (var reference in payloadRoot.DescendantsAndSelf().Where(node => node.Name.LocalName == "ObjectRef"))
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (++refCount > MaxObjectRefs)
                    {
                        throw new InvalidDataException($"More than {MaxObjectRefs} ObjectRef elements.");
                    }

                    var pageRef = reference.Attribute("PageRef")?.Value.Trim();
                    var objectId = reference.Value.Trim();
                    int? pageIndex = pageRef is not null && pageById!.TryGetValue(pageRef, out var known) ? known : null;
                    string? resolvedText = null;
                    if (pageIndex is int index)
                    {
                        textByObject!.TryGetValue((index, objectId), out resolvedText);
                    }
                    else if (pageRef is null && byObjectId!.TryGetValue(objectId, out var single) && single is { } match)
                    {
                        pageIndex = match.PageIndex;
                        resolvedText = match.Text;
                    }

                    boundRefs.Add(new OfdCustomTagObjectReference(
                        TagPath(reference, segments),
                        pageRef,
                        objectId,
                        pageIndex + 1,
                        resolvedText,
                        resolvedText is not null));
                }
            }

            records.Add(new OfdCustomTagRecord(
                raw.IndexPath,
                raw.TypeId,
                raw.NameSpace,
                raw.SchemaLoc,
                raw.FileLoc,
                raw.FilePath,
                raw.PayloadBytes,
                raw.PayloadDoc,
                raw.PayloadXml,
                raw.Error,
                Array.AsReadOnly(boundRefs.ToArray())));
        }

        return Array.AsReadOnly(records.ToArray());
    }

    internal static Dictionary<(int PageIndex, string ObjectId), string?> TextByObject(
        IEnumerable<(int PageIndex, string? ObjectId, string Text)> objects) =>
        objects.Where(item => item.ObjectId is not null)
            .GroupBy(item => (item.PageIndex, ObjectId: item.ObjectId!))
            .ToDictionary(group => group.Key, group =>
            {
                var texts = group.Select(item => item.Text).Distinct(StringComparer.Ordinal).Take(2).ToArray();
                return texts.Length == 1 ? texts[0] : null;
            });

    internal static string TagPath(XElement reference, Dictionary<XElement, string> segments)
    {
        var parts = new List<string>();
        for (var node = reference.Parent; node is not null; node = node.Parent)
        {
            if (!segments.TryGetValue(node, out var segment))
            {
                if (node.Parent is null)
                {
                    segments[node] = segment = node.Name.LocalName;
                }
                else
                {
                    var siblings = node.Parent.Elements(node.Name).ToList();
                    for (var i = 0; i < siblings.Count; i++)
                    {
                        segments[siblings[i]] = siblings.Count > 1
                            ? $"{siblings[i].Name.LocalName}[{(i + 1).ToString(CultureInfo.InvariantCulture)}]"
                            : siblings[i].Name.LocalName;
                    }

                    segment = segments[node];
                }
            }

            parts.Add(segment);
        }

        parts.Reverse();
        parts.Add(reference.Name.LocalName);
        return string.Join("/", parts);
    }

    private static string? ChildOrAttribute(XElement element, string name)
    {
        var child = element.Elements().FirstOrDefault(x => x.Name.LocalName == name)?.Value.Trim();
        if (!string.IsNullOrEmpty(child))
        {
            return child;
        }

        var attribute = element.Attribute(name)?.Value.Trim();
        return string.IsNullOrEmpty(attribute) ? null : attribute;
    }

    private static XDocument? TryLoadXml(
        OfdDocumentPackage package,
        string path,
        OfdModelLimits limits,
        CancellationToken cancellationToken)
    {
        return package.PreservedEntries.TryGetValue(path, out var data)
            ? ParseXml(data, limits, cancellationToken)
            : null;
    }

    private static XDocument ParseXml(
        byte[] data,
        OfdModelLimits limits,
        CancellationToken cancellationToken)
    {
        return OfdSafeXml.Parse(
            data,
            Math.Min(limits.MaxSourceXmlBytes, MaxTagXmlBytes),
            limits.MaxDepth,
            LoadOptions.None,
            cancellationToken);
    }

    private static bool TryResolvePath(
        string containingEntry,
        string reference,
        OfdModelMaterialization material,
        CancellationToken cancellationToken,
        out string resolved)
    {
        resolved = string.Empty;
        if (string.IsNullOrWhiteSpace(reference))
        {
            return false;
        }

        try
        {
            resolved = material.ResolvePath(containingEntry, reference.Trim(), cancellationToken);
            return resolved.Length > 0;
        }
        catch (InvalidDataException)
        {
            resolved = string.Empty;
            return false;
        }
    }
}

/// <summary>One <c>CustomTag</c> declaration resolved from an OFD document.</summary>
public sealed class OfdCustomTagRecord
{
    internal OfdCustomTagRecord(
        string indexPath,
        string? typeId,
        string? nameSpace,
        string? schemaLocation,
        string? fileLocation,
        string? filePath,
        long? payloadBytes,
        XDocument? payloadDocument,
        string? payloadXml,
        string? error,
        IReadOnlyList<OfdCustomTagObjectReference> objectReferences)
    {
        IndexPath = indexPath;
        TypeId = typeId;
        NameSpace = nameSpace;
        SchemaLocation = schemaLocation;
        FileLocation = fileLocation;
        FilePath = filePath;
        PayloadBytes = payloadBytes;
        PayloadDocument = payloadDocument;
        PayloadXml = payloadXml;
        Error = error;
        ObjectReferences = objectReferences;
    }

    /// <summary>Archive path of the custom-tag index entry declaring this record.</summary>
    public string IndexPath { get; }
    /// <summary>Optional <c>TypeID</c> attribute on the custom-tag declaration.</summary>
    public string? TypeId { get; }
    /// <summary>Optional <c>NameSpace</c> attribute on the custom-tag declaration.</summary>
    public string? NameSpace { get; }
    /// <summary>Optional <c>SchemaLoc</c> reference declared on the custom tag.</summary>
    public string? SchemaLocation { get; }
    /// <summary>Raw <c>FileLoc</c> reference declared on the custom tag.</summary>
    public string? FileLocation { get; }
    /// <summary>Resolved archive path of the tag payload entry, when valid.</summary>
    public string? FilePath { get; }
    /// <summary>Encoded byte length of the resolved tag payload entry, when present in the archive.</summary>
    public long? PayloadBytes { get; }
    /// <summary>Parsed XML document of the tag payload, when available.</summary>
    public XDocument? PayloadDocument { get; }
    /// <summary>Serialized compact XML of the tag payload, when available.</summary>
    public string? PayloadXml { get; }
    /// <summary>Error description when reading or resolving this tag record failed.</summary>
    public string? Error { get; }
    /// <summary>Resolved and dangling <c>ObjectRef</c> references inside the payload XML.</summary>
    public IReadOnlyList<OfdCustomTagObjectReference> ObjectReferences { get; }
}

/// <summary>One <c>ObjectRef</c> element inside a custom-tag payload bound against extracted text objects.</summary>
public sealed class OfdCustomTagObjectReference
{
    internal OfdCustomTagObjectReference(
        string tagPath,
        string? pageReference,
        string objectId,
        int? oneBasedPage,
        string? text,
        bool resolved)
    {
        TagPath = tagPath;
        PageReference = pageReference;
        ObjectId = objectId;
        OneBasedPage = oneBasedPage;
        Text = text;
        Resolved = resolved;
    }

    /// <summary>XPath-like location of the <c>ObjectRef</c> element within the tag payload.</summary>
    public string TagPath { get; }
    /// <summary>Optional <c>PageRef</c> attribute value on the <c>ObjectRef</c> element.</summary>
    public string? PageReference { get; }
    /// <summary>Trimmed object ID carried as the scalar value of <c>ObjectRef</c>.</summary>
    public string ObjectId { get; }
    /// <summary>1-based page number where the referenced page/object lies, when resolved.</summary>
    public int? OneBasedPage { get; }
    /// <summary>Extracted visible text of the object, if resolved unambiguously.</summary>
    public string? Text { get; }
    /// <summary>True when the object ID matched an unambiguous page/object entry.</summary>
    public bool Resolved { get; }
}
