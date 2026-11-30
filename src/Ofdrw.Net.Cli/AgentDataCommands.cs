using System.Globalization;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Xml;
using System.Xml.Linq;
using Ofdrw.Net.Core.Models;
using Ofdrw.Net.Reader.Extraction;

// Read-only, JSON-first commands that expose the machine data an OFD (in particular GB/T 48666 OFD-H) carries:
// description metadata, custom tags bound to page objects, attachments and page text with object identity.
// Reports name the input by file name only, as preflight does, so they can be shared without leaking directories.
internal static partial class Cli
{
    private const string InspectSchema = "ofdrw-cli-inspect/1";
    private const string TagsSchema = "ofdrw-cli-tags/1";
    private const string TextSchema = "ofdrw-cli-text/1";
    private const string OfdHDocType = "OFD-H";
    private const int MaxTagPayloadCharacters = 1024 * 1024;
    private const int MaxObjectRefs = 100_000;
    // Agents and people read this JSON directly: keep CJK text and '<' literal. It is never embedded in HTML.
    private static readonly JsonSerializerOptions AgentJson = new()
    {
        WriteIndented = true, Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
    };

    // ofdrw inspect <input.ofd> [--document N] [--json]
    private static async Task<int> InspectAsync(string[] args, CancellationToken token)
    {
        var (input, documentIndex, json) = ParseReadOnlyArguments("inspect", args);
        var identity = await IdentifyAsync(input, token).ConfigureAwait(false);
        var package = await ReadToolInputAsync(input, token, documentIndex, allowMultiple: true).ConfigureAwait(false);
        var root = LoadEntryXml(package, "OFD.xml");
        var docBodies = root?.Root?.Elements().Where(x => x.Name.LocalName == "DocBody").ToArray() ?? [];
        var docType = package.Options.DocType;
        var isOfdH = string.Equals(docType, OfdHDocType, StringComparison.Ordinal);
        var tags = ReadCustomTagRecords(package);
        var annotationCount = package.Pages.Sum(page => page.Annotations?.Items.Count ?? 0);
        var signatureCount = CountSignatures(package, docBodies, documentIndex);
        var docInfo = documentIndex < docBodies.Length
            ? docBodies[documentIndex].Elements().FirstOrDefault(x => x.Name.LocalName == "DocInfo") : null;
        var machineReadableAttachments = package.Attachments.Where(attachment => DetectMachineReadable(attachment) is not null).ToArray();
        var machineReadable = machineReadableAttachments.Length;

        var next = new JsonArray();
        if (tags.Count > 0) next.Add("ofdrw tags <input> --json" + DocumentSuffix(documentIndex));
        foreach (var attachment in machineReadableAttachments.Where(attachment => !string.IsNullOrEmpty(attachment.Id)).Take(20))
            next.Add($"ofdrw attachments extract <input> --id {ShellWord(attachment.Id!)} --output -" + DocumentSuffix(documentIndex));
        next.Add("ofdrw extract-text <input> --json" + DocumentSuffix(documentIndex));
        if (isOfdH) next.Add("ofdrw medical assess <input> --json");
        if (signatureCount > 0) next.Add("ofdrw verify-signatures --input <input>");

        if (!json)
        {
            Console.WriteLine($"DocType: {TerminalText.Escape(docType)}{(isOfdH ? " (GB/T 48666 OFD-H)" : "")}");
            Console.WriteLine($"Document: {documentIndex + 1} of {docBodies.Length}");
            Console.WriteLine($"Pages: {package.Pages.Count}");
            var metadata = package.Options.Metadata;
            foreach (var (name, value) in MetadataPairs(metadata, docInfo))
                Console.WriteLine($"{name}: {TerminalText.Escape(value)}");
            foreach (var item in metadata.CustomDatas?.Items ?? [])
                Console.WriteLine($"CustomData {TerminalText.Escape(item.Name)}: {TerminalText.Escape(item.Value)}");
            Console.WriteLine($"Attachments: {package.Attachments.Count} ({machineReadable} XML/JSON)");
            Console.WriteLine($"Custom tags: {tags.Count}");
            Console.WriteLine($"Annotations: {annotationCount}");
            Console.WriteLine($"Signatures: {signatureCount}");
            foreach (var step in next) Console.WriteLine($"Next: {TerminalText.Escape((string?)step ?? "")}");
            return 0;
        }

        var metadataJson = new JsonObject();
        foreach (var (name, value) in MetadataPairs(package.Options.Metadata, docInfo))
            metadataJson[char.ToLowerInvariant(name[0]) + name.Substring(1)] = value;
        var customData = new JsonArray();
        foreach (var item in package.Options.Metadata.CustomDatas?.Items ?? [])
            customData.Add(new JsonObject { ["name"] = item.Name, ["value"] = item.Value });
        metadataJson["customData"] = customData;

        var pages = new JsonArray();
        foreach (var page in package.Pages.OrderBy(page => page.Index))
            pages.Add(new JsonObject
            {
                ["page"] = page.Index + 1, ["id"] = page.Id,
                ["widthMm"] = page.WidthMillimeters, ["heightMm"] = page.HeightMillimeters,
                ["annotations"] = page.Annotations?.Items.Count ?? 0
            });

        var attachments = new JsonArray();
        foreach (var attachment in package.Attachments)
            attachments.Add(new JsonObject
            {
                ["id"] = attachment.Id, ["name"] = attachment.Name, ["mediaType"] = attachment.MediaType,
                ["format"] = attachment.Format, ["usage"] = attachment.Usage,
                ["bytes"] = attachment.IsExternal ? null : attachment.Data.Length,
                ["sha256"] = attachment.IsExternal ? null : Sha256Hex(attachment.Data),
                ["external"] = attachment.IsExternal, ["externalPath"] = attachment.ExternalPath,
                ["machineReadable"] = DetectMachineReadable(attachment)
            });

        var tagSummary = new JsonArray();
        foreach (var tag in tags)
            tagSummary.Add(new JsonObject
            {
                ["typeId"] = tag.TypeId, ["nameSpace"] = tag.NameSpace,
                ["payloadPath"] = tag.PayloadPath, ["present"] = tag.Payload is not null
            });

        var document = new JsonObject
        {
            ["schema"] = InspectSchema,
            ["input"] = identity,
            ["docType"] = docType,
            ["isOfdH"] = isOfdH,
            ["docBodies"] = docBodies.Length,
            ["selectedDocument"] = documentIndex + 1,
            ["metadata"] = metadataJson,
            ["pageCount"] = package.Pages.Count,
            ["pages"] = pages,
            ["attachments"] = attachments,
            ["customTags"] = tagSummary,
            ["annotationCount"] = annotationCount,
            ["signatureCount"] = signatureCount,
            ["next"] = next
        };
        Console.Out.Write(document.ToJsonString(AgentJson) + Environment.NewLine);
        return 0;
    }

    // ofdrw tags <input.ofd> [--document N] [--json]
    private static async Task<int> TagsAsync(string[] args, CancellationToken token)
    {
        var (input, documentIndex, json) = ParseReadOnlyArguments("tags", args);
        var identity = await IdentifyAsync(input, token).ConfigureAwait(false);
        var package = await ReadToolInputAsync(input, token, documentIndex, allowMultiple: true).ConfigureAwait(false);
        var tags = ReadCustomTagRecords(package);

        // Tags may reference template and annotation objects as well as body objects.
        var objects = new OfdTextExtractor().ExtractObjects(package, includeTemplates: true);
        var pageById = package.Pages.Where(page => page.Id is not null)
            .GroupBy(page => page.Id!, StringComparer.Ordinal).ToDictionary(group => group.Key, group => group.First().Index, StringComparer.Ordinal);
        var textByObject = TextByObject(objects.Select(item => (item.PageIndex, item.ObjectId, item.Text)));
        // For ObjectRef without PageRef: the single (page, text) an ID names, or null when it names several pages or
        // is ambiguous on its page.
        var byObjectId = new Dictionary<string, (int PageIndex, string Text)?>(StringComparer.Ordinal);
        foreach (var pair in textByObject)
            byObjectId[pair.Key.ObjectId] = byObjectId.ContainsKey(pair.Key.ObjectId) || pair.Value is null
                ? null : (pair.Key.PageIndex, pair.Value);

        var records = new JsonArray();
        var refCount = 0;
        foreach (var tag in tags)
        {
            var refs = new JsonArray();
            string? payloadXml = null;
            var truncated = false;
            if (tag.Payload?.Root is { } payloadRoot)
            {
                var text = tag.Payload.ToString(SaveOptions.DisableFormatting);
                truncated = text.Length > MaxTagPayloadCharacters;
                payloadXml = truncated ? text.Substring(0, MaxTagPayloadCharacters) : text;
                var segments = new Dictionary<XElement, string>();
                foreach (var reference in payloadRoot.DescendantsAndSelf().Where(node => node.Name.LocalName == "ObjectRef"))
                {
                    token.ThrowIfCancellationRequested();
                    if (++refCount > MaxObjectRefs) throw new InvalidDataException($"More than {MaxObjectRefs} ObjectRef elements.");
                    var pageRef = reference.Attribute("PageRef")?.Value.Trim();
                    var objectId = reference.Value.Trim();
                    int? pageIndex = pageRef is not null && pageById.TryGetValue(pageRef, out var known) ? known : null;
                    string? resolvedText = null;
                    if (pageIndex is int index) textByObject.TryGetValue((index, objectId), out resolvedText);
                    else if (pageRef is null)
                    {
                        // Without PageRef, IDs are unique within the document: accept exactly one match.
                        if (byObjectId.TryGetValue(objectId, out var single) && single is { } match)
                        { pageIndex = match.PageIndex; resolvedText = match.Text; }
                    }
                    refs.Add(new JsonObject
                    {
                        ["tag"] = TagPath(reference, segments),
                        ["pageRef"] = pageRef,
                        ["objectId"] = objectId,
                        ["page"] = pageIndex + 1,
                        ["text"] = resolvedText,
                        ["resolved"] = resolvedText is not null
                    });
                }
            }

            records.Add(new JsonObject
            {
                ["typeId"] = tag.TypeId, ["nameSpace"] = tag.NameSpace,
                ["indexPath"] = tag.IndexPath, ["fileLoc"] = tag.FileLoc, ["schemaLoc"] = tag.SchemaLoc,
                ["payloadPath"] = tag.PayloadPath, ["present"] = tag.Payload is not null,
                ["bytes"] = tag.PayloadBytes, ["payloadXml"] = payloadXml, ["truncated"] = truncated,
                ["error"] = tag.Error,
                ["objectRefs"] = refs
            });
        }

        if (!json)
        {
            foreach (var record in records)
            {
                var item = record!.AsObject();
                var refs = item["objectRefs"]!.AsArray();
                Console.WriteLine(string.Join("\t", TerminalText.Escape((string?)item["typeId"] ?? ""),
                    TerminalText.Escape((string?)item["nameSpace"] ?? ""), TerminalText.Escape((string?)item["payloadPath"] ?? ""),
                    $"refs={refs.Count}", $"resolved={refs.Count(x => (bool)x!["resolved"]!)}"));
                foreach (var reference in refs)
                    Console.WriteLine($"  {TerminalText.Escape((string?)reference!["tag"] ?? "")} -> page {reference["page"]?.ToString() ?? "?"} " +
                        $"object {TerminalText.Escape((string?)reference["objectId"] ?? "")}: {TerminalText.Escape((string?)reference["text"] ?? "<unresolved>")}");
            }
            foreach (var pair in package.CustomTags.OrderBy(pair => pair.Key, StringComparer.Ordinal))
                Console.WriteLine($"key-value {TerminalText.Escape(pair.Key)}: {TerminalText.Escape(pair.Value)}");
            return 0;
        }

        var keyValues = new JsonObject();
        foreach (var pair in package.CustomTags.OrderBy(pair => pair.Key, StringComparer.Ordinal)) keyValues[pair.Key] = pair.Value;
        var document = new JsonObject
        {
            ["schema"] = TagsSchema, ["input"] = identity, ["selectedDocument"] = documentIndex + 1,
            ["customTags"] = records, ["keyValues"] = keyValues
        };
        Console.Out.Write(document.ToJsonString(AgentJson) + Environment.NewLine);
        return 0;
    }

    private static string TextJson(string inputPath, OfdDocumentPackage package, bool includeTemplates, int documentIndex)
    {
        var extractor = new OfdTextExtractor();
        var pageTexts = extractor.ExtractPages(package, includeTemplates);
        var objects = extractor.ExtractObjects(package, includeTemplates).GroupBy(item => item.PageIndex)
            .ToDictionary(group => group.Key, group => group.ToArray());
        var pages = new JsonArray();
        var ordered = package.Pages.OrderBy(page => page.Index).ToArray();
        for (var i = 0; i < ordered.Length; i++)
        {
            var items = new JsonArray();
            foreach (var item in objects.GetValueOrDefault(ordered[i].Index) ?? [])
                items.Add(new JsonObject
                {
                    ["id"] = item.ObjectId, ["text"] = item.Text,
                    ["x"] = Math.Round(item.XMillimeters, 3), ["y"] = Math.Round(item.YMillimeters, 3), ["layer"] = item.LayerType
                });
            pages.Add(new JsonObject { ["page"] = i + 1, ["pageId"] = ordered[i].Id, ["text"] = pageTexts[i], ["objects"] = items });
        }
        var length = new FileInfo(inputPath).Length;
        var document = new JsonObject
        {
            ["schema"] = TextSchema,
            ["input"] = new JsonObject { ["fileName"] = Path.GetFileName(inputPath), ["bytes"] = length },
            ["selectedDocument"] = documentIndex + 1, ["includeTemplates"] = includeTemplates, ["pages"] = pages
        };
        return document.ToJsonString(AgentJson);
    }

    private static (string Input, int DocumentIndex, bool Json) ParseReadOnlyArguments(string command, string[] args)
    {
        string? input = null;
        int? documentIndex = null;
        var json = false;
        for (var i = 0; i < args.Length; i++)
        {
            var arg = args[i];
            switch (arg)
            {
                case "--json":
                    if (json) throw new ArgumentException("Duplicate option: --json");
                    json = true;
                    break;
                case "--document":
                    if (documentIndex.HasValue) throw new ArgumentException("Duplicate option: --document");
                    if (i + 1 >= args.Length) throw new ArgumentException("--document requires a value.");
                    documentIndex = ParseOneBasedPage(args[++i]);
                    break;
                default:
                    if (arg.StartsWith("-", StringComparison.Ordinal)) throw new ArgumentException($"Unknown {command} option: {arg}");
                    if (input is not null) throw new ArgumentException($"{command} takes one input OFD path.");
                    input = arg;
                    break;
            }
        }
        if (string.IsNullOrWhiteSpace(input)) throw new ArgumentException($"{command} requires an input OFD path.");
        if (!File.Exists(input)) throw new FileNotFoundException("Input file does not exist.", input);
        return (input, documentIndex ?? 0, json);
    }

    private static async Task<JsonObject> IdentifyAsync(string input, CancellationToken token)
    {
        await using var stream = File.OpenRead(input);
        var length = stream.Length;
        var sha256 = Convert.ToHexString(await SHA256.HashDataAsync(stream, token).ConfigureAwait(false)).ToLowerInvariant();
        return new JsonObject { ["fileName"] = Path.GetFileName(input), ["bytes"] = length, ["sha256"] = sha256 };
    }

    // Text per (page, object ID). Several text objects can share an ID on one page (for example a template or an
    // annotation numbering its objects from 1): one text when they all read the same, otherwise null (ambiguous).
    internal static Dictionary<(int PageIndex, string ObjectId), string?> TextByObject(
        IEnumerable<(int PageIndex, string? ObjectId, string Text)> objects) =>
        objects.Where(item => item.ObjectId is not null)
            .GroupBy(item => (item.PageIndex, ObjectId: item.ObjectId!))
            .ToDictionary(group => group.Key, group =>
            {
                var texts = group.Select(item => item.Text).Distinct(StringComparer.Ordinal).Take(2).ToArray();
                return texts.Length == 1 ? texts[0] : null;
            });

    // IDs come from the file: leave plain IDs as they are, single-quote anything else for a POSIX shell so suggested
    // commands cannot carry command substitution or extra words.
    internal static string ShellWord(string value) =>
        value.Length > 0 && value.All(c => c is (>= 'A' and <= 'Z') or (>= 'a' and <= 'z') or (>= '0' and <= '9') or '_' or '-' or '.' or ':')
            ? value
            : "'" + value.Replace("'", "'\\''") + "'";

    private static string? DocInfoText(XElement? docInfo, string name)
    {
        var value = docInfo?.Elements().FirstOrDefault(x => x.Name.LocalName == name)?.Value.Trim();
        return string.IsNullOrEmpty(value) ? null : value;
    }

    private static string DocumentSuffix(int documentIndex) =>
        documentIndex == 0 ? "" : " --document " + (documentIndex + 1).ToString(CultureInfo.InvariantCulture);

    // The reader leaves the DocInfo dates off the model (null keeps the source element on save), so dates come from
    // the selected DocBody's DocInfo when the model has none.
    private static IEnumerable<(string Name, string Value)> MetadataPairs(OfdMetadata metadata, XElement? docInfo)
    {
        if (metadata.DocId is { } docId) yield return ("DocId", docId);
        if (metadata.Title is { } title) yield return ("Title", title);
        if (metadata.Author is { } author) yield return ("Author", author);
        if (metadata.Subject is { } subject) yield return ("Subject", subject);
        if (metadata.Keywords is { } keywords) yield return ("Keywords", keywords);
        if (metadata.Creator is { } creator) yield return ("Creator", creator);
        if (metadata.CreatorVersion is { } version) yield return ("CreatorVersion", version);
        if ((metadata.CreationDate?.ToString("O", CultureInfo.InvariantCulture) ?? DocInfoText(docInfo, "CreationDate")) is { } created)
            yield return ("CreationDate", created);
        if ((metadata.ModificationDate?.ToString("O", CultureInfo.InvariantCulture) ?? DocInfoText(docInfo, "ModDate")) is { } modified)
            yield return ("ModificationDate", modified);
        if (metadata.DocUsage is { } usage) yield return ("DocUsage", usage.ToString());
    }

    // XML or JSON only when the bytes are strict UTF-8 and start like that format; a declared type alone is not enough.
    internal static string? DetectMachineReadable(OfdAttachment attachment)
    {
        if (attachment.IsExternal || attachment.Data.Length == 0) return null;
        var hint = string.Join(" ", attachment.MediaType, attachment.Format, Path.GetExtension(attachment.Name)).ToLowerInvariant();
        var expectsXml = hint.Contains("xml", StringComparison.Ordinal);
        var expectsJson = hint.Contains("json", StringComparison.Ordinal);
        if (!expectsXml && !expectsJson) return null;
        string text;
        try { text = new UTF8Encoding(false, true).GetString(attachment.Data); }
        catch (DecoderFallbackException) { return null; }
        var first = text.TrimStart('﻿', ' ', '\t', '\r', '\n');
        if (first.Length == 0) return null;
        if (expectsXml && first[0] == '<') return "xml";
        if (expectsJson && first[0] is '{' or '[') return "json";
        return null;
    }

    private static string Sha256Hex(byte[] data) => Convert.ToHexString(SHA256.HashData(data)).ToLowerInvariant();

    private sealed record CustomTagRecord(string IndexPath, string? TypeId, string? NameSpace, string? FileLoc, string? SchemaLoc,
        string? PayloadPath, long? PayloadBytes, XDocument? Payload, string? Error);

    // Follows Document/CustomTags -> CustomTags index -> CustomTag/FileLoc for every schema, not only the two this SDK models.
    private static List<CustomTagRecord> ReadCustomTagRecords(OfdDocumentPackage package)
    {
        var result = new List<CustomTagRecord>();
        var documentPath = package.DocumentEntryPath;
        if (documentPath is null) return result;
        var document = LoadEntryXml(package, documentPath)?.Root;
        if (document is null) return result;
        foreach (var declaration in document.Elements().Where(x => x.Name.LocalName == "CustomTags"))
        {
            var location = declaration.Value.Trim();
            if (location.Length == 0 || !TryResolvePackagePath(documentPath, location, out var indexPath)) continue;
            XElement? index;
            try { index = LoadEntryXml(package, indexPath)?.Root; }
            catch (XmlException ex) { result.Add(new CustomTagRecord(indexPath, null, null, null, null, null, null, null, "Index XML: " + ex.Message)); continue; }
            if (index is null) { result.Add(new CustomTagRecord(indexPath, null, null, null, null, null, null, null, "Index entry is missing.")); continue; }
            foreach (var tag in index.Elements().Where(x => x.Name.LocalName == "CustomTag"))
            {
                var fileLoc = ChildOrAttribute(tag, "FileLoc");
                var schemaLoc = ChildOrAttribute(tag, "SchemaLoc");
                string? payloadPath = null, error = null;
                long? bytes = null;
                XDocument? payload = null;
                if (fileLoc is null) error = "CustomTag has no FileLoc.";
                else if (!TryResolvePackagePath(indexPath, fileLoc, out var resolved)) error = "FileLoc escapes the package root.";
                else
                {
                    payloadPath = resolved;
                    if (package.PreservedEntries.TryGetValue(resolved, out var data))
                    {
                        bytes = data.Length;
                        try { payload = ParseSafeXml(data); }
                        catch (XmlException ex) { error = "Payload XML: " + ex.Message; }
                    }
                    else error = "Payload entry is missing.";
                }
                result.Add(new CustomTagRecord(indexPath, tag.Attribute("TypeID")?.Value, tag.Attribute("NameSpace")?.Value,
                    fileLoc, schemaLoc, payloadPath, bytes, payload, error));
            }
        }
        return result;
    }

    private static string? ChildOrAttribute(XElement element, string name)
    {
        var child = element.Elements().FirstOrDefault(x => x.Name.LocalName == name)?.Value.Trim();
        if (!string.IsNullOrEmpty(child)) return child;
        var attribute = element.Attribute(name)?.Value.Trim();
        return string.IsNullOrEmpty(attribute) ? null : attribute;
    }

    // A readable path from the payload root to an ObjectRef, for example "Record/Diagnosis[2]/ObjectRef".
    // Segments are cached per payload: each parent's same-named children are numbered once, so the cost stays linear
    // in the payload however many references share a parent.
    internal static string TagPath(XElement reference, Dictionary<XElement, string> segments)
    {
        var parts = new List<string>();
        for (var node = reference.Parent; node is not null; node = node.Parent)
        {
            if (!segments.TryGetValue(node, out var segment))
            {
                if (node.Parent is null) segments[node] = segment = node.Name.LocalName;
                else
                {
                    var siblings = node.Parent.Elements(node.Name).ToList();
                    for (var i = 0; i < siblings.Count; i++)
                        segments[siblings[i]] = siblings.Count > 1 ? $"{siblings[i].Name.LocalName}[{i + 1}]" : siblings[i].Name.LocalName;
                    segment = segments[node];
                }
            }
            parts.Add(segment);
        }
        parts.Reverse();
        parts.Add(reference.Name.LocalName);
        return string.Join("/", parts);
    }

    private static int CountSignatures(OfdDocumentPackage package, XElement[] docBodies, int documentIndex)
    {
        if (documentIndex >= docBodies.Length) return 0;
        var location = docBodies[documentIndex].Elements().FirstOrDefault(x => x.Name.LocalName == "Signatures")?.Value.Trim();
        if (string.IsNullOrEmpty(location) || !TryResolvePackagePath("OFD.xml", location, out var path)) return 0;
        try
        {
            return LoadEntryXml(package, path)?.Root?.Elements().Count(x => x.Name.LocalName == "Signature") ?? 0;
        }
        catch (XmlException) { return 0; }
    }

    private static XDocument? LoadEntryXml(OfdDocumentPackage package, string path) =>
        package.PreservedEntries.TryGetValue(path, out var data) ? ParseSafeXml(data) : null;

    private static XDocument ParseSafeXml(byte[] data)
    {
        var settings = new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null,
            MaxCharactersInDocument = 64L * 1024 * 1024, MaxCharactersFromEntities = 0
        };
        using var stream = new MemoryStream(data, false);
        using var reader = XmlReader.Create(stream, settings);
        return XDocument.Load(reader, LoadOptions.None);
    }

    // Same rules as the SDK's package paths: '/' is the package root, '..' may not climb above it.
    private static bool TryResolvePackagePath(string containingEntry, string reference, out string resolved)
    {
        var value = reference.Replace('\\', '/');
        var slash = containingEntry.LastIndexOf('/');
        var combined = value.StartsWith("/", StringComparison.Ordinal) ? value
            : (slash < 0 ? "" : containingEntry.Substring(0, slash)) + "/" + value;
        var parts = new List<string>();
        foreach (var part in combined.Split('/'))
        {
            if (part.Length == 0 || part == ".") continue;
            if (part == "..")
            {
                if (parts.Count == 0) { resolved = string.Empty; return false; }
                parts.RemoveAt(parts.Count - 1);
            }
            else parts.Add(part);
        }
        resolved = string.Join("/", parts);
        return resolved.Length > 0;
    }

    // ofdrw agent-skill [--install <skills-dir>] [--force]
    private static async Task<int> AgentSkillAsync(string[] args, CancellationToken token)
    {
        string? install = null;
        var force = false;
        for (var i = 0; i < args.Length; i++)
        {
            switch (args[i])
            {
                case "--install":
                    if (install is not null) throw new ArgumentException("Duplicate option: --install");
                    if (i + 1 >= args.Length || args[i + 1].Length == 0) throw new ArgumentException("--install requires a skills directory.");
                    install = args[++i];
                    break;
                case "--force":
                    if (force) throw new ArgumentException("Duplicate option: --force");
                    force = true;
                    break;
                default:
                    throw new ArgumentException($"Unknown agent-skill option: {args[i]}");
            }
        }
        if (force && install is null) throw new ArgumentException("--force requires --install.");

        var skill = ReadSkill();
        if (install is null) { Console.Out.Write(skill); return 0; }

        var target = Path.Combine(install, "ofd-data", "SKILL.md");
        var bytes = new UTF8Encoding(false).GetBytes(skill);
        if (File.Exists(target))
        {
            if ((await File.ReadAllBytesAsync(target, token).ConfigureAwait(false)).AsSpan().SequenceEqual(bytes))
            {
                WriteSuccessNotification($"Skill is up to date: {target}");
                return 0;
            }
            if (!force) throw new InvalidOperationException($"A different skill file already exists at {target}; pass --force to replace it.");
        }
        await using var output = new AtomicOutput(target);
        await output.Stream.WriteAsync(bytes, token).ConfigureAwait(false);
        await output.CommitAsync(token).ConfigureAwait(false);
        WriteSuccessNotification($"Installed skill -> {target}");
        return 0;
    }

    internal static string ReadSkill()
    {
        using var stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("Ofdrw.Net.Cli.Skills.ofd-data.SKILL.md")
            ?? throw new InvalidOperationException("The agent skill resource is missing from this build.");
        using var reader = new StreamReader(stream, new UTF8Encoding(false, true));
        return reader.ReadToEnd();
    }
}
