using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Xml;
using System.Xml.Linq;
using Ofdrw.Net.Core.IO;
using Ofdrw.Net.Packaging.Archive;
using Ofdrw.Net.Signatures.Crypto;
using Ofdrw.Net.Signatures.Internal;
using Ofdrw.Net.Core.Models;

namespace Ofdrw.Net.Signatures.Signing;

/// <summary>Signs OFD packages while preserving the existing protected-file policy.</summary>
public sealed partial class OfdSignatureService
{
    public async Task SignAsync(
        Stream ofdInput,
        Stream ofdOutput,
        IOfdSignatureProvider provider,
        OfdSignatureOptions? options = null,
        CancellationToken cancellationToken = default)
    {
        await SignWithResultAsync(ofdInput, ofdOutput, provider, options, cancellationToken)
            .ConfigureAwait(false);
    }

    /// <summary>Signs an OFD and returns the exact protected and unprotected final package entries.</summary>
    public async Task<OfdSignatureCreationResult> SignWithResultAsync(
        Stream ofdInput,
        Stream ofdOutput,
        IOfdSignatureProvider provider,
        OfdSignatureOptions? options = null,
        CancellationToken cancellationToken = default)
    {
        if (ofdInput is null)
        {
            throw new ArgumentNullException(nameof(ofdInput));
        }

        if (ofdOutput is null)
        {
            throw new ArgumentNullException(nameof(ofdOutput));
        }

        if (provider is null)
        {
            throw new ArgumentNullException(nameof(provider));
        }

        options = SnapshotOptions(options ?? new OfdSignatureOptions());
        if (!OfdDigestAlgorithms.IsSupported(options.CheckMethod))
        {
            throw new NotSupportedException(
                $"Unsupported OFD digest algorithm: {options.CheckMethod}");
        }

        var archive = await new OfdPackageLoader()
            .LoadAsync(ofdInput, cancellationToken)
            .ConfigureAwait(false);
        var entries = archive.EntryNames.ToDictionary(
            name => name,
            name => archive.GetBytes(name),
            StringComparer.OrdinalIgnoreCase);
        if (!entries.TryGetValue("OFD.xml", out var ofdBytes))
        {
            throw new InvalidDataException("OFD.xml is missing.");
        }

        var ofd = OfdSignatureXml.ParseOrThrow(ofdBytes, "Could not parse OFD.xml.", LoadOptions.PreserveWhitespace, cancellationToken);
        ValidateExtensions(options, ofd);
        var documentBody = ofd
            .Descendants()
            .FirstOrDefault(element => element.Name.LocalName == "DocBody")
            ?? throw new InvalidDataException("OFD.xml has no DocBody.");
        var signaturesElement = documentBody
            .Elements()
            .FirstOrDefault(element => element.Name.LocalName == "Signatures");
        string signaturesPath;
        if (signaturesElement is null)
        {
            var documentRoot = documentBody
                .Elements()
                .FirstOrDefault(element => element.Name.LocalName == "DocRoot")
                ?.Value;
            if (string.IsNullOrWhiteSpace(documentRoot))
            {
                throw new InvalidDataException("OFD.xml has no DocRoot.");
            }

            var resolvedDocRoot = OfdSignaturePackagePaths.ResolveLocationOrThrow(
                "OFD.xml", documentRoot, entries.ContainsKey, "OFD.xml DocRoot path is unsafe or ambiguous.");
            signaturesPath =
                OfdSignaturePackagePaths.GetDirectoryPrefix(resolvedDocRoot) + "Signs/Signatures.xml";
            signaturesElement = new XElement(
                documentBody.Name.Namespace + "Signatures",
                "/" + signaturesPath);
            documentBody.Add(signaturesElement);
            entries["OFD.xml"] = SerializeXml(ofd);
        }
        else
        {
            signaturesPath = OfdSignaturePackagePaths.ResolveLocationOrThrow(
                "OFD.xml", signaturesElement.Value, entries.ContainsKey,
                "OFD.xml Signatures path is unsafe or ambiguous.");
        }

        XDocument signatures;
        if (entries.TryGetValue(signaturesPath, out var existingSignaturesBytes))
        {
            signatures = OfdSignatureXml.ParseOrThrow(
                existingSignaturesBytes, $"Could not parse {signaturesPath}.",
                LoadOptions.PreserveWhitespace, cancellationToken);
            EnsureListCanBeUpdated(entries, signatures, signaturesPath, cancellationToken);
        }
        else
        {
            signatures = new XDocument(
                new XDeclaration("1.0", "utf-8", null),
                new XElement(
                    documentBody.Name.Namespace + "Signatures",
                    new XElement(
                        documentBody.Name.Namespace + "MaxSignId",
                        "0")));
        }

        var listRoot = signatures.Root ??
            throw new InvalidDataException("Signatures.xml has no root element.");
        var signatureRecords = listRoot
            .Elements()
            .Where(element => element.Name.LocalName == "Signature")
            .ToList();
        var nextId = NextNumericId(signatureRecords);
        var signaturesDirectory = OfdSignaturePackagePaths.GetDirectoryPrefix(signaturesPath);
        var signDirectory = NextSignDirectory(
            entries.Keys,
            signaturesDirectory);
        var signaturePath = signDirectory + "/Signature.xml";
        var signedValuePath = signDirectory + "/SignedValue.dat";

        var record = new XElement(
            listRoot.Name.Namespace + "Signature",
            new XAttribute("ID", nextId),
            new XAttribute("Type", provider.SignatureType),
            new XAttribute(
                "BaseLoc",
                signaturePath.Substring(signaturesDirectory.Length)));
        if (options.RelativeSignatureId is not null)
        {
            var relativeId = options.RelativeSignatureId;
            var matchingBases = signatureRecords.Where(item => string.Equals(
                item.Attribute("ID")?.Value, relativeId, StringComparison.Ordinal)).ToArray();
            if (string.IsNullOrWhiteSpace(relativeId) || matchingBases.Length != 1)
                throw new InvalidDataException("Relative must identify exactly one existing signature in this list.");
            EnsureRelativeBaseExists(entries, matchingBases[0], signaturesPath, cancellationToken);
            record.SetAttributeValue("Relative", relativeId);
        }
        listRoot.Add(record);
        var maxSignId = listRoot
            .Elements()
            .FirstOrDefault(element => element.Name.LocalName == "MaxSignId");
        if (maxSignId is null)
        {
            listRoot.AddFirst(
                new XElement(listRoot.Name.Namespace + "MaxSignId", nextId));
        }
        else
        {
            maxSignId.Value = nextId.ToString();
        }

        entries[signaturesPath] = SerializeXml(signatures);
        var sealData = provider.SealData;
        var sealPath = sealData is { Length: > 0 } ? signDirectory + "/Seal.esl" : null;
        if (sealPath is not null)
        {
            entries[sealPath] =
                (byte[])sealData!.Clone();
        }

        var stamps = BuildStampAppearances(entries, ofd, documentBody, options,
            sealPath, nextId, cancellationToken);

        var selection = OfdSignatureFileSelection.Select(
            entries, ofd, signaturesPath, signaturePath, sealPath, options, cancellationToken);
        var protectedEntries = selection.Protected.ToDictionary(
            path => path, path => entries[path], StringComparer.OrdinalIgnoreCase);

        var signature = BuildSignatureXml(
            protectedEntries,
            signedValuePath,
            provider,
            sealPath,
            options,
            stamps);
        var signatureBytes = SerializeXml(signature);
        var propertyInformation = "/" + signaturePath;
        var signedValue = await provider
            .SignAsync(signatureBytes, propertyInformation, cancellationToken)
            .ConfigureAwait(false);
        if (signedValue is null || signedValue.Length == 0)
        {
            throw new InvalidDataException(
                "The signature provider returned an empty signed value.");
        }

        entries[signaturePath] = signatureBytes;
        entries[signedValuePath] = signedValue;
        await WritePackageAsync(entries, ofdOutput, cancellationToken)
            .ConfigureAwait(false);
        return new OfdSignatureCreationResult(
            selection.Protected.Select(path => "/" + path).ToArray(),
            selection.Unprotected.Concat(new[] { signaturePath, signedValuePath })
                .Select(path => "/" + path).OrderBy(path => path, StringComparer.Ordinal).ToArray());
    }

    private static XDocument BuildSignatureXml(
        IReadOnlyDictionary<string, byte[]> entries,
        string signedValuePath,
        IOfdSignatureProvider provider,
        string? sealPath,
        OfdSignatureOptions options,
        IReadOnlyList<XElement> stamps)
    {
        var ns = XNamespace.Get("http://www.ofdspec.org/2016");
        var references = new XElement(
            ns + "References",
            new XAttribute("CheckMethod", options.CheckMethod));
        foreach (var entry in entries.OrderBy(pair => pair.Key, StringComparer.Ordinal))
        {
            references.Add(
                new XElement(
                    ns + "Reference",
                    new XAttribute("FileRef", "/" + entry.Key),
                    new XElement(
                        ns + "CheckValue",
                        Convert.ToBase64String(
                            OfdDigestAlgorithms.Compute(
                                options.CheckMethod,
                                entry.Value)))));
        }

        var signedInfo = new XElement(
            ns + "SignedInfo",
            new XElement(
                ns + "Provider",
                new XAttribute("ProviderName", provider.ProviderName),
                new XAttribute("Company", provider.Company),
                new XAttribute("Version", provider.Version)),
            new XElement(ns + "SignatureMethod", provider.SignatureMethod));
        if (options.Parameters.Count > 0)
        {
            signedInfo.Add(new XElement(ns + "Parameters",
                options.Parameters.Select(parameter =>
                    new XElement(ns + "Parameter",
                        new XAttribute("Name", parameter.Name),
                        parameter.Type is null ? null : new XAttribute("Type", parameter.Type),
                        parameter.Value))));
        }
        signedInfo.Add(new XElement(
            ns + "SignatureDateTime",
            DateTime.UtcNow.ToString(
                "yyyy-MM-ddTHH:mm:ss'Z'",
                System.Globalization.CultureInfo.InvariantCulture)));
        if (sealPath is not null)
        {
            signedInfo.Add(
                new XElement(
                    ns + "Seal",
                    new XAttribute(
                        "BaseLoc",
                        "/" + sealPath)));
        }

        signedInfo.Add(references);
        foreach (var stamp in stamps) signedInfo.Add(stamp);
        return new XDocument(
            new XDeclaration("1.0", "utf-8", null),
            new XElement(
                ns + "Signature",
                signedInfo,
                new XElement(ns + "SignedValue", "/" + signedValuePath)));
    }

    private static void ValidateExtensions(OfdSignatureOptions options, XDocument ofd)
    {
        if (options.RelativeSignatureId is null && options.Parameters.Count == 0) return;
        if (!string.Equals(ofd.Root?.Attribute("Version")?.Value, "2.0", StringComparison.Ordinal))
            throw new NotSupportedException("Relative and Parameters require an OFD 2.0 document.");
        if (ofd.Root?.Name.NamespaceName != "http://www.ofdspec.org/2016")
            throw new NotSupportedException("OFD 2.0 signature extensions require the 2016 namespace.");
        var names = new HashSet<string>(StringComparer.Ordinal);
        foreach (var parameter in options.Parameters)
        {
            if (parameter is null || string.IsNullOrWhiteSpace(parameter.Name) ||
                parameter.Name.Length > 256 || parameter.Value.Length > 4096 ||
                parameter.Type?.Length > 256 || !names.Add(parameter.Name))
                throw new InvalidDataException("Invalid or duplicate signature Parameter name/value/type.");
        }
    }

    private static OfdSignatureOptions SnapshotOptions(OfdSignatureOptions source)
    {
        var copy = new OfdSignatureOptions
        {
            CheckMethod = source.CheckMethod,
            ProtectSignatureList = source.ProtectSignatureList,
            ProtectFile = source.ProtectFile,
            RelativeSignatureId = source.RelativeSignatureId
        };
        foreach (var parameter in source.Parameters) copy.Parameters.Add(parameter);
        foreach (var stamp in source.StampAppearances)
            copy.StampAppearances.Add(stamp?.Snapshot()
                ?? throw new InvalidDataException("Stamp appearance placement cannot be null."));
        return copy;
    }

    private static void EnsureRelativeBaseExists(
        IReadOnlyDictionary<string, byte[]> entries, XElement record, string signaturesPath,
        CancellationToken cancellationToken)
    {
        var baseLocation = record.Attribute("BaseLoc")?.Value;
        if (string.IsNullOrWhiteSpace(baseLocation))
            throw new InvalidDataException("Relative base has no Signature.xml location.");
        var basePath = OfdSignaturePackagePaths.ResolveLocationOrThrow(
            signaturesPath, baseLocation, entries.ContainsKey,
            "Relative base Signature.xml path is unsafe or ambiguous.");
        if (!entries.TryGetValue(basePath, out var bytes) || bytes.Length == 0)
            throw new InvalidDataException("Relative base Signature.xml is missing.");
        var baseSignature = OfdSignatureXml.ParseOrThrow(
            bytes, $"Could not parse {basePath}.", LoadOptions.PreserveWhitespace, cancellationToken);
        var valueLocation = baseSignature.Descendants()
            .FirstOrDefault(element => element.Name.LocalName == "SignedValue")?.Value;
        if (string.IsNullOrWhiteSpace(valueLocation))
            throw new InvalidDataException("Relative base has no SignedValue location.");
        var valuePath = OfdSignaturePackagePaths.ResolveLocationOrThrow(
            basePath, valueLocation, entries.ContainsKey,
            "Relative base SignedValue path is unsafe or ambiguous.");
        if (!entries.TryGetValue(valuePath, out var value) || value.Length == 0)
            throw new InvalidDataException("Relative base SignedValue is missing.");
    }

    private static void EnsureListCanBeUpdated(
        IReadOnlyDictionary<string, byte[]> entries,
        XDocument signatures,
        string signaturesPath,
        CancellationToken cancellationToken)
    {
        foreach (var record in signatures
            .Descendants()
            .Where(element => element.Name.LocalName == "Signature"))
        {
            var baseLocation = record.Attribute("BaseLoc")?.Value;
            if (string.IsNullOrWhiteSpace(baseLocation))
            {
                continue;
            }

            var signaturePath = OfdSignaturePackagePaths.ResolveLocationOrThrow(
                signaturesPath, baseLocation, entries.ContainsKey,
                "Existing signature BaseLoc path is unsafe or ambiguous.");
            if (!entries.TryGetValue(signaturePath, out var signatureBytes))
            {
                continue;
            }

            var signature = OfdSignatureXml.ParseOrThrow(
                signatureBytes, $"Could not parse {signaturePath}.", LoadOptions.PreserveWhitespace, cancellationToken);
            var protectsList = signature
                .Descendants()
                .Where(element => element.Name.LocalName == "Reference")
                .Any(element =>
                {
                    var fileRef = element.Attribute("FileRef")?.Value;
                    if (!OfdSignaturePackagePaths.TryResolveRootFileRef(
                            fileRef, entries.ContainsKey, out var resolvedRef, out var isUnsafe, out var isAmbiguous) ||
                        isUnsafe || isAmbiguous)
                    {
                        throw new InvalidDataException(
                            $"Cannot append signature when existing signature /{signaturePath} has an unsafe or ambiguous FileRef.");
                    }

                    return string.Equals(
                        resolvedRef,
                        signaturesPath,
                        StringComparison.OrdinalIgnoreCase);
                });
            if (protectsList)
            {
                throw new InvalidOperationException(
                    $"The existing signature '{signaturePath}' protects " +
                    $"{signaturesPath}; appending would invalidate it.");
            }
        }
    }

    private static int NextNumericId(IReadOnlyCollection<XElement> records)
    {
        var max = 0;
        foreach (var value in records.Select(record => record.Attribute("ID")?.Value))
        {
            if (int.TryParse(value, out var parsed))
            {
                max = Math.Max(max, parsed);
            }
        }

        return checked(max + 1);
    }

    private static string NextSignDirectory(
        IEnumerable<string> entryNames,
        string signaturesDirectory)
    {
        var index = 0;
        while (entryNames.Any(name => name.StartsWith(
            signaturesDirectory + "Sign_" + index + "/",
            StringComparison.OrdinalIgnoreCase)))
        {
            index++;
        }

        // signaturesDirectory already includes the trailing slash when non-empty.
        return signaturesDirectory + "Sign_" + index;
    }

    private static async Task WritePackageAsync(
        IReadOnlyDictionary<string, byte[]> entries,
        Stream output,
        CancellationToken cancellationToken)
    {
        using var archive = new ZipArchive(
            output,
            ZipArchiveMode.Create,
            leaveOpen: true);
        foreach (var entry in entries.OrderBy(
            pair => pair.Key,
            StringComparer.Ordinal))
        {
            cancellationToken.ThrowIfCancellationRequested();
            var zipEntry = archive.CreateEntry(
                entry.Key,
                CompressionLevel.Optimal);
            using var stream = zipEntry.Open();
            await stream
                .WriteAsync(
                    entry.Value,
                    0,
                    entry.Value.Length,
                    cancellationToken)
                .ConfigureAwait(false);
        }
    }

    private static byte[] SerializeXml(XDocument document)
    {
        using var stream = new MemoryStream();
        using (var writer = XmlWriter.Create(
            stream,
            new XmlWriterSettings
            {
                Encoding = new UTF8Encoding(false),
                Indent = false,
                OmitXmlDeclaration = false
            }))
        {
            document.Save(writer);
        }

        return stream.ToArray();
    }
}
