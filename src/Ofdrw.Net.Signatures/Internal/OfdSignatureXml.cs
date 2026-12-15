using System;
using System.IO;
using System.Threading;
using System.Xml.Linq;
using Ofdrw.Net.Core.IO;

namespace Ofdrw.Net.Signatures.Internal;

/// <summary>
/// Provides bounded, DTD-prohibited XML loading and sniffing helpers for signature processing.
/// </summary>
internal static class OfdSignatureXml
{
    internal const int MaxXmlBytes = 16 * 1024 * 1024;
    internal const int MaxXmlDepth = 256;

    internal static bool IsXmlCandidate(string path, byte[] bytes, CancellationToken cancellationToken = default) =>
        path.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) ||
        OfdXmlContentProbe.LooksLikeXml(bytes, cancellationToken) ||
        (bytes.Length >= 2 &&
         ((bytes[0] == 0xFF && bytes[1] == 0xFE) ||
          (bytes[0] == 0xFE && bytes[1] == 0xFF)));

    internal static XDocument Parse(
        byte[] bytes,
        LoadOptions loadOptions,
        CancellationToken cancellationToken) =>
        OfdSafeXml.Parse(bytes, MaxXmlBytes, MaxXmlDepth, loadOptions, cancellationToken);

    internal static XDocument ParseOrThrow(
        byte[] bytes,
        string errorMessage,
        LoadOptions loadOptions,
        CancellationToken cancellationToken)
    {
        try
        {
            return Parse(bytes, loadOptions, cancellationToken);
        }
        catch (Exception exception) when (exception is not OperationCanceledException)
        {
            throw new InvalidDataException(errorMessage, exception);
        }
    }
}
