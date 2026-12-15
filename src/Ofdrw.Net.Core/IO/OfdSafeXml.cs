using System;
using System.IO;
using System.Threading;
using System.Xml;
using System.Xml.Linq;

namespace Ofdrw.Net.Core.IO;

/// <summary>
/// Parses XML payloads with strict size, depth, entity, and DTD limits without retaining unintended whitespace.
/// </summary>
internal static class OfdSafeXml
{
    internal static XDocument Parse(
        byte[] bytes,
        long maxBytes,
        int maxDepth,
        LoadOptions loadOptions = LoadOptions.None,
        CancellationToken cancellationToken = default)
    {
        if (bytes is null) throw new ArgumentNullException(nameof(bytes));
        if (maxBytes <= 0) throw new ArgumentOutOfRangeException(nameof(maxBytes));
        if (maxDepth <= 0) throw new ArgumentOutOfRangeException(nameof(maxDepth));

        cancellationToken.ThrowIfCancellationRequested();
        if (bytes.LongLength > maxBytes)
        {
            throw new InvalidDataException($"XML entry exceeds maximum size of {maxBytes} bytes.");
        }

        // XDocument.Load(XmlReader, LoadOptions) ignores LoadOptions.PreserveWhitespace;
        // XmlReaderSettings.IgnoreWhitespace is what controls insignificant whitespace nodes.
        var settings = new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            IgnoreWhitespace = (loadOptions & LoadOptions.PreserveWhitespace) == 0,
            MaxCharactersInDocument = maxBytes,
            MaxCharactersFromEntities = 1
        };

        using var stream = new MemoryStream(bytes, writable: false);
        using (var depthReader = XmlReader.Create(stream, settings))
        {
            while (depthReader.Read())
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (depthReader.Depth > maxDepth)
                {
                    throw new InvalidDataException($"XML nesting depth exceeds {maxDepth}.");
                }
            }
        }

        stream.Position = 0;
        using var documentReader = XmlReader.Create(stream, settings);
        return XDocument.Load(documentReader, loadOptions);
    }
}
