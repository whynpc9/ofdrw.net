using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Ofdrw.Net.Converter.Abstractions.Interfaces;
using Ofdrw.Net.Core.Constants;
using Ofdrw.Net.Converter.Pdf.Internal;
using Ofdrw.Net.Core.Models;
using Ofdrw.Net.Core.IO;
using Ofdrw.Net.Packaging;
using UglyToad.PdfPig;

namespace Ofdrw.Net.Converter.Pdf.Converters;

/// <summary>
/// Converts PDF to dual-layer OFD. By default each page is rasterized
/// (Docnet/Pdfium, with optional <c>pdftoppm</c>) for visual fidelity and
/// extractable PDF words are retained as transparent OFD text objects.
/// </summary>
public sealed class PdfToOfdConverter : IPdfToOfdConverter
{
    private readonly PdfToOfdOptions _options;

    /// <summary>
    /// Initializes a converter with default options (page rasterization required).
    /// </summary>
    public PdfToOfdConverter()
        : this(new PdfToOfdOptions())
    {
    }

    /// <summary>
    /// Initializes a converter with the supplied options.
    /// </summary>
    public PdfToOfdConverter(PdfToOfdOptions options)
    {
        _options = options ?? throw new ArgumentNullException(nameof(options));
        if (_options.MaxTextObjectsPerPage <= 0 || _options.MaxInputBytes <= 0 ||
            _options.MaxPageCount <= 0 || _options.MaxRasterizedPixelsPerPage <= 0 ||
            _options.MaxTotalImageBytes <= 0 || _options.ExternalRasterizationTimeout <= TimeSpan.Zero ||
            _options.MaxBookmarkCount <= 0 || _options.MaxBookmarkDepth <= 0 || _options.MaxAttachmentCount <= 0 ||
            _options.MaxAttachmentBytes <= 0 || _options.MaxTotalAttachmentBytes <= 0)
        {
            throw new ArgumentOutOfRangeException(
                nameof(options),
                "PDF conversion limits and external timeout must be greater than zero.");
        }
        if (_options.RightToLeftTextImport is not (PdfRightToLeftTextImport.Reject or PdfRightToLeftTextImport.VisualLineProfile) ||
            _options.RightToLeftBaseDirection is not (PdfTextBaseDirection.Auto or PdfTextBaseDirection.LeftToRight or PdfTextBaseDirection.RightToLeft))
            throw new ArgumentOutOfRangeException(nameof(options), "Right-to-left import options must be defined values.");
    }

    /// <inheritdoc />
    public async Task ConvertAsync(
        Stream pdfInput, Stream ofdOutput, IReadOnlyList<int>? pages = null,
        CancellationToken cancellationToken = default)
    {
        _ = await ConvertWithResultAsync(pdfInput, ofdOutput, pages, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Converts a PDF and returns the actual page selection and rasterizer diagnostics.</summary>
    public async Task<PdfConversionResult> ConvertWithResultAsync(
        Stream pdfInput, Stream ofdOutput, IReadOnlyList<int>? pages = null,
        CancellationToken cancellationToken = default)
    {
        if (pdfInput is null) throw new ArgumentNullException(nameof(pdfInput));
        if (ofdOutput is null) throw new ArgumentNullException(nameof(ofdOutput));
        // Owner-only directory: the staged file is a plaintext copy of the caller's PDF.
        var tempDirectory = PrivateTemporaryDirectory.Create("ofdrw-net-");
        var tempPdfPath = Path.Combine(tempDirectory, "input.pdf");
        try
        {
            using (var staged = File.Create(tempPdfPath))
                await BoundedStreamCopy.CopyAsync(pdfInput, staged, _options.MaxInputBytes, "PDF input", cancellationToken).ConfigureAwait(false);
            var converted = await ConvertFileToPackageAsync(tempPdfPath, pages, cancellationToken).ConfigureAwait(false);
            await new OfdPackageWriter().WriteAsync(converted.Package, ofdOutput, cancellationToken).ConfigureAwait(false);
            return converted.Result;
        }
        finally
        {
            try { File.Delete(tempPdfPath); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
            PrivateTemporaryDirectory.TryDelete(tempDirectory);
        }
    }

    // The DOCX dual-layer pipeline can add original OpenXML text before the only
    // ZIP write, without staging a second PDF or serializing/re-reading an OFD.
    internal async Task<PdfToOfdPackageResult> ConvertFileToPackageAsync(
        string pdfPath,
        IReadOnlyList<int>? pages,
        CancellationToken cancellationToken,
        string? targetNamespaceOverride = null)
    {
        using var session = new StagedPdfImportSession(pdfPath, _options, targetNamespaceOverride);
        return await session.ImportPackageAsync(pages, cancellationToken).ConfigureAwait(false);
    }

    internal static void InvokeAddTextFallbackPage(
        OfdPage page,
        UglyToad.PdfPig.Content.Page pdfPage,
        double widthMm,
        double heightMm,
        int index) =>
        AddTextFallbackPage(page, pdfPage, widthMm, heightMm, index);

    private static void AddTextFallbackPage(
        OfdPage page,
        UglyToad.PdfPig.Content.Page pdfPage,
        double widthMm,
        double heightMm,
        int index)
    {
        // Outside the best-effort catch: rejection must not become a placeholder.
        PdfImportReadingOrder.Validate(pdfPage);
        var words = string.Empty;
        try
        {
            words = string.Join(" ", pdfPage.GetWords().Select(x => x.Text).Where(x => !string.IsNullOrWhiteSpace(x)));
        }
        catch
        {
            words = string.Empty;
        }

        if (!string.IsNullOrWhiteSpace(words))
        {
            page.Elements.Add(new OfdTextElement
            {
                XMillimeters = 10,
                YMillimeters = 12,
                WidthMillimeters = Math.Max(widthMm - 20, 10),
                HeightMillimeters = Math.Max(heightMm - 20, 10),
                FontName = "SimSun",
                FontSizeMillimeters = 4,
                Text = words
            });
        }
        else
        {
            page.Elements.Add(new OfdTextElement
            {
                XMillimeters = 10,
                YMillimeters = 12,
                WidthMillimeters = Math.Max(widthMm - 20, 10),
                HeightMillimeters = 8,
                FontName = "SimSun",
                FontSizeMillimeters = 4,
                Text = $"[fallback] page {index + 1} rendered as placeholder"
            });
        }
    }
}
