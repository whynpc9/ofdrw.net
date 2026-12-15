using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Ofdrw.Net.Converter.Pdf.Converters;
using Ofdrw.Net.Core.Constants;
using Ofdrw.Net.Core.Models;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;

namespace Ofdrw.Net.Converter.Pdf.Internal;

internal sealed class StagedPdfPageImportResult
{
    internal StagedPdfPageImportResult(
        OfdPage page,
        long imageBytes,
        bool hasAnnotationAppearances,
        IReadOnlyList<string> diagnostics)
    {
        Page = page;
        ImageBytes = imageBytes;
        HasAnnotationAppearances = hasAnnotationAppearances;
        Diagnostics = diagnostics;
    }

    internal OfdPage Page { get; }
    internal long ImageBytes { get; }
    internal bool HasAnnotationAppearances { get; }
    internal IReadOnlyList<string> Diagnostics { get; }
}

/// <summary>
/// Owns one staged <see cref="PdfDocument"/> and rasterizer pair so multi-page imports and whole-page vector
/// fallbacks import directly to <see cref="OfdPage"/> models without intermediate ZIP/XML round-trips.
/// </summary>
internal sealed class StagedPdfImportSession : IDisposable
{
    private readonly string _pdfPath;
    private readonly PdfToOfdOptions _options;
    private readonly string _targetNamespace;
    private readonly PdfDocument _document;
    private readonly DocnetPdfRasterizer _docnet;
    private readonly PdfToPpmRasterizer _external = new();
    private readonly Dictionary<int, (byte[]? Image, bool HasAnnotationAppearances)> _renderedPages = new();
    private bool _disposed;

    internal StagedPdfImportSession(
        string pdfPath,
        PdfToOfdOptions options,
        string? targetNamespaceOverride = null)
    {
        _pdfPath = pdfPath ?? throw new ArgumentNullException(nameof(pdfPath));
        _options = options ?? throw new ArgumentNullException(nameof(options));
        if (new FileInfo(pdfPath).Length > _options.MaxInputBytes)
        {
            throw new InvalidDataException("PDF input exceeds the configured input size limit.");
        }

        _targetNamespace = string.IsNullOrWhiteSpace(targetNamespaceOverride)
            ? (string.IsNullOrWhiteSpace(_options.Namespace) ? OfdConstants.StandardNamespace : _options.Namespace)
            : targetNamespaceOverride!;

        _document = PdfDocument.Open(pdfPath);
        try
        {
            _docnet = new DocnetPdfRasterizer(pdfPath, _options.Dpi, _options.MaxRasterizedPixelsPerPage);
        }
        catch
        {
            _document.Dispose();
            throw;
        }
    }

    internal async Task<StagedPdfPageImportResult> ImportPageAsync(
        int zeroBasedPageIndex,
        long remainingImageBytes,
        CancellationToken cancellationToken)
    {
        if (_disposed) throw new ObjectDisposedException(nameof(StagedPdfImportSession));
        cancellationToken.ThrowIfCancellationRequested();
        if (remainingImageBytes <= 0)
        {
            throw new InvalidDataException("PDF accumulated image byte limit exceeded.");
        }

        var diagnostics = new List<string>();
        var result = await ImportPageCoreAsync(
            zeroBasedPageIndex,
            targetPageIndex: 0,
            remainingImageBytes,
            chargeCachedImageAgainstRemaining: true,
            diagnostics,
            cancellationToken).ConfigureAwait(false);

        return new StagedPdfPageImportResult(
            result.Page,
            result.AddedImageBytes,
            result.HasAnnotationAppearances,
            diagnostics.AsReadOnly());
    }

    internal async Task<PdfToOfdPackageResult> ImportPackageAsync(
        IReadOnlyList<int>? pages,
        CancellationToken cancellationToken)
    {
        if (_disposed) throw new ObjectDisposedException(nameof(StagedPdfImportSession));
        cancellationToken.ThrowIfCancellationRequested();
        if (_document.NumberOfPages > _options.MaxPageCount)
        {
            throw new InvalidDataException("PDF exceeds the configured source page limit.");
        }

        var selected = OfdPageSelection.Normalize(_document.NumberOfPages, pages, cancellationToken);
        if (selected.Count > _options.MaxPageCount)
        {
            throw new InvalidDataException("PDF selection exceeds the configured output page limit.");
        }

        var diagnostics = new List<string>();
        var package = new OfdDocumentPackage
        {
            Options = new OfdDocumentOptions
            {
                DocumentId = "Doc_0",
                Namespace = _targetNamespace,
                Metadata = new OfdMetadata
                {
                    Title = "PDF document",
                    Creator = "Ofdrw.Net PdfToOfdConverter",
                    CreationDate = DateTimeOffset.UtcNow,
                    ModificationDate = DateTimeOffset.UtcNow
                }
            }
        };

        long imageBytes = 0;
        var drawAttachmentPins = new List<bool>();
        var rasterizedAnnotationAppearances = new List<bool>();
        foreach (var index in selected)
        {
            var remaining = _options.MaxTotalImageBytes - imageBytes;
            var imported = await ImportPageCoreAsync(
                index,
                targetPageIndex: package.Pages.Count,
                remaining,
                chargeCachedImageAgainstRemaining: false,
                diagnostics,
                cancellationToken).ConfigureAwait(false);
            imageBytes += imported.AddedImageBytes;
            rasterizedAnnotationAppearances.Add(imported.HasAnnotationAppearances);
            drawAttachmentPins.Add(!imported.HasAnnotationAppearances);
            package.Pages.Add(imported.Page);
        }

        PdfImportMetadataMigrator.Apply(_document, package, selected, _options, cancellationToken, drawAttachmentPins);
        return new PdfToOfdPackageResult(
            package,
            new PdfConversionResult(_document.NumberOfPages, selected, diagnostics, rasterizedAnnotationAppearances));
    }

    private async Task<(OfdPage Page, long AddedImageBytes, bool HasAnnotationAppearances)> ImportPageCoreAsync(
        int zeroBasedPageIndex,
        int targetPageIndex,
        long remainingImageBytes,
        bool chargeCachedImageAgainstRemaining,
        IList<string> diagnostics,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var pdfPage = _document.GetPage(zeroBasedPageIndex + 1);
        ValidatePageDimensions(pdfPage.Width, pdfPage.Height);
        var page = new OfdPage
        {
            Index = targetPageIndex,
            WidthMillimeters = PointsToMillimeters(pdfPage.Width),
            HeightMillimeters = PointsToMillimeters(pdfPage.Height)
        };

        long addedImageBytes = 0;
        if (!_renderedPages.TryGetValue(zeroBasedPageIndex, out var rendered))
        {
            rendered = await TryRasterizePageAsync(zeroBasedPageIndex, diagnostics, cancellationToken).ConfigureAwait(false);
            if (rendered.Image is not null)
            {
                if (rendered.Image.Length > remainingImageBytes)
                {
                    throw new InvalidDataException("PDF exceeds the configured accumulated image byte limit.");
                }

                addedImageBytes = rendered.Image.Length;
                _renderedPages.Add(zeroBasedPageIndex, rendered);
            }
            else
            {
                _renderedPages.Add(zeroBasedPageIndex, rendered);
            }
        }
        else if (chargeCachedImageAgainstRemaining && rendered.Image is not null)
        {
            if (rendered.Image.Length > remainingImageBytes)
            {
                throw new InvalidDataException("PDF exceeds the configured accumulated image byte limit.");
            }

            addedImageBytes = rendered.Image.Length;
        }

        var hasAnnotationAppearances = rendered.Image is not null && rendered.HasAnnotationAppearances;
        if (rendered.Image is not null)
        {
            page.Elements.Add(new OfdImageElement
            {
                WidthMillimeters = page.WidthMillimeters,
                HeightMillimeters = page.HeightMillimeters,
                Data = rendered.Image,
                MediaType = "image/png",
                FileName = $"pdf_page_{zeroBasedPageIndex + 1}.png"
            });
            AddSemanticTextLayer(page, pdfPage, cancellationToken);
        }
        else if (_options.RequireRasterization)
        {
            throw new InvalidOperationException($"Failed to rasterize PDF page {zeroBasedPageIndex + 1}. " + string.Join("; ", diagnostics));
        }
        else
        {
            PdfToOfdConverter.InvokeAddTextFallbackPage(page, pdfPage, page.WidthMillimeters, page.HeightMillimeters, zeroBasedPageIndex);
            AddDiagnostic(diagnostics, $"Page {zeroBasedPageIndex + 1}: rendered as a text/placeholder fallback.");
        }

        return (page, addedImageBytes, hasAnnotationAppearances);
    }

    private void ValidatePageDimensions(double widthPoints, double heightPoints)
    {
        var dpi = Math.Max(72, Math.Min(_options.Dpi, 300));
        var width = Math.Ceiling(widthPoints * dpi / 72d);
        var height = Math.Ceiling(heightPoints * dpi / 72d);
        if (!(width > 0) || !(height > 0) || width > int.MaxValue || height > int.MaxValue ||
            width * height > _options.MaxRasterizedPixelsPerPage)
        {
            throw new InvalidDataException("PDF page exceeds the configured decoded pixel limit or has invalid dimensions.");
        }
    }

    private void AddSemanticTextLayer(
        OfdPage page,
        Page pdfPage,
        CancellationToken cancellationToken)
    {
        if (_options.TextLayerMode == PdfTextLayerMode.None)
        {
            return;
        }

        PdfRtlVisualLineImport.ImportedPage? rtl = null;
        if (_options.RightToLeftTextImport == PdfRightToLeftTextImport.Reject || !PdfImportReadingOrder.ContainsRightToLeft(pdfPage))
            PdfImportReadingOrder.Validate(pdfPage);
        else
            rtl = PdfRtlVisualLineImport.Import(_document, pdfPage, _options.RightToLeftBaseDirection, _options.MaxTextObjectsPerPage, cancellationToken);
        var words = pdfPage.GetWords()
            .Where(word => !string.IsNullOrWhiteSpace(word.Text))
            .ToList();
        if (rtl is not null)
        {
            words = words.Where(word =>
            {
                var owned = word.Letters.Count(letter => rtl.Consumed.Contains(letter));
                if (owned != 0 && owned != word.Letters.Count(letter => !string.IsNullOrWhiteSpace(letter.Value)))
                    throw PdfImportReadingOrder.ProfileRejection(pdfPage.Number,
                        "a word joins a right-to-left line with text on another baseline.");
                return owned == 0;
            }).ToList();
        }

        var total = words.Count + (rtl?.Lines.Sum(line => line.Count) ?? 0);
        if (total > _options.MaxTextObjectsPerPage)
        {
            throw new InvalidDataException(
                $"PDF page {pdfPage.Number} contains {total} text objects, " +
                $"which exceeds the configured limit of {_options.MaxTextObjectsPerPage}.");
        }

        var entries = new List<(double Baseline, OfdTextElement Element)>(total);
        foreach (var word in words)
        {
            var bounds = word.BoundingBox;
            var x = PointsToMillimeters(bounds.Left);
            var y = PointsToMillimeters(pdfPage.Height - bounds.Top);
            var width = Math.Max(PointsToMillimeters(bounds.Width), 0.1d);
            var height = Math.Max(PointsToMillimeters(bounds.Height), 0.1d);
            var fontSize = word.Letters.Count > 0
                ? PointsToMillimeters(word.Letters.Max(letter => letter.FontSize))
                : height;
            if (double.IsNaN(fontSize) || double.IsInfinity(fontSize) || fontSize <= 0)
            {
                fontSize = height;
            }

            entries.Add((word.Letters.Count > 0 ? word.Letters[0].StartBaseLine.Y : bounds.Bottom, new OfdTextElement
            {
                LayerId = "semantic-text",
                LayerType = "Foreground",
                XMillimeters = x,
                YMillimeters = y,
                WidthMillimeters = width,
                HeightMillimeters = height,
                FontName = NormalizeFontName(word.FontName),
                FontSizeMillimeters = Math.Max(fontSize, 0.1d),
                FillColor = new OfdColor(0, 0, 0, 0),
                Text = word.Text + " "
            }));
        }

        if (rtl is not null)
        {
            foreach (var line in rtl.Lines)
                foreach (var word in line)
                    entries.Add((word.Baseline, CreatePositionedWord(word, pdfPage.Height)));
            entries = entries.Select((entry, index) => (entry, index))
                .OrderByDescending(item => item.entry.Baseline).ThenBy(item => item.index)
                .Select(item => item.entry).ToList();
        }
        foreach (var entry in entries) page.Elements.Add(entry.Element);
    }

    private static OfdTextElement CreatePositionedWord(PdfRtlVisualLineImport.ImportedWord word, double pageHeight)
    {
        static double Round(double value) => Math.Round(value, 3, MidpointRounding.AwayFromZero);
        var left = PointsToMillimeters(word.Left);
        var positions = word.Origins.Select(origin => Round(PointsToMillimeters(origin) - left)).ToArray();
        var deltas = new string[positions.Length - 1];
        for (var index = 0; index < deltas.Length; index++)
            deltas[index] = Round(positions[index + 1] - positions[index]).ToString("0.###", CultureInfo.InvariantCulture);
        var element = new OfdTextElement
        {
            LayerId = "semantic-text",
            LayerType = "Foreground",
            XMillimeters = left,
            YMillimeters = PointsToMillimeters(pageHeight - word.Top),
            WidthMillimeters = Math.Max(PointsToMillimeters(word.Right - word.Left), 0.1d),
            HeightMillimeters = Math.Max(PointsToMillimeters(word.Top - word.Bottom), 0.1d),
            FontName = NormalizeFontName(word.FontName),
            FontSizeMillimeters = Math.Max(PointsToMillimeters(word.PointSize), 0.1d),
            FillColor = new OfdColor(0, 0, 0, 0),
            Text = word.Text
        };
        element.Runs.Add(new OfdTextRun
        {
            Text = word.Text,
            XMillimeters = positions[0],
            YMillimeters = Round(PointsToMillimeters(word.Top - word.Baseline)),
            DeltaX = string.Join(" ", deltas)
        });
        return element;
    }

    private static string NormalizeFontName(string? fontName)
    {
        if (string.IsNullOrWhiteSpace(fontName))
        {
            return "SimSun";
        }

        var normalized = fontName!.Trim();
        var subsetSeparator = normalized.IndexOf('+');
        if (subsetSeparator == 6 && normalized
            .Substring(0, subsetSeparator)
            .All(character => character >= 'A' && character <= 'Z'))
        {
            normalized = normalized.Substring(subsetSeparator + 1);
        }

        return string.IsNullOrWhiteSpace(normalized) ? "SimSun" : normalized;
    }

    private async Task<(byte[]? Image, bool HasAnnotationAppearances)> TryRasterizePageAsync(
        int pageIndex,
        IList<string> diagnostics,
        CancellationToken cancellationToken)
    {
        async Task<byte[]?> ExternalAsync()
        {
            try
            {
                var image = await _external.TryRasterizePageAsync(
                    _pdfPath,
                    pageIndex,
                    cancellationToken,
                    _options.Dpi,
                    _options.ExternalRasterizationTimeout,
                    _options.CopyBookmarks || _options.CopyAttachments || _options.RasterizeCropBox).ConfigureAwait(false);
                if (image is null) AddDiagnostic(diagnostics, $"Page {pageIndex + 1}: pdftoppm failed: {_external.LastFailure}");
                return image;
            }
            catch (TimeoutException exception)
            {
                AddDiagnostic(diagnostics, $"Page {pageIndex + 1}: {exception.Message}");
                return null;
            }
        }

        async Task<byte[]?> DocnetAsync()
        {
            var image = await _docnet.TryRasterizePageAsync(pageIndex, cancellationToken).ConfigureAwait(false);
            if (image is null) AddDiagnostic(diagnostics, $"Page {pageIndex + 1}: PDFium unavailable: {_docnet.LastFailure}");
            return image;
        }

        if (_options.PreferExternalPdfToPpm)
        {
            var externalImage = await ExternalAsync().ConfigureAwait(false);
            if (externalImage is not null) return (externalImage, true);
            return (await DocnetAsync().ConfigureAwait(false), false);
        }

        var docnetImage = await DocnetAsync().ConfigureAwait(false);
        if (docnetImage is not null) return (docnetImage, false);
        var fallbackImage = await ExternalAsync().ConfigureAwait(false);
        return (fallbackImage, fallbackImage is not null);
    }

    private static void AddDiagnostic(IList<string> diagnostics, string message)
    {
        if (diagnostics.Count < 100) diagnostics.Add(message.Length > 4096 ? message.Substring(0, 4096) + " [truncated]" : message);
        else if (diagnostics.Count == 100) diagnostics.Add("Additional rasterizer diagnostics omitted.");
    }

    private static double PointsToMillimeters(double points) => points * 25.4d / 72d;

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        _docnet.Dispose();
        _document.Dispose();
    }
}
