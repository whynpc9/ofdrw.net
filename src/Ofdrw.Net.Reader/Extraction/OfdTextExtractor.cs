using System;
using System.Collections.Generic;
using System.Linq;
using Ofdrw.Net.Core.Models;

namespace Ofdrw.Net.Reader.Extraction;

/// <summary>
/// Extracts logical text from the strongly typed page model.
/// </summary>
public sealed class OfdTextExtractor
{
    public IReadOnlyList<string> ExtractPages(
        OfdDocumentPackage package,
        bool includeTemplates = false)
    {
        if (package is null)
        {
            throw new ArgumentNullException(nameof(package));
        }

        var material = new OfdModelMaterialization(new OfdModelLimits());
        OfdAnnotationContract.Validate(package, material, default);
        OfdCompositeGraph.Validate(package, material, default);
        return package.Pages
            .OrderBy(page => page.Index)
            .Select(page => ExtractPage(page, includeTemplates, material, package.Options.Namespace))
            .ToList();
    }

    public string Extract(
        OfdDocumentPackage package,
        bool includeTemplates = false,
        string pageSeparator = "\f")
    {
        return string.Join(pageSeparator, ExtractPages(package, includeTemplates));
    }

    /// <summary>
    /// Visible text objects per page, in the same reading order <see cref="ExtractPages"/> uses (top to bottom, then
    /// left to right), each with its source object ID so callers can bind custom tags (<c>ObjectRef</c>) to the text
    /// they label. Composite objects and annotation appearances are expanded as for <see cref="ExtractPages"/>.
    /// </summary>
    public IReadOnlyList<OfdTextObjectText> ExtractObjects(
        OfdDocumentPackage package,
        bool includeTemplates = false)
    {
        if (package is null)
        {
            throw new ArgumentNullException(nameof(package));
        }

        var material = new OfdModelMaterialization(new OfdModelLimits());
        OfdAnnotationContract.Validate(package, material, default);
        OfdCompositeGraph.Validate(package, material, default);
        var result = new List<OfdTextObjectText>();
        foreach (var page in package.Pages.OrderBy(page => page.Index))
        {
            // The same line grouping as ExtractPage: rounded-Y lines, each read left to right.
            var placed = OfdPageDrawOrder.Placed(page, package.Options.Namespace, material, default, includeTemplates)
                .OfType<OfdTextElement>()
                .Where(OfdGraphicXmlContract.IsVisible)
                .OrderBy(element => element.YMillimeters)
                .ThenBy(element => element.XMillimeters)
                .GroupBy(element => Math.Round(element.YMillimeters, 1))
                .SelectMany(line => line.OrderBy(element => element.XMillimeters));
            foreach (var element in placed)
                result.Add(new OfdTextObjectText(page.Index, page.Id, element.ObjectId,
                    OfdTextRenderProjection.LogicalText(element, material, default),
                    element.XMillimeters, element.YMillimeters, element.LayerType));
        }
        return result;
    }

    /// <summary>Extracts per-page text together with the ordered visible text objects for each page.</summary>
    public IReadOnlyList<OfdPageText> ExtractPageDetails(
        OfdDocumentPackage package,
        bool includeTemplates = false)
    {
        if (package is null)
        {
            throw new ArgumentNullException(nameof(package));
        }

        var material = new OfdModelMaterialization(new OfdModelLimits());
        OfdAnnotationContract.Validate(package, material, default);
        OfdCompositeGraph.Validate(package, material, default);
        var result = new List<OfdPageText>();
        foreach (var page in package.Pages.OrderBy(item => item.Index))
        {
            var placed = OfdPageDrawOrder.Placed(page, package.Options.Namespace, material, default, includeTemplates)
                .OfType<OfdTextElement>()
                .Where(OfdGraphicXmlContract.IsVisible)
                .OrderBy(element => element.YMillimeters)
                .ThenBy(element => element.XMillimeters)
                .GroupBy(element => Math.Round(element.YMillimeters, 1))
                .ToArray();

            var objects = new List<OfdTextObjectText>();
            var lines = new List<string>(placed.Length);
            foreach (var line in placed)
            {
                var lineBuffer = new System.Text.StringBuilder();
                foreach (var element in line.OrderBy(item => item.XMillimeters))
                {
                    var text = OfdTextRenderProjection.LogicalText(element, material, default);
                    lineBuffer.Append(text);
                    objects.Add(new OfdTextObjectText(
                        page.Index,
                        page.Id,
                        element.ObjectId,
                        text,
                        element.XMillimeters,
                        element.YMillimeters,
                        element.LayerType));
                }

                lines.Add(lineBuffer.ToString());
            }

            result.Add(new OfdPageText(
                page.Index,
                page.Id,
                page.WidthMillimeters,
                page.HeightMillimeters,
                string.Join(Environment.NewLine, lines),
                Array.AsReadOnly(objects.ToArray())));
        }

        return Array.AsReadOnly(result.ToArray());
    }

    private static string ExtractPage(OfdPage page, bool includeTemplates, OfdModelMaterialization material, string documentNamespace)
    {
        // Annotation appearances are expanded like page content, so composite text inside them is extracted too.
        var textElements = OfdPageDrawOrder.Placed(page, documentNamespace, material, default, includeTemplates).OfType<OfdTextElement>();
        var lines = textElements
            .Where(OfdGraphicXmlContract.IsVisible)
            .OrderBy(element => element.YMillimeters)
            .ThenBy(element => element.XMillimeters)
            .GroupBy(element => Math.Round(element.YMillimeters, 1))
            .Select(line => string.Concat(line
                .OrderBy(element => element.XMillimeters)
                .Select(element => OfdTextRenderProjection.LogicalText(element, material, default))));
        return string.Join(Environment.NewLine, lines);
    }
}

/// <summary>The logical text of one visible text object on a page.</summary>
public sealed class OfdTextObjectText
{
    internal OfdTextObjectText(int pageIndex, string? pageId, string? objectId, string text, double x, double y, string layerType)
    {
        PageIndex = pageIndex; PageId = pageId; ObjectId = objectId; Text = text;
        XMillimeters = x; YMillimeters = y; LayerType = layerType;
    }

    /// <summary>Zero-based page index.</summary>
    public int PageIndex { get; }
    /// <summary>Page ID from Document.xml, when present.</summary>
    public string? PageId { get; }
    /// <summary>Source object ID (<c>TextObject/@ID</c>), when present.</summary>
    public string? ObjectId { get; }
    /// <summary>Logical text of the object.</summary>
    public string Text { get; }
    /// <summary>Placed X position in millimetres.</summary>
    public double XMillimeters { get; }
    /// <summary>Placed Y position in millimetres.</summary>
    public double YMillimeters { get; }
    /// <summary>Layer type, for example <c>Body</c> or <c>Background</c>.</summary>
    public string LayerType { get; }
}

/// <summary>Logical text and positioned text objects extracted from one page.</summary>
public sealed class OfdPageText
{
    internal OfdPageText(
        int pageIndex,
        string? pageId,
        double widthMillimeters,
        double heightMillimeters,
        string text,
        IReadOnlyList<OfdTextObjectText> objects)
    {
        PageIndex = pageIndex;
        PageId = pageId;
        WidthMillimeters = widthMillimeters;
        HeightMillimeters = heightMillimeters;
        Text = text;
        Objects = objects;
    }

    /// <summary>Zero-based page index.</summary>
    public int PageIndex { get; }
    /// <summary>Page ID from Document.xml, when present.</summary>
    public string? PageId { get; }
    /// <summary>Page width in millimetres.</summary>
    public double WidthMillimeters { get; }
    /// <summary>Page height in millimetres.</summary>
    public double HeightMillimeters { get; }
    /// <summary>Extracted logical page text separated into visual lines.</summary>
    public string Text { get; }
    /// <summary>Ordered visible text objects on the page.</summary>
    public IReadOnlyList<OfdTextObjectText> Objects { get; }
}
