using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Xml.Linq;

namespace Ofdrw.Net.Core.Models;

// Native OFD gradient fill admitted for export (M09 minimal profile). Geometry
// is in the object's millimetre space relative to its Boundary origin and is
// not affected by the object's own CTM (GB/T 33190 shading, matching OFDRW
// 2.5.3 AWTMaker/ShadingRenderer). Only a profile with an exact SVG mapping is
// admitted: AxialShd, or concentric RadialShd with zero inner radius and no
// ellipse; Direct mapping; Extend="3" (pad both sides); RGB stops resolved by
// the Reader. Everything else fails explicitly rather than being recolored.
internal sealed class OfdPathShading
{
    internal const int MaxSegments = 256;

    internal bool IsRadial { get; }
    // Axial: start and end points. Radial: center (StartPoint == EndPoint) in X1/Y1.
    internal double X1 { get; }
    internal double Y1 { get; }
    internal double X2 { get; }
    internal double Y2 { get; }
    internal double Radius { get; }
    internal IReadOnlyList<(double Offset, OfdColor Color)> Stops { get; }

    private OfdPathShading(bool radial, double x1, double y1, double x2, double y2, double radius,
        IReadOnlyList<(double, OfdColor)> stops)
    {
        IsRadial = radial; X1 = x1; Y1 = y1; X2 = x2; Y2 = y2; Radius = radius; Stops = stops;
    }

    internal static bool IsShadingName(XName name) => name.LocalName is "AxialShd" or "RadialShd";

    // True when the color carries any child element (pattern, gradient or extension).
    internal static bool HasChildPaint(XElement color) => color.Elements().Any();

    // The render-source FillColor of an imported path, or null for a flat fill.
    internal static OfdPathShading? Read(OfdPathElement path)
    {
        var xml = path.RenderSourceXml ?? path.SourceXml;
        if (string.IsNullOrWhiteSpace(xml)) return null;
        var fill = OfdXmlEnvelope.Parse(xml!).Elements().FirstOrDefault(node => node.Name.LocalName == "FillColor");
        return fill is null ? null : Parse(fill);
    }

    // Null when the color has no child paint. Throws NotSupportedException
    // outside the profile and InvalidDataException for malformed values.
    internal static OfdPathShading? Parse(XElement fillColor)
    {
        if (!HasChildPaint(fillColor)) return null;
        var children = fillColor.Elements().ToArray();
        if (children.Length != 1 || children[0].Name.Namespace != fillColor.Name.Namespace || !IsShadingName(children[0].Name))
            throw new NotSupportedException("Color extension, pattern or gradient.");
        if (fillColor.Attribute("Alpha") is { } outerAlpha && outerAlpha.Value.Trim() != "255")
            throw new NotSupportedException("Gradient fill with a FillColor Alpha is outside the gradient profile.");
        var shading = children[0];
        var radial = shading.Name.LocalName == "RadialShd";
        var allowed = radial
            ? new[] { "MapType", "Extend", "StartPoint", "EndPoint", "StartRadius", "EndRadius", "Eccentricity", "Angle" }
            : new[] { "MapType", "Extend", "StartPoint", "EndPoint" };
        if (shading.Attributes().Any(a => !a.IsNamespaceDeclaration &&
            (a.Name.Namespace != XNamespace.None || !allowed.Contains(a.Name.LocalName))))
            throw new NotSupportedException("Gradient attribute is outside the gradient profile (MapUnit or extension).");
        if (shading.Nodes().Any(node => node is XText text && !string.IsNullOrWhiteSpace(text.Value) || node is not (XElement or XText or XComment)))
            throw new NotSupportedException("Gradient has unsupported content.");
        if (shading.Attribute("MapType") is { } map && map.Value.Trim() != "Direct")
            throw new NotSupportedException("Gradient MapType '" + map.Value + "' is outside the gradient profile.");
        if (shading.Attribute("Extend")?.Value.Trim() != "3")
            throw new NotSupportedException("Gradient Extend other than 3 is outside the gradient profile.");
        var (x1, y1) = Point(shading, "StartPoint");
        var (x2, y2) = Point(shading, "EndPoint");
        double radius = 0;
        if (radial)
        {
            if (x1 != x2 || y1 != y2)
                throw new NotSupportedException("Eccentric RadialShd (StartPoint != EndPoint) is outside the gradient profile.");
            if (Number(shading, "StartRadius", 0) != 0)
                throw new NotSupportedException("RadialShd with a nonzero StartRadius is outside the gradient profile.");
            if (Number(shading, "Eccentricity", 0) != 0 || Number(shading, "Angle", 0) != 0)
                throw new NotSupportedException("Elliptical RadialShd is outside the gradient profile.");
            if (shading.Attribute("EndRadius") is null) throw new InvalidDataException("RadialShd requires EndRadius.");
            radius = Number(shading, "EndRadius", 0);
            if (!(radius > 0)) throw new InvalidDataException("RadialShd EndRadius must be positive.");
        }
        else if (x1 == x2 && y1 == y2) throw new InvalidDataException("AxialShd StartPoint and EndPoint coincide.");
        return new OfdPathShading(radial, x1, y1, x2, y2, radius, ReadStops(shading));
    }

    private static IReadOnlyList<(double, OfdColor)> ReadStops(XElement shading)
    {
        var ns = shading.Name.Namespace;
        var segments = shading.Elements().ToArray();
        if (segments.Any(segment => segment.Name != ns + "Segment"))
            throw new NotSupportedException("Gradient has an unknown child.");
        if (segments.Length < 2 || segments.Length > MaxSegments)
            throw new NotSupportedException("Gradient segment count is outside 2.." + MaxSegments + ".");
        var withPosition = segments.Count(segment => segment.Attribute("Position") is not null);
        if (withPosition != 0 && withPosition != segments.Length)
            throw new NotSupportedException("Gradient mixes positioned and unpositioned segments.");
        var stops = new List<(double, OfdColor)>(segments.Length);
        var last = 0d;
        for (var i = 0; i < segments.Length; i++)
        {
            var segment = segments[i];
            if (segment.Attributes().Any(a => !a.IsNamespaceDeclaration && (a.Name.Namespace != XNamespace.None || a.Name.LocalName != "Position")) ||
                segment.Nodes().Any(node => node is XText text && !string.IsNullOrWhiteSpace(text.Value) || node is not (XElement or XText or XComment)))
                throw new NotSupportedException("Gradient segment has unsupported content.");
            var colors = segment.Elements().ToArray();
            if (colors.Length != 1 || colors[0].Name != ns + "Color")
                throw new NotSupportedException("Gradient segment requires exactly one Color.");
            var offset = withPosition == 0 ? (double)i / (segments.Length - 1) : Number(segment, "Position", 0);
            if (offset is < 0 or > 1) throw new InvalidDataException("Gradient segment Position is outside 0..1.");
            if (offset < last) throw new InvalidDataException("Gradient segment Positions must not decrease.");
            last = offset;
            stops.Add((offset, OfdTextPaint.Color(colors[0], OfdColor.Black)));
        }
        return stops.AsReadOnly();
    }

    private static (double X, double Y) Point(XElement shading, string name)
    {
        var value = shading.Attribute(name)?.Value ?? throw new InvalidDataException($"Gradient requires {name}.");
        var parts = value.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        if (parts.Length != 2) throw new InvalidDataException($"Gradient {name} needs two numbers.");
        return (Parse(parts[0], name), Parse(parts[1], name));
    }

    private static double Number(XElement element, string name, double fallback) =>
        element.Attribute(name) is { } attribute ? Parse(attribute.Value.Trim(), name) : fallback;

    private static double Parse(string value, string name) =>
        double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && !double.IsNaN(number) && !double.IsInfinity(number)
            ? number
            : throw new InvalidDataException($"Invalid gradient {name}.");
}
