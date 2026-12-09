using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using Ofdrw.Net.Converter.Pdf.Converters;
using Ofdrw.Net.Converter.Svg.Converters;

namespace Ofdrw.Net.Converter.Pdf.Tests;

// Issue #154 / M09: native RadialShd/AxialShd fill, standalone SVG only.
// Gradient geometry is Boundary-relative millimetres, independent of CTM.
public sealed class Upstream202612GradientTests
{
    private const string Ns = "http://www.ofdspec.org";
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";

    // Mirrors testPathClip.ofd (OFDRW 2.5.3): concentric, StartRadius 0,
    // Extend 3, three stops; here the middle stop is palette-indexed.
    private const string Radial =
        "<RadialShd Extend='3' StartPoint='20 15' EndPoint='20 15' EndRadius='12'>" +
        "<Segment Position='0'><Color Value='255 0 0'/></Segment>" +
        "<Segment Position='0.5'><Color ColorSpace='20' Index='0'/></Segment>" +
        "<Segment Position='1'><Color Value='0 0 255' Alpha='128'/></Segment></RadialShd>";
    private const string Palette =
        "<ColorSpaces><ColorSpace ID='20' Type='RGB'><Palette><CV>0 255 0</CV></Palette></ColorSpace></ColorSpaces>";

    private static string Path(string fill, string ctm = "", string id = "501", string boundary = "10 10 40 30") =>
        $"<PathObject ID='{id}' Boundary='{boundary}'{ctm} Fill='true' Stroke='false'>{fill}" +
        "<AbbreviatedData>M 0 0 L 40 0 L 40 30 L 0 30 C</AbbreviatedData></PathObject>";

    // R01's builder wraps the body in a PageBlock; gradients are admitted only
    // for ordinary layer drawings, so unwrap it into the layer.
    private static async Task<byte[]> Layer(string body, string? resources = null, bool keepPageBlock = false,
        [System.Runtime.CompilerServices.CallerMemberName] string name = "")
    {
        var bytes = await R01PageBlockTests.Source(body, resources: resources);
        if (keepPageBlock) return bytes;
        using var revised = new MemoryStream();
        using (var input = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read))
        using (var output = new ZipArchive(revised, ZipArchiveMode.Create, leaveOpen: true))
            foreach (var entry in input.Entries)
            {
                using var stream = entry.Open(); using var buffer = new MemoryStream(); await stream.CopyToAsync(buffer);
                var data = buffer.ToArray();
                if (entry.FullName.EndsWith("/Content.xml", StringComparison.Ordinal))
                {
                    var xml = XDocument.Parse(Encoding.UTF8.GetString(data));
                    foreach (var block in xml.Descendants().Where(n => n.Name.LocalName == "PageBlock").ToArray())
                        block.ReplaceWith(block.Elements());
                    data = Encoding.UTF8.GetBytes(xml.ToString(SaveOptions.DisableFormatting));
                }
                using var target = output.CreateEntry(entry.FullName).Open(); await target.WriteAsync(data);
            }
        Retain(revised.ToArray(), name);
        return revised.ToArray();
    }

    private static void Retain(byte[] ofd, string name)
    {
        if (Environment.GetEnvironmentVariable("OFDRW_TEST_ARTIFACTS") is not { Length: > 0 } dir) return;
        Directory.CreateDirectory(dir);
        File.WriteAllBytes(System.IO.Path.Combine(dir, $"m09-{name}-{Guid.NewGuid():N}.ofd"), ofd);
    }

    private static async Task<XDocument> ToSvg(byte[] ofd)
    {
        using var svg = new MemoryStream();
        await new OfdToSvgConverter().ConvertAsync(new MemoryStream(ofd), svg);
        return XDocument.Parse(Encoding.UTF8.GetString(svg.ToArray()));
    }

    private static XElement FillOf(XDocument svg, string id)
    {
        _ = svg.Descendants(Svg + "path").Single(p => p.Attribute("fill")?.Value == $"url(#{id})");
        return svg.Descendants().Single(n => n.Attribute("id")?.Value == id);
    }

    [Fact]
    public async Task RadialFillExportsOneReferencedSvgGradient()
    {
        // CTM scales the path 0.5×; gradient space must not scale with it.
        var ofd = await Layer(Path($"<FillColor Value='0 0 0'>{Radial}</FillColor>", " CTM='0.5 0 0 0.5 0 0'") +
            Path("<FillColor Value='10 20 30'/>", id: "502", boundary: "60 10 30 30"), Palette);
        var svg = await ToSvg(ofd);

        var gradients = svg.Descendants(Svg + "radialGradient").ToArray();
        var gradient = Assert.Single(gradients);
        Assert.Same(gradient, FillOf(svg, gradient.Attribute("id")!.Value));
        Assert.Equal(Svg + "defs", gradient.Parent!.Name);
        Assert.Equal(("20", "15", "12"), (gradient.Attribute("cx")!.Value, gradient.Attribute("cy")!.Value, gradient.Attribute("r")!.Value));
        Assert.Equal("userSpaceOnUse", gradient.Attribute("gradientUnits")!.Value);
        Assert.Equal("pad", gradient.Attribute("spreadMethod")!.Value);
        Assert.Equal("matrix(2 0 0 2 0 0)", gradient.Attribute("gradientTransform")!.Value);
        var stops = gradient.Elements(Svg + "stop")
            .Select(s => (s.Attribute("offset")!.Value, s.Attribute("stop-color")!.Value, s.Attribute("stop-opacity")?.Value)).ToArray();
        Assert.Equal(new[] { ("0", "rgb(255,0,0)", (string?)null), ("0.5", "rgb(0,255,0)", null), ("1", "rgb(0,0,255)", "0.5019607843137255") }, stops);
        // Flat control: unchanged solid fill, no gradient reference.
        Assert.Contains(svg.Descendants(Svg + "path"), p => p.Attribute("fill")?.Value == "rgb(10,20,30)");
        Assert.DoesNotContain(svg.Descendants(Svg + "path"), p => p.Attribute("fill")?.Value == "rgb(0,0,0)");
    }

    [Fact]
    public async Task AxialFillDistributesUnpositionedStops()
    {
        var ofd = await Layer(Path("<FillColor><AxialShd Extend='3' StartPoint='0 0' EndPoint='40 0'>" +
            "<Segment><Color Value='255 0 0'/></Segment><Segment><Color Value='0 255 0'/></Segment>" +
            "<Segment><Color Value='0 0 255'/></Segment></AxialShd></FillColor>"));
        var gradient = Assert.Single((await ToSvg(ofd)).Descendants(Svg + "linearGradient"));
        Assert.Equal(("0", "0", "40", "0"), (gradient.Attribute("x1")!.Value, gradient.Attribute("y1")!.Value,
            gradient.Attribute("x2")!.Value, gradient.Attribute("y2")!.Value));
        Assert.Null(gradient.Attribute("gradientTransform"));
        Assert.Equal(new[] { "0", "0.5", "1" }, gradient.Elements(Svg + "stop").Select(s => s.Attribute("offset")!.Value));
    }

    [Fact]
    public async Task GradientStaysRejectedOutsideStandaloneSvg()
    {
        var ofd = await Layer(Path($"<FillColor>{Radial}</FillColor>"), Palette);
        Func<Stream, Stream, Task>[] others =
        [
            (input, output) => new OfdToPdfConverter().ConvertAsync(input, output),
            (input, output) => new OfdToHtmlConverter().ConvertAsync(input, output),
            (input, output) => new OfdToImageConverter().ConvertAsync(input, output)
        ];
        foreach (var convert in others)
        {
            using var sink = new MemoryStream();
            var error = await Assert.ThrowsAsync<NotSupportedException>(() => convert(new MemoryStream(ofd), sink));
            Assert.Contains("gradient", error.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(0, sink.Length);
        }
    }

    [Theory]
    [InlineData("<RadialShd Extend='3' StartPoint='20 15' EndPoint='20 15' StartRadius='2' EndRadius='12'>", "StartRadius")]
    [InlineData("<RadialShd Extend='3' StartPoint='18 15' EndPoint='20 15' EndRadius='12'>", "Eccentric")]
    [InlineData("<RadialShd Extend='3' StartPoint='20 15' EndPoint='20 15' EndRadius='12' Eccentricity='0.5'>", "Elliptical")]
    [InlineData("<RadialShd StartPoint='20 15' EndPoint='20 15' EndRadius='12'>", "Extend")]
    [InlineData("<RadialShd Extend='3' MapType='Repeat' StartPoint='20 15' EndPoint='20 15' EndRadius='12'>", "MapType")]
    [InlineData("<RadialShd Extend='3' MapUnit='5' StartPoint='20 15' EndPoint='20 15' EndRadius='12'>", "MapUnit")]
    public async Task OutOfProfileGradientFailsSvgExplicitly(string open, string diagnostic)
    {
        var shading = open + "<Segment Position='0'><Color Value='255 0 0'/></Segment>" +
            "<Segment Position='1'><Color Value='0 0 255'/></Segment></RadialShd>";
        var ofd = await Layer(Path($"<FillColor>{shading}</FillColor>"));
        using var sink = new MemoryStream();
        var error = await Assert.ThrowsAsync<NotSupportedException>(() => new OfdToSvgConverter().ConvertAsync(new MemoryStream(ofd), sink));
        Assert.Contains(diagnostic, error.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(0, sink.Length);
    }

    [Theory]
    [InlineData("<StrokeColor>{0}</StrokeColor>", false)]
    [InlineData("<FillColor Alpha='128'>{0}</FillColor>", false)]
    [InlineData("<FillColor>{0}</FillColor>", true)]
    public async Task GradientOutsideAdmittedPlacementFailsSvg(string color, bool pageBlock)
    {
        var ofd = await Layer(Path(string.Format(color, Radial)), Palette, keepPageBlock: pageBlock);
        using var sink = new MemoryStream();
        await Assert.ThrowsAsync<NotSupportedException>(() => new OfdToSvgConverter().ConvertAsync(new MemoryStream(ofd), sink));
        Assert.Equal(0, sink.Length);
    }

    // Issue #154 P2: SVG canvas is the OFD page in mm with a zero-origin
    // viewBox, written as strict UTF-8 without a BOM (OFDRW 9b17ddf counterpart).
    [Fact]
    public async Task SvgCanvasUsesPageMillimetresAndUtf8()
    {
        var ofd = await R01PageBlockTests.Source(Path("<FillColor Value='0 0 0'/>", boundary: "0 0 40 30"), width: 210, height: 140);
        using var svg = new MemoryStream();
        await new OfdToSvgConverter().ConvertAsync(new MemoryStream(ofd), svg);
        var bytes = svg.ToArray();
        Assert.False(bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF);
        var document = XDocument.Parse(new UTF8Encoding(false, true).GetString(bytes));
        // No declaration is written; XML then defaults to UTF-8. Any future one must agree.
        if (document.Declaration?.Encoding is { } encoding) Assert.Equal("utf-8", encoding, ignoreCase: true);
        var root = document.Root!;
        Assert.Equal(("210mm", "140mm", "0 0 210 140"),
            (root.Attribute("width")!.Value, root.Attribute("height")!.Value, root.Attribute("viewBox")!.Value));
    }
}
