using System;
using System.IO;
using System.Text;
using System.Threading;
using System.Xml;
using System.Xml.Linq;
using Ofdrw.Net.Core.IO;

namespace Ofdrw.Net.Core.Tests;

public sealed class OfdSafeXmlTests
{
    [Fact]
    public void ParseWithLoadOptionsNoneDropsPureWhitespaceNodes()
    {
        var xml = Encoding.UTF8.GetBytes("<Root>\n  <Child>  value  </Child>\n</Root>");
        var document = OfdSafeXml.Parse(xml, 1024, 16, LoadOptions.None);

        Assert.DoesNotContain(document.DescendantNodes().OfType<XText>(), node => string.IsNullOrWhiteSpace(node.Value));
        Assert.Equal("  value  ", document.Root!.Element("Child")!.Value);
    }

    [Fact]
    public void ParseWithPreserveWhitespaceRetainsWhitespaceNodes()
    {
        var xml = Encoding.UTF8.GetBytes("<Root>\n  <Child>value</Child>\n</Root>");
        var document = OfdSafeXml.Parse(xml, 1024, 16, LoadOptions.PreserveWhitespace);

        Assert.Contains(document.Root!.Nodes().OfType<XText>(), node => node.Value == "\n  ");
    }

    [Fact]
    public void ParseRejectsPayloadExceedingSizeLimit()
    {
        var xml = Encoding.UTF8.GetBytes("<Root>" + new string('a', 128) + "</Root>");
        Assert.Throws<InvalidDataException>(() => OfdSafeXml.Parse(xml, 64, 16));
    }

    [Fact]
    public void ParseRejectsNestingExceedingDepthLimit()
    {
        var xml = Encoding.UTF8.GetBytes("<A><B><C><D/></C></B></A>");
        Assert.Throws<InvalidDataException>(() => OfdSafeXml.Parse(xml, 1024, 2));
    }

    [Fact]
    public void ParseRejectsDtdDeclarations()
    {
        var xml = Encoding.UTF8.GetBytes("<!DOCTYPE root [<!ENTITY x \"1\">]><root>&x;</root>");
        Assert.Throws<XmlException>(() => OfdSafeXml.Parse(xml, 1024, 16));
    }

    [Fact]
    public void ParseHandlesUtf16BigEndianWithBom()
    {
        var preamble = Encoding.BigEndianUnicode.GetPreamble();
        var body = Encoding.BigEndianUnicode.GetBytes("<Root><Item>ok</Item></Root>");
        var bytes = new byte[preamble.Length + body.Length];
        Buffer.BlockCopy(preamble, 0, bytes, 0, preamble.Length);
        Buffer.BlockCopy(body, 0, bytes, preamble.Length, body.Length);

        var document = OfdSafeXml.Parse(bytes, 1024, 16);
        Assert.Equal("ok", document.Root!.Element("Item")!.Value);
    }

    [Fact]
    public void ParseObservesCancellation()
    {
        using var cts = new CancellationTokenSource();
        cts.Cancel();
        var xml = Encoding.UTF8.GetBytes("<Root/>");
        Assert.ThrowsAny<OperationCanceledException>(() =>
            OfdSafeXml.Parse(xml, 1024, 16, LoadOptions.None, cts.Token));
    }
}
