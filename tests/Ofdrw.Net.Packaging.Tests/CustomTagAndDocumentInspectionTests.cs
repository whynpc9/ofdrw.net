using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Xml.Linq;
using Ofdrw.Net.Core.Models;
using Ofdrw.Net.Packaging;
using Ofdrw.Net.Reader.Extraction;
using Ofdrw.Net.Reader.Inspection;
using Ofdrw.Net.Reader.Readers;

namespace Ofdrw.Net.Packaging.Tests;

public sealed class CustomTagAndDocumentInspectionTests
{
    [Fact]
    public void TextByObject_LeavesDifferingTextsUnderOneIdOnAPageUnresolved()
    {
        var map = OfdCustomTagReader.TextByObject(new (int, string?, string)[]
        {
            (0, "1", "Body"), (0, "1", "Template"), (0, "2", "Seal"), (0, "2", "Seal"), (1, "1", "Other page"), (0, null, "No ID")
        });

        Assert.Null(map[(0, "1")]);
        Assert.Equal("Seal", map[(0, "2")]);
        Assert.Equal("Other page", map[(1, "1")]);
        Assert.Equal(3, map.Count);
    }

    [Fact]
    public void TagPath_NumbersRepeatedSiblingsFromOneSharedCache()
    {
        var root = XElement.Parse("<Record><Item><ObjectRef>1</ObjectRef></Item><Note/><Item><ObjectRef>2</ObjectRef></Item>" +
            "<Item><Sub><ObjectRef>3</ObjectRef></Sub></Item><Single><ObjectRef>4</ObjectRef></Single></Record>");
        var segments = new Dictionary<XElement, string>();

        Assert.Equal(new[] { "Record/Item[1]/ObjectRef", "Record/Item[2]/ObjectRef", "Record/Item[3]/Sub/ObjectRef", "Record/Single/ObjectRef" },
            root.Descendants("ObjectRef").Select(reference => OfdCustomTagReader.TagPath(reference, segments)));
    }

    [Fact]
    public async Task ListDocuments_CountSignatures_And_CustomTagReader_InspectLoadedPackage()
    {
        const string ns = "http://www.ofdspec.org/2016";
        var entries = new Dictionary<string, byte[]>(StringComparer.Ordinal)
        {
            ["OFD.xml"] = Encoding.UTF8.GetBytes(
                $"<OFD xmlns='{ns}' DocType='OFD-H'><DocBody>" +
                "<DocInfo><Title>Medical Report</Title><CreationDate>2026-11-17T08:30:00Z</CreationDate><ModDate>2026-11-18T09:00:00Z</ModDate></DocInfo>" +
                "<DocRoot>Doc_0/Document.xml</DocRoot><Signatures>Signs/Signatures.xml</Signatures></DocBody></OFD>"),
            ["Doc_0/Document.xml"] = Encoding.UTF8.GetBytes(
                $"<Document xmlns='{ns}'><CommonData><PageArea><PhysicalBox>0 0 210 297</PhysicalBox></PageArea></CommonData>" +
                "<Pages><Page ID='10' BaseLoc='Pages/Page_0/Content.xml'/></Pages>" +
                "<CustomTags>Tags/CustomTags.xml</CustomTags></Document>"),
            ["Doc_0/Pages/Page_0/Content.xml"] = Encoding.UTF8.GetBytes(
                $"<Page xmlns='{ns}'><Content><Layer ID='1'>" +
                "<TextObject ID='42' Boundary='10 10 50 10' Size='4'><TextCode X='0' Y='4'>Diagnosis: Pneumonia</TextCode></TextObject>" +
                "</Layer></Content></Page>"),
            ["Signs/Signatures.xml"] = Encoding.UTF8.GetBytes(
                $"<Signatures xmlns='{ns}'><Signature ID='1' BaseLoc='Sign_0/Signature.xml'/><Signature ID='2' BaseLoc='Sign_1/Signature.xml'/></Signatures>"),
            ["Doc_0/Tags/CustomTags.xml"] = Encoding.UTF8.GetBytes(
                $"<CustomTags xmlns='{ns}'>" +
                "<CustomTag TypeID='Hospital' NameSpace='urn:test:tag'><FileLoc>Record.xml</FileLoc></CustomTag>" +
                "<CustomTag TypeID='Missing'><FileLoc>Absent.xml</FileLoc></CustomTag>" +
                "<CustomTag TypeID='Escape'><FileLoc>../../../secret.xml</FileLoc></CustomTag>" +
                "<CustomTag TypeID='NoLoc'/>" +
                "<CustomTag TypeID='BadXml'><FileLoc>Broken.xml</FileLoc></CustomTag>" +
                "</CustomTags>"),
            ["Doc_0/Tags/Record.xml"] = Encoding.UTF8.GetBytes(
                "<Record xmlns='urn:test:tag'>" +
                "<Item><ObjectRef PageRef='10'>42</ObjectRef></Item>" +
                "<Item><ObjectRef PageRef='10'>999</ObjectRef></Item>" +
                "</Record>"),
            ["Doc_0/Tags/Broken.xml"] = Encoding.UTF8.GetBytes("<Broken>")
        };

        await using var zipStream = CreateZip(entries);
        var reader = new OfdReader();
        var package = await reader.ReadAsync(zipStream);

        var descriptors = reader.ListDocuments(package);
        var descriptor = Assert.Single(descriptors);
        Assert.Equal("Doc_0/Document.xml", descriptor.DocumentEntryPath);
        Assert.Equal("Medical Report", descriptor.Title);
        Assert.Equal("2026-11-17T08:30:00Z", descriptor.CreationDateText);
        Assert.Equal("2026-11-18T09:00:00Z", descriptor.ModificationDateText);
        Assert.Equal(2, reader.CountDeclaredSignatureRecords(package, descriptor));

        var details = new OfdTextExtractor().ExtractPageDetails(package, includeTemplates: true);
        var pageDetail = Assert.Single(details);
        Assert.Equal("10", pageDetail.PageId);
        Assert.Contains("Pneumonia", pageDetail.Text);
        Assert.Equal("42", Assert.Single(pageDetail.Objects).ObjectId);

        var tagReader = new OfdCustomTagReader();
        var unbound = tagReader.Read(package, bindObjectReferences: false);
        Assert.Equal(5, unbound.Count);
        Assert.All(unbound, record => Assert.Empty(record.ObjectReferences));

        var bound = tagReader.Read(package, bindObjectReferences: true);
        Assert.Equal(5, bound.Count);
        Assert.Null(bound[0].Error);
        Assert.Equal(entries["Doc_0/Tags/Record.xml"].LongLength, bound[0].PayloadBytes);
        Assert.Equal(2, bound[0].ObjectReferences.Count);
        Assert.True(bound[0].ObjectReferences[0].Resolved);
        Assert.Equal(1, bound[0].ObjectReferences[0].OneBasedPage);
        Assert.Equal("Diagnosis: Pneumonia", bound[0].ObjectReferences[0].Text);
        Assert.False(bound[0].ObjectReferences[1].Resolved);
        Assert.Equal(1, bound[0].ObjectReferences[1].OneBasedPage);
        Assert.Null(bound[0].ObjectReferences[1].Text);

        Assert.Equal("Doc_0/Tags/Absent.xml", bound[1].FilePath);
        Assert.Null(bound[1].PayloadBytes);
        Assert.Equal("Payload entry is missing.", bound[1].Error);

        Assert.Null(bound[2].FilePath);
        Assert.Equal("FileLoc escapes the package root.", bound[2].Error);

        Assert.Null(bound[3].FilePath);
        Assert.Equal("CustomTag has no FileLoc.", bound[3].Error);

        Assert.Equal("Doc_0/Tags/Broken.xml", bound[4].FilePath);
        Assert.Equal(entries["Doc_0/Tags/Broken.xml"].LongLength, bound[4].PayloadBytes);
        Assert.StartsWith("Payload XML:", bound[4].Error);
    }

    private static MemoryStream CreateZip(IDictionary<string, byte[]> entries)
    {
        var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var pair in entries.OrderBy(item => item.Key, StringComparer.Ordinal))
            {
                using var target = zip.CreateEntry(pair.Key).Open();
                target.Write(pair.Value, 0, pair.Value.Length);
            }
        }
        stream.Position = 0;
        return stream;
    }
}
