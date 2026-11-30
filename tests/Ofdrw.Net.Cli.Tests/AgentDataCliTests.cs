using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using Ofdrw.Net.Core.Models;
using Ofdrw.Net.Layout;
using Ofdrw.Net.Medical;
using Ofdrw.Net.Packaging;

namespace Ofdrw.Net.Cli.Tests;

// Plan 037: read-only commands that expose an OFD-H file's machine data to agents.
[Collection("Owned CLI console")]
public sealed class AgentDataCliTests : IDisposable
{
    private const string AttachmentJson = "{\"patientId\":\"P-000123\",\"diagnosis\":\"Pneumonia\"}";
    private const string TagNamespace = "urn:example:hospital:emr-tags:1";
    private readonly string _directory = Path.Combine(Path.GetTempPath(), "ofdrw-cli-agent-" + Guid.NewGuid().ToString("N"));

    public AgentDataCliTests() => Directory.CreateDirectory(_directory);

    [Fact]
    public async Task Inspect_ReportsOfdHMetadataAttachmentsAndTags()
    {
        var (code, stdout, _) = await Run("inspect", await MedicalRecord(), "--json");

        Assert.Equal(0, code);
        using var json = JsonDocument.Parse(stdout);
        var root = json.RootElement;
        Assert.Equal("ofdrw-cli-inspect/1", root.GetProperty("schema").GetString());
        Assert.Equal("record.ofd", root.GetProperty("input").GetProperty("fileName").GetString());
        Assert.True(root.GetProperty("isOfdH").GetBoolean());
        Assert.Equal("EMR-2026-0001", root.GetProperty("metadata").GetProperty("docId").GetString());
        // DocInfo dates are not on the read model; inspect takes them from OFD.xml.
        Assert.StartsWith("2026-11-17", root.GetProperty("metadata").GetProperty("creationDate").GetString());
        Assert.Contains(root.GetProperty("metadata").GetProperty("customData").EnumerateArray(),
            item => item.GetProperty("name").GetString() == "EMR.PatientID" && item.GetProperty("value").GetString() == "P-000123");
        var attachment = Assert.Single(root.GetProperty("attachments").EnumerateArray());
        Assert.Equal("json", attachment.GetProperty("machineReadable").GetString());
        // Concrete next step, and CJK kept literal so agents and people can read the raw output.
        Assert.Contains(root.GetProperty("next").EnumerateArray(),
            step => step.GetString() == $"ofdrw attachments extract <input> --id {attachment.GetProperty("id").GetString()} --output -");
        Assert.Contains("\"出院小结 discharge summary\"", stdout);
        var tag = Assert.Single(root.GetProperty("customTags").EnumerateArray());
        Assert.Equal(TagNamespace, tag.GetProperty("nameSpace").GetString());
        Assert.Contains(root.GetProperty("next").EnumerateArray(), step => step.GetString()!.StartsWith("ofdrw medical assess", StringComparison.Ordinal));
    }

    [Fact]
    public async Task Inspect_OrdinaryOfd_IsNotOfdH()
    {
        var (code, stdout, _) = await Run("inspect", await Ordinary(), "--json");

        Assert.Equal(0, code);
        using var json = JsonDocument.Parse(stdout);
        Assert.False(json.RootElement.GetProperty("isOfdH").GetBoolean());
        Assert.Empty(json.RootElement.GetProperty("customTags").EnumerateArray());
    }

    [Fact]
    public async Task Tags_BindObjectRefsToPageText_AndReportDanglingRefs()
    {
        var (code, stdout, _) = await Run("tags", await MedicalRecord(), "--json");

        Assert.Equal(0, code);
        using var json = JsonDocument.Parse(stdout);
        var tag = Assert.Single(json.RootElement.GetProperty("customTags").EnumerateArray());
        Assert.Contains("<Diagnosis>", tag.GetProperty("payloadXml").GetString());
        var refs = tag.GetProperty("objectRefs").EnumerateArray().ToArray();
        Assert.Equal(3, refs.Length);
        var bound = Assert.Single(refs, item => item.GetProperty("tag").GetString() == "Record/Diagnosis/ObjectRef");
        Assert.True(bound.GetProperty("resolved").GetBoolean());
        Assert.Equal(1, bound.GetProperty("page").GetInt32());
        Assert.Contains("Pneumonia", bound.GetProperty("text").GetString());
        var dangling = Assert.Single(refs, item => !item.GetProperty("resolved").GetBoolean());
        Assert.Equal("99999", dangling.GetProperty("objectId").GetString());
        // Without PageRef the document-unique ID still resolves, through the object-ID index.
        var unpaged = Assert.Single(refs, item => item.GetProperty("tag").GetString() == "Record/Summary/ObjectRef");
        Assert.Equal(JsonValueKind.Null, unpaged.GetProperty("pageRef").ValueKind);
        Assert.Equal(1, unpaged.GetProperty("page").GetInt32());
        Assert.Equal(bound.GetProperty("text").GetString(), unpaged.GetProperty("text").GetString());
    }

    [Theory]
    [InlineData("Attachment_1", "Attachment_1")]
    [InlineData("$(touch /tmp/x)", "'$(touch /tmp/x)'")]
    [InlineData("a b", "'a b'")]
    [InlineData("it's", "'it'\\''s'")]
    [InlineData("", "''")]
    public void ShellWord_QuotesFileControlledIds(string id, string expected) => Assert.Equal(expected, global::Cli.ShellWord(id));

    [Fact]
    public async Task Inspect_HumanOutputEscapesFileControlledIdsInSuggestions()
    {
        var path = await MedicalRecord();
        var entries = Unzip(await File.ReadAllBytesAsync(path));
        var attachmentsPath = entries.Keys.Single(name => name.EndsWith("/Attachments.xml", StringComparison.Ordinal));
        var attachments = XDocument.Parse(Encoding.UTF8.GetString(entries[attachmentsPath]));
        attachments.Descendants().Single(node => node.Name.LocalName == "Attachment").SetAttributeValue("ID", "a\nNext: b‮c");
        entries[attachmentsPath] = Encoding.UTF8.GetBytes(attachments.ToString(SaveOptions.DisableFormatting));
        await File.WriteAllBytesAsync(path, Zip(entries));

        var (code, stdout, _) = await Run("inspect", path);

        Assert.Equal(0, code);
        var suggestion = Assert.Single(stdout.Split('\n'), line => line.StartsWith("Next: ofdrw attachments extract", StringComparison.Ordinal));
        Assert.Contains("\\u000A", suggestion);
        Assert.Contains("\\u202E", suggestion);
        Assert.DoesNotContain('‮', stdout);
        Assert.DoesNotContain(stdout.Split('\n'), line => line.StartsWith("Next: b", StringComparison.Ordinal));
    }

    [Fact]
    public void TextByObject_LeavesDifferingTextsUnderOneIdOnAPageUnresolved()
    {
        var map = global::Cli.TextByObject(new (int, string?, string)[]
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
            root.Descendants("ObjectRef").Select(reference => global::Cli.TagPath(reference, segments)));
    }

    [Fact]
    public async Task ExtractTextJson_CarriesObjectIdsMatchingThePage()
    {
        var path = await MedicalRecord();
        var (code, stdout, _) = await Run("extract-text", path, "--json");

        Assert.Equal(0, code);
        using var json = JsonDocument.Parse(stdout);
        Assert.Equal("ofdrw-cli-text/1", json.RootElement.GetProperty("schema").GetString());
        var page = json.RootElement.GetProperty("pages")[0];
        Assert.Contains("Pneumonia", page.GetProperty("text").GetString());
        var diagnosis = Assert.Single(page.GetProperty("objects").EnumerateArray(), item => item.GetProperty("text").GetString()!.Contains("Pneumonia"));
        Assert.Equal(DiagnosisObjectId(path), diagnosis.GetProperty("id").GetString());

        var (plainCode, plain, _) = await Run("extract-text", path);
        Assert.Equal(0, plainCode);
        Assert.DoesNotContain("schema", plain);
    }

    [Fact]
    public async Task AttachmentsExtract_ToStdout_WritesRawBytesOnly()
    {
        var path = await MedicalRecord();
        var (_, listing, _) = await Run("attachments", "list", path, "--json");
        using var list = JsonDocument.Parse(listing);
        var id = list.RootElement.GetProperty("attachments")[0].GetProperty("id").GetString()!;
        using var captured = new MemoryStream();
        var saved = global::Cli.StandardOutputFactory;
        global::Cli.StandardOutputFactory = () => new NonClosing(captured);
        try
        {
            var (code, stdout, _) = await Run("attachments", "extract", path, "--id", id, "--output", "-");
            Assert.Equal(0, code);
            Assert.Equal("", stdout);
        }
        finally { global::Cli.StandardOutputFactory = saved; }

        Assert.Equal(AttachmentJson, Encoding.UTF8.GetString(captured.ToArray()));
    }

    [Fact]
    public async Task MedicalAssess_ReportsDeclarationAndUsesPreflightExitCodes()
    {
        var (code, stdout, _) = await Run("medical", "assess", await MedicalRecord(), "--json");

        using var json = JsonDocument.Parse(stdout);
        var summary = json.RootElement.GetProperty("summary");
        Assert.Equal("ofdrw-cli-medical-assessment/1", json.RootElement.GetProperty("schema").GetString());
        Assert.Equal("Medical", summary.GetProperty("declaration").GetString());
        Assert.Equal("Complete", summary.GetProperty("executionState").GetString());
        Assert.NotEqual("Pass", summary.GetProperty("standardOutcome").GetString());
        Assert.Equal(summary.GetProperty("standardOutcome").GetString() == "Fail" ? 2 : 3, code);
        Assert.Contains(summary.GetProperty("passedClauses").EnumerateArray(), clause => clause.GetString() == "7.1(a)");
        // The summary names every clause behind a Fail, inherited GB/T 42133 ones included.
        var inherited = json.RootElement.GetProperty("report").GetProperty("inheritedArchivalClauses").EnumerateArray()
            .Where(item => item.GetProperty("contributesFail").GetBoolean()).Select(item => item.GetProperty("archivalClause").GetString());
        Assert.Equal(inherited, summary.GetProperty("failedInheritedArchivalClauses").EnumerateArray().Select(item => item.GetString()));
        if (summary.GetProperty("standardOutcome").GetString() == "Fail")
            Assert.True(summary.GetProperty("failedClauses").GetArrayLength() + summary.GetProperty("failedInheritedArchivalClauses").GetArrayLength() > 0);
        Assert.DoesNotContain(_directory, stdout);
    }

    [Fact]
    public async Task MedicalAssess_OrdinaryOfd_FailsTheDeclaration()
    {
        var (code, stdout, _) = await Run("medical", "assess", await Ordinary(), "--json");

        Assert.Equal(2, code);
        using var json = JsonDocument.Parse(stdout);
        Assert.Contains(json.RootElement.GetProperty("summary").GetProperty("failedClauses").EnumerateArray(), clause => clause.GetString() == "7.1(a)");
    }

    [Fact]
    public async Task AgentSkill_PrintsAndInstalls_ButNeverOverwritesADifferentFile()
    {
        var (code, stdout, _) = await Run("agent-skill");
        Assert.Equal(0, code);
        Assert.StartsWith("---\nname: ofd-data\n", stdout.Replace("\r\n", "\n"), StringComparison.Ordinal);

        var skills = Path.Combine(_directory, "skills");
        Assert.Equal(0, (await Run("agent-skill", "--install", skills)).Code);
        var target = Path.Combine(skills, "ofd-data", "SKILL.md");
        Assert.Equal(stdout, await File.ReadAllTextAsync(target));
        Assert.Equal(0, (await Run("agent-skill", "--install", skills)).Code);

        await File.WriteAllTextAsync(target, "local edits");
        Assert.Equal(1, (await Run("agent-skill", "--install", skills)).Code);
        Assert.Equal("local edits", await File.ReadAllTextAsync(target));
        Assert.Equal(0, (await Run("agent-skill", "--install", skills, "--force")).Code);
        Assert.Equal(stdout, await File.ReadAllTextAsync(target));
    }

    // An OFD-H record: Layout text, the medical profile, a JSON attachment, and a third-party custom tag whose payload
    // binds one field to the diagnosis text object and has one reference to an object that does not exist.
    private async Task<string> MedicalRecord()
    {
        var package = Render();
        MedicalDocumentProfile.Apply(package.Options, new MedicalDocumentMetadata
        {
            DocumentIdentifier = "EMR-2026-0001", PatientId = "P-000123", ResponsibleParty = "Dr. Example",
            CreationTime = new DateTimeOffset(2026, 11, 17, 9, 30, 0, TimeSpan.FromHours(8)),
            Keywords = "出院小结 discharge summary", FileType = "Discharge summary", SecretLevel = "Internal"
        });
        package.Attachments.Add(new OfdAttachment
        {
            Name = "record.json", MediaType = "application/json", Format = "json", Data = Encoding.UTF8.GetBytes(AttachmentJson)
        });
        var entries = Unzip(await Write(package));

        var documentPath = entries.Keys.Single(name => name.EndsWith("/Document.xml", StringComparison.Ordinal));
        var content = XDocument.Parse(Encoding.UTF8.GetString(entries[entries.Keys.Single(name => name.EndsWith("/Content.xml", StringComparison.Ordinal))]));
        var ns = content.Root!.Name.Namespace;
        var diagnosis = content.Descendants(ns + "TextObject").First(node => node.Value.Contains("Pneumonia")).Attribute("ID")!.Value;
        var document = XDocument.Parse(Encoding.UTF8.GetString(entries[documentPath]));
        var pageId = document.Descendants(ns + "Page").First().Attribute("ID")!.Value;
        document.Root!.Add(new XElement(ns + "CustomTags", "Tags/CustomTags.xml"));
        var directory = documentPath.Substring(0, documentPath.LastIndexOf('/'));
        entries[documentPath] = Encoding.UTF8.GetBytes(document.ToString(SaveOptions.DisableFormatting));
        entries[directory + "/Tags/CustomTags.xml"] = Encoding.UTF8.GetBytes(
            $"<CustomTags xmlns='{ns.NamespaceName}'><CustomTag TypeID='HospitalEMR' NameSpace='{TagNamespace}'><FileLoc>Record.xml</FileLoc></CustomTag></CustomTags>");
        entries[directory + "/Tags/Record.xml"] = Encoding.UTF8.GetBytes(
            $"<Record xmlns='{TagNamespace}'><Diagnosis>Pneumonia<ObjectRef PageRef='{pageId}'>{diagnosis}</ObjectRef></Diagnosis>" +
            $"<Ward>Respiratory<ObjectRef PageRef='{pageId}'>99999</ObjectRef></Ward>" +
            $"<Summary><ObjectRef>{diagnosis}</ObjectRef></Summary></Record>");

        var path = Path.Combine(_directory, "record.ofd");
        await File.WriteAllBytesAsync(path, Zip(entries));
        return path;
    }

    private async Task<string> Ordinary()
    {
        var path = Path.Combine(_directory, "ordinary.ofd");
        await File.WriteAllBytesAsync(path, await Write(Render()));
        return path;
    }

    private static OfdDocumentPackage Render()
    {
        var flow = new FlowDocument();
        flow.Blocks.Add(new Paragraph("Discharge summary"));
        flow.Blocks.Add(new Paragraph("Diagnosis: Pneumonia"));
        return flow.Render();
    }

    private static string DiagnosisObjectId(string path)
    {
        var entries = Unzip(File.ReadAllBytes(path));
        var content = XDocument.Parse(Encoding.UTF8.GetString(entries[entries.Keys.Single(name => name.EndsWith("/Content.xml", StringComparison.Ordinal))]));
        return content.Descendants(content.Root!.Name.Namespace + "TextObject").First(node => node.Value.Contains("Pneumonia")).Attribute("ID")!.Value;
    }

    private static async Task<byte[]> Write(OfdDocumentPackage package)
    {
        using var output = new MemoryStream();
        await new OfdPackageWriter().WriteAsync(package, output);
        return output.ToArray();
    }

    private static Dictionary<string, byte[]> Unzip(byte[] package)
    {
        using var zip = new ZipArchive(new MemoryStream(package, false), ZipArchiveMode.Read);
        var result = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        foreach (var entry in zip.Entries.Where(x => x.Name.Length > 0))
        {
            using var stream = entry.Open();
            using var copy = new MemoryStream();
            stream.CopyTo(copy);
            result[entry.FullName] = copy.ToArray();
        }
        return result;
    }

    private static byte[] Zip(Dictionary<string, byte[]> entries)
    {
        using var output = new MemoryStream();
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
            foreach (var (name, data) in entries)
            {
                using var stream = zip.CreateEntry(name).Open();
                stream.Write(data);
            }
        return output.ToArray();
    }

    private static async Task<(int Code, string Stdout, string Stderr)> Run(params string[] args)
    {
        var savedOut = Console.Out; var savedError = Console.Error;
        using var stdout = new StringWriter(); using var stderr = new StringWriter();
        try
        {
            Console.SetOut(stdout); Console.SetError(stderr);
            return (await global::Cli.RunAsync(args), stdout.ToString(), stderr.ToString());
        }
        finally { Console.SetOut(savedOut); Console.SetError(savedError); }
    }

    private sealed class NonClosing(Stream inner) : Stream
    {
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => inner.Length;
        public override long Position { get => inner.Position; set => throw new NotSupportedException(); }
        public override void Flush() => inner.Flush();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => inner.Write(buffer, offset, count);
    }

    public void Dispose() => Directory.Delete(_directory, true);
}
