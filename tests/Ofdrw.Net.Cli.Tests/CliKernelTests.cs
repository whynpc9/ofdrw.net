using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.Json.Serialization;
using Ofdrw.Net.Core.Models;
using Ofdrw.Net.Layout;
using Ofdrw.Net.Packaging;

namespace Ofdrw.Net.Cli.Tests;

[Collection("Owned CLI console")]
public sealed class CliKernelTests : IDisposable
{
    private readonly string _directory = Path.Combine(Path.GetTempPath(), "ofdrw-cli-kernel-" + Guid.NewGuid().ToString("N"));

    public CliKernelTests() => Directory.CreateDirectory(_directory);

    [Fact]
    public async Task AllFourJsonPresetsMatchExpectedBytesAndTrailingNewlineBehavior()
    {
        var path = await CreateRichSampleAsync();

        // 1. PlainIndented: areas list (Console.WriteLine) + attachments list (Console.Out.Write + NewLine)
        var plainOptions = new JsonSerializerOptions { WriteIndented = true };
        var (areasCode, areasOut, _) = await Run("areas", "list", path, "--json");
        Assert.Equal(0, areasCode);
        AssertMatchesPresetBytes(areasOut, plainOptions, expectTrailingNewLine: true);
        Assert.Contains(@"\u4E2D", areasOut); // Default encoder escapes CJK

        var (attCode, attOut, _) = await Run("attachments", "list", path, "--json");
        Assert.Equal(0, attCode);
        AssertMatchesPresetBytes(attOut, plainOptions, expectTrailingNewLine: true);
        Assert.Contains(@"\u003C", attOut); // Default encoder escapes '<'

        // 2. AgentIndented: inspect / tags / extract-text (UnsafeRelaxedJsonEscaping)
        var agentOptions = new JsonSerializerOptions
        {
            WriteIndented = true,
            Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping
        };
        var (inspectCode, inspectOut, _) = await Run("inspect", path, "--json");
        Assert.Equal(0, inspectCode);
        AssertMatchesPresetBytes(inspectOut, agentOptions, expectTrailingNewLine: true);
        Assert.Contains("中文标题<Title>", inspectOut);

        var (tagsCode, tagsOut, _) = await Run("tags", path, "--json");
        Assert.Equal(0, tagsCode);
        AssertMatchesPresetBytes(tagsOut, agentOptions, expectTrailingNewLine: true);
        Assert.Contains("中文Key<Tag>", tagsOut);

        // extract-text prints via Console.WriteLine(TextJson(...)), ending with a single NewLine.
        var (textCode, textOut, _) = await Run("extract-text", path, "--json");
        Assert.Equal(0, textCode);
        AssertMatchesPresetBytes(textOut, agentOptions, expectTrailingNewLine: true);
        Assert.Contains("正文<Text>", textOut);

        // 3. PreflightReport: CamelCase + JsonStringEnumConverter + default encoder
        var preflightOptions = new JsonSerializerOptions
        {
            WriteIndented = true,
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            Converters = { new JsonStringEnumConverter() }
        };
        var (preflightCode, preflightOut, _) = await Run("preflight", path, "--json");
        Assert.True(preflightCode is 0 or 2 or 3, preflightOut);
        AssertMatchesPresetBytes(preflightOut, preflightOptions, expectTrailingNewLine: true);
        using (var doc = JsonDocument.Parse(preflightOut))
        {
            var report = doc.RootElement.GetProperty("report");
            Assert.True(report.TryGetProperty("summaryOutcome", out var outcome));
            Assert.Equal(JsonValueKind.String, outcome.ValueKind);
        }

        // 4. MedicalReport: CamelCase + JsonStringEnumConverter + UnsafeRelaxedJsonEscaping
        var medicalOptions = new JsonSerializerOptions
        {
            WriteIndented = true,
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            Converters = { new JsonStringEnumConverter() },
            Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping
        };
        var (medicalCode, medicalOut, _) = await Run("medical", "assess", path, "--json");
        Assert.True(medicalCode is 2 or 3, medicalOut);
        AssertMatchesPresetBytes(medicalOut, medicalOptions, expectTrailingNewLine: true);
        using (var doc = JsonDocument.Parse(medicalOut))
        {
            var report = doc.RootElement.GetProperty("report");
            Assert.True(report.TryGetProperty("executionState", out var execState));
            Assert.Equal(JsonValueKind.String, execState.ValueKind);
            Assert.True(report.TryGetProperty("document", out var documentNode));
            Assert.True(documentNode.TryGetProperty("standardOutcome", out var stdOutcome));
            Assert.Equal(JsonValueKind.String, stdOutcome.ValueKind);
        }
        Assert.DoesNotContain(@"\u4E2D", medicalOut);
    }

    [Fact]
    public void ConversionPathIdentity_SupportsDiamondAllows40HopsAndRejectsOver40AndCycles()
    {
        if (OperatingSystem.IsWindows()) return;

        var targetDir = Path.Combine(_directory, "real");
        Directory.CreateDirectory(targetDir);
        var targetFile = Path.Combine(targetDir, "doc.ofd");
        File.WriteAllText(targetFile, "x");
        var link = Path.Combine(_directory, "link");
        Directory.CreateSymbolicLink(link, "real");

        // Active-stack resolution permits revisiting the same symlink after '..' unwinds it.
        var diamond = Path.Combine(_directory, "link", "..", "link", "doc.ofd");
        var resolvedDiamond = ConversionPathIdentity.ResolveCanonicalPath(diamond);
        var resolvedDirect = ConversionPathIdentity.ResolveCanonicalPath(targetFile);
        Assert.Equal(resolvedDirect, resolvedDiamond);

        // True cycle rejects cleanly.
        var cycleA = Path.Combine(_directory, "cycleA");
        var cycleB = Path.Combine(_directory, "cycleB");
        Directory.CreateSymbolicLink(cycleA, cycleB);
        Directory.CreateSymbolicLink(cycleB, cycleA);
        Assert.Throws<IOException>(() => ConversionPathIdentity.ResolveCanonicalPath(Path.Combine(cycleA, "doc.ofd")));

        // Sequential non-nested symlinks beyond 40 total hops reject while <= 40 succeed.
        var underLimitSegments = string.Concat(Enumerable.Repeat("link" + Path.DirectorySeparatorChar + ".." + Path.DirectorySeparatorChar, 19));
        var allowed = Path.Combine(_directory, underLimitSegments + "link", "doc.ofd");
        Assert.Equal(resolvedDirect, ConversionPathIdentity.ResolveCanonicalPath(allowed));

        var overLimitSegments = string.Concat(Enumerable.Repeat("link" + Path.DirectorySeparatorChar + ".." + Path.DirectorySeparatorChar, 41));
        var rejected = Path.Combine(_directory, overLimitSegments + "doc.ofd");
        Assert.Throws<IOException>(() => ConversionPathIdentity.ResolveCanonicalPath(rejected));
    }

    private static void AssertMatchesPresetBytes(string rawStdout, JsonSerializerOptions options, bool expectTrailingNewLine)
    {
        if (expectTrailingNewLine)
        {
            Assert.EndsWith(Environment.NewLine, rawStdout, StringComparison.Ordinal);
            Assert.False(rawStdout.EndsWith(Environment.NewLine + Environment.NewLine, StringComparison.Ordinal));
        }

        var trimmed = rawStdout.EndsWith(Environment.NewLine, StringComparison.Ordinal)
            ? rawStdout[..^Environment.NewLine.Length]
            : rawStdout;
        var parsed = JsonNode.Parse(trimmed)!;
        var expectedText = parsed.ToJsonString(options) + Environment.NewLine;
        Assert.Equal(Encoding.UTF8.GetBytes(expectedText), Encoding.UTF8.GetBytes(rawStdout));
    }

    private async Task<string> CreateRichSampleAsync()
    {
        var path = Path.Combine(_directory, "sample.ofd");
        var flow = new FlowDocument();
        flow.Blocks.Add(new Paragraph("正文<Text>"));
        flow.Blocks.Add(new AreaHolderBlock("中文区域<Area>", 18));
        var package = flow.Render();
        package.Options.Metadata.Title = "中文标题<Title>";
        package.Attachments.Add(new OfdAttachment
        {
            Id = "att-1",
            Name = "中文附件<Attachment>.json",
            MediaType = "application/json",
            Data = Encoding.UTF8.GetBytes("{\"patient\":\"张三\"}")
        });
        package.CustomTags.Add("中文Key<Tag>", "值<Value>");
        await using (var stream = File.Create(path))
            await new OfdPackageWriter().WriteAsync(package, stream);
        return path;
    }

    private static async Task<(int Code, string Stdout, string Stderr)> Run(params string[] args)
    {
        var originalOut = Console.Out;
        var originalErr = Console.Error;
        using var stdout = new StringWriter();
        using var stderr = new StringWriter();
        Console.SetOut(stdout);
        Console.SetError(stderr);
        try
        {
            var code = await global::Cli.RunAsync(args);
            return (code, stdout.ToString(), stderr.ToString());
        }
        finally
        {
            Console.SetOut(originalOut);
            Console.SetError(originalErr);
        }
    }

    public void Dispose()
    {
        if (Directory.Exists(_directory)) Directory.Delete(_directory, true);
    }
}
