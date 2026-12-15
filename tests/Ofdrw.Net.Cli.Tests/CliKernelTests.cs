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

    [Audit004RegressionTests.SymbolicLinkFact]
    public void ConversionPathIdentity_SupportsDiamondAllows40HopsAndRejectsOver40AndCycles()
    {
        var targetDir = Path.Combine(_directory, "real");
        Directory.CreateDirectory(targetDir);
        var targetFile = Path.Combine(targetDir, "doc.ofd");
        File.WriteAllText(targetFile, "x");
        Directory.CreateSymbolicLink(Path.Combine(_directory, "link"), "real");

        // Active-stack resolution inside a link target permits revisiting 'link' after '..' unwinds it.
        var diamondDir = Path.Combine(_directory, "diamond");
        Directory.CreateSymbolicLink(diamondDir, Path.Combine("link", "..", "link"));
        var resolvedDirect = ConversionPathIdentity.ResolveCanonicalPath(targetFile);
        var resolvedDiamond = ConversionPathIdentity.ResolveCanonicalPath(Path.Combine(diamondDir, "doc.ofd"));
        Assert.Equal(resolvedDirect, resolvedDiamond);

        // True cycle rejects cleanly.
        var cycleA = Path.Combine(_directory, "cycleA");
        var cycleB = Path.Combine(_directory, "cycleB");
        Directory.CreateSymbolicLink(cycleA, cycleB);
        Directory.CreateSymbolicLink(cycleB, cycleA);
        Assert.Throws<IOException>(() => ConversionPathIdentity.ResolveCanonicalPath(Path.Combine(cycleA, "doc.ofd")));

        // Chained symlinks <= 40 total hops succeed while > 40 reject.
        Directory.CreateSymbolicLink(Path.Combine(_directory, "chain_0"), "real");
        for (var i = 1; i <= 41; i++)
            Directory.CreateSymbolicLink(Path.Combine(_directory, $"chain_{i}"), $"chain_{i - 1}");

        Assert.Equal(resolvedDirect, ConversionPathIdentity.ResolveCanonicalPath(Path.Combine(_directory, "chain_19", "doc.ofd")));
        Assert.Throws<IOException>(() => ConversionPathIdentity.ResolveCanonicalPath(Path.Combine(_directory, "chain_41", "doc.ofd")));
    }

    [Audit004RegressionTests.SymbolicLinkFact]
    public async Task PreflightOutput_ThroughDirectorySymlinkDotDot_RejectsOverwritingInput()
    {
        var workDir = Directory.CreateDirectory(Path.Combine(_directory, "work")).FullName;
        var childDir = Directory.CreateDirectory(Path.Combine(_directory, "other", "child")).FullName;
        var source = Path.Combine(workDir, "source.ofd");
        var flow = new FlowDocument();
        flow.Blocks.Add(new Paragraph("Safe content"));
        await using (var stream = File.Create(source))
            await new OfdPackageWriter().WriteAsync(flow.Render(), stream);
        var originalBytes = await File.ReadAllBytesAsync(source);

        Directory.CreateSymbolicLink(Path.Combine(workDir, "link"), childDir);
        var aliasedOutput = Path.Combine(workDir, "link", "..", "source.ofd");

        var (code, _, stderr) = await Run("preflight", source, "--json", "--output", aliasedOutput);

        Assert.Equal(1, code);
        Assert.Contains("different paths", stderr, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(originalBytes, await File.ReadAllBytesAsync(source));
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
        if (!Directory.Exists(_directory)) return;
        DeleteDirectoryLinks(_directory);
        Directory.Delete(_directory, true);
    }

    private static void DeleteDirectoryLinks(string directory)
    {
        foreach (var entry in Directory.GetFileSystemEntries(directory))
        {
            var info = new DirectoryInfo(entry);
            if (info.LinkTarget is not null)
            {
                if (Directory.Exists(entry)) Directory.Delete(entry);
                else File.Delete(entry);
            }
            else if (Directory.Exists(entry))
            {
                DeleteDirectoryLinks(entry);
            }
        }
    }
}
