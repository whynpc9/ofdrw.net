using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using Ofdrw.Net.Medical;
using Ofdrw.Net.Packaging.Preflight;

internal static partial class Cli
{
    private const string MedicalSchema = "ofdrw-cli-medical-assessment/1";
    // Same shape as PreflightJson, defined here: static initializers in other partial files run in no fixed order.
    private static readonly JsonSerializerOptions MedicalJson = new()
    {
        WriteIndented = true,
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        Converters = { new System.Text.Json.Serialization.JsonStringEnumConverter() },
        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
    };

    // ofdrw medical assess <input.ofd> [--json] [--output <report.json>]
    //   [--patient-field NAME] [--file-type-field NAME] [--secret-level-field NAME] [--no-metadata-mapping]
    private static async Task<int> MedicalAsync(string[] args, CancellationToken token)
    {
        if (args.Length == 0 || args[0] != "assess")
            throw new ArgumentException(args.Length == 0 ? "medical requires a subcommand: assess." : $"Unknown medical subcommand: {args[0]}");

        string? input = null, outputPath = null;
        var json = false;
        var noMapping = false;
        var fields = new Dictionary<string, string>(StringComparer.Ordinal);
        for (var i = 1; i < args.Length; i++)
        {
            var arg = args[i];
            switch (arg)
            {
                case "--json":
                    if (json) throw new ArgumentException("Duplicate option: --json");
                    json = true;
                    break;
                case "--no-metadata-mapping":
                    if (noMapping) throw new ArgumentException("Duplicate option: --no-metadata-mapping");
                    noMapping = true;
                    break;
                case "--output":
                    if (outputPath is not null) throw new ArgumentException("Duplicate option: --output");
                    outputPath = RequireValue(args, ref i, arg);
                    break;
                case "--patient-field" or "--file-type-field" or "--secret-level-field":
                    if (fields.ContainsKey(arg)) throw new ArgumentException($"Duplicate option: {arg}");
                    fields[arg] = RequireValue(args, ref i, arg);
                    break;
                default:
                    if (arg.StartsWith("-", StringComparison.Ordinal)) throw new ArgumentException($"Unknown medical assess option: {arg}");
                    if (input is not null) throw new ArgumentException("medical assess takes one input OFD path.");
                    input = arg;
                    break;
            }
        }
        if (string.IsNullOrWhiteSpace(input)) throw new ArgumentException("medical assess requires an input OFD path.");
        if (noMapping && fields.Count > 0) throw new ArgumentException("--no-metadata-mapping cannot be combined with field names.");
        if (outputPath is not null && !json) throw new ArgumentException("--output requires --json.");
        if (!File.Exists(input)) throw new FileNotFoundException("Input file does not exist.", input);
        if (outputPath is not null) ConversionPathIdentity.RequireDifferentPaths(input, outputPath);

        MedicalMetadataMapping? mapping = null;
        if (!noMapping)
        {
            mapping = MedicalMetadataMapping.Default;
            if (fields.TryGetValue("--patient-field", out var patient)) mapping.PatientField = patient;
            if (fields.TryGetValue("--file-type-field", out var fileType)) mapping.FileTypeField = fileType;
            if (fields.TryGetValue("--secret-level-field", out var secret)) mapping.SecretLevelField = secret;
        }

        MedicalAssessmentReport report;
        await using (var stream = File.OpenRead(input))
            report = await new MedicalAssessmentService().AssessAsync(stream, new MedicalAssessmentOptions { Metadata = mapping }, token)
                .ConfigureAwait(false);

        if (json)
        {
            var document = new JsonObject
            {
                ["schema"] = MedicalSchema,
                ["revision"] = MedicalAssessmentService.Revision,
                // File name only: the report must not reveal directory structure.
                ["input"] = new JsonObject { ["fileName"] = Path.GetFileName(input), ["bytes"] = report.Input?.Length, ["sha256"] = report.Input?.Sha256 },
                ["metadataMapping"] = mapping is null ? null : new JsonObject
                {
                    ["patientField"] = mapping.PatientField, ["fileTypeField"] = mapping.FileTypeField, ["secretLevelField"] = mapping.SecretLevelField
                },
                ["summary"] = new JsonObject
                {
                    ["executionState"] = report.ExecutionState.ToString(),
                    ["declaration"] = report.Declaration.Status.ToString(),
                    ["standardOutcome"] = report.Document.StandardOutcome.ToString(),
                    ["failedClauses"] = new JsonArray(report.Clauses.Where(x => x.Outcome == PreflightOutcome.Fail)
                        .Select(x => (JsonNode?)JsonValue.Create(x.Clause)).ToArray()),
                    // GB/T 42133 clauses that GB/T 48666 inherits; a Fail here alone makes standardOutcome Fail.
                    ["failedInheritedArchivalClauses"] = new JsonArray(report.InheritedArchivalClauses.Where(x => x.ContributesFail)
                        .Select(x => (JsonNode?)JsonValue.Create(x.ArchivalClause)).ToArray()),
                    ["passedClauses"] = new JsonArray(report.Clauses.Where(x => x.Outcome == PreflightOutcome.Pass)
                        .Select(x => (JsonNode?)JsonValue.Create(x.Clause)).ToArray()),
                    ["uncheckedClauses"] = report.Document.UncheckedClauses.Count
                },
                ["report"] = JsonSerializer.SerializeToNode(report, MedicalJson)
            };
            var text = document.ToJsonString(MedicalJson) + Environment.NewLine;
            if (outputPath is null) Console.Out.Write(text);
            else
            {
                await using var output = new AtomicOutput(outputPath);
                await output.Stream.WriteAsync(new UTF8Encoding(false).GetBytes(text), token).ConfigureAwait(false);
                await output.CommitAsync(token).ConfigureAwait(false);
            }
        }
        else
        {
            Console.WriteLine($"GB/T 48666 assessment {report.Document.StandardOutcome} (execution {report.ExecutionState}, declaration {report.Declaration.Status})");
            foreach (var clause in report.Clauses.Where(x => x.HasExecutableCheck))
                Console.WriteLine($"{clause.Clause} {clause.Outcome} {string.Join(",", clause.Observations.Select(o => o.ReasonCode))}");
            foreach (var inherited in report.InheritedArchivalClauses.Where(x => x.ContributesFail))
                Console.WriteLine($"GB/T 42133 {inherited.ArchivalClause} Fail (inherited)");
            Console.WriteLine($"Unchecked clauses: {report.Document.UncheckedClauses.Count}");
            Console.WriteLine("The overall outcome is never Pass: unchecked clauses need external, process or reader evidence.");
        }

        if (report.ExecutionState != MedicalExecutionState.Complete) return 3;
        return report.Document.StandardOutcome == PreflightOutcome.Fail ? 2 : 3;
    }

    private static string RequireValue(string[] args, ref int index, string name)
    {
        if (index + 1 >= args.Length || args[index + 1].Length == 0) throw new ArgumentException($"{name} requires a value.");
        return args[++index];
    }
}
