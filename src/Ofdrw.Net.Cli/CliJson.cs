using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;

internal static class CliJson
{
    internal static readonly JsonSerializerOptions PlainIndented = new()
    {
        WriteIndented = true
    };

    // Agents and people read this JSON directly: keep CJK text and '<' literal. It is never embedded in HTML.
    internal static readonly JsonSerializerOptions AgentIndented = new()
    {
        WriteIndented = true,
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping
    };

    internal static readonly JsonSerializerOptions PreflightReport = new()
    {
        WriteIndented = true,
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        Converters = { new JsonStringEnumConverter() }
    };

    internal static readonly JsonSerializerOptions MedicalReport = new()
    {
        WriteIndented = true,
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        Converters = { new JsonStringEnumConverter() },
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping
    };
}
