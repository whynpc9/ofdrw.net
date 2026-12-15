using System.Globalization;
using Ofdrw.Net.Converter.Svg;
using Ofdrw.Net.Converter.Svg.Converters;
using Ofdrw.Net.Packaging.Archive;

internal static partial class Cli
{
    private static async Task<int> ConvertHtmlAsync(string[] args, CancellationToken token)
    {
        string? input = null, output = null, pages = null;
        var documentIndex = 0;
        var options = new OfdHtmlOptions();
        for (var i = 0; i < args.Length; i++)
        {
            token.ThrowIfCancellationRequested(); var option = args[i];
            if (option is "-h" or "--help") { PrintHelp(); return 0; }
            if (!option.StartsWith('-'))
            { if (input is null) input = option; else if (output is null) output = option; else throw new ArgumentException("Too many HTML positional arguments."); continue; }
            var value = ReadValue(args, ref i, option);
            switch (option)
            {
                case "--input": case "-i": input = value; break;
                case "--output": case "-o": output = value; break;
                case "--pages": case "-p": pages = value; break;
                case "--document": documentIndex = ParseOneBasedPage(value); break;
                case "--title": options.Title = value; break;
                case "--max-pages": options.MaxPages = CliOptionCursor.ParsePositiveInt(value, option); break;
                case "--max-output-bytes": options.MaxOutputBytes = CliOptionCursor.ParsePositiveLong(value, option); break;
                case "--max-page-bytes": options.MaxPageBytes = CliOptionCursor.ParsePositiveLong(value, option); break;
                default: throw new ArgumentException("Unknown HTML option: " + option);
            }
        }
        if (string.IsNullOrWhiteSpace(input) || string.IsNullOrWhiteSpace(output)) throw new ArgumentException("Input and output paths are required.");
        var converter = new OfdToHtmlConverter(options, new OfdPackageLoadOptions { DocumentIndex = documentIndex });
        var selected = ParseHtmlPages(pages, options.MaxPages, token);
        EnsureDifferentPaths(input, output);
        await using var source = File.OpenRead(input);
        await using var destination = new AtomicOutput(output);
        await converter.ConvertAsync(source, destination.Stream, selected, token).ConfigureAwait(false);
        await destination.CommitAsync(token).ConfigureAwait(false);
        WriteSuccessNotification($"Converted {input} -> {output}"); return 0;
    }
    internal static IReadOnlyList<int>? ParseHtmlPages(string? value, int maximum, CancellationToken token)
        => CliPageSelection.ParseHtmlPages(value, maximum, token);
}
