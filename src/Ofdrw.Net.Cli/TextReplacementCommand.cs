using Ofdrw.Net.Converter.Pdf.Geometry;

internal static partial class Cli
{
    private static async Task<int> ReplaceTextAsync(string[] args, CancellationToken token)
    {
        if (args.Length == 1 && IsHelp(args[0]))
        {
            PrintHelp();
            Console.WriteLine("Replacement requires explicit vetted original font SHA256:BYTECOUNT identities. Repeat --trusted-font for additional identities. Empty --replace deletes matching text. Pages are distinct 1-based positions; input and output must differ. Unsupported geometry or insufficient original space rejects the complete batch.");
            return 0;
        }
        var options = TextReplacementArguments.Parse(args);
        token.ThrowIfCancellationRequested();
        if (!File.Exists(options.InputPath)) throw new FileNotFoundException("Input file does not exist.", options.InputPath);
        return await SaveReplacementAsync(options, token).ConfigureAwait(false);
    }

    private static async Task<int> SaveReplacementAsync(TextReplacementArguments options, CancellationToken token)
    {
        await OfdPrivateGeometryFactory.ReplaceFileAsync(
            options.InputPath,
            options.OutputPath,
            options.Keyword,
            options.Replacement,
            options.TrustedFonts,
            options.Pages,
            static (path, budget, ct) => ConversionPathIdentity.ResolveCanonicalPath(path, budget, ct),
            token).ConfigureAwait(false);
        // The save has already committed. A failed success notification cannot
        // retroactively report a failed save or attempt a second publication.
        try { Console.WriteLine($"Replaced {options.InputPath} -> {options.OutputPath}"); } catch { }
        return 0;
    }
}
