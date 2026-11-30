using System.Globalization;
using Ofdrw.Net.Converter.Docx;
using Ofdrw.Net.Converter.Docx.Converters;
using Ofdrw.Net.Converter.Pdf.Converters;
using Ofdrw.Net.Converter.Svg.Converters;
using Ofdrw.Net.Layout.Editing;
using Ofdrw.Net.Packaging;
using Ofdrw.Net.Packaging.Archive;
using Ofdrw.Net.Reader.Extraction;
using Ofdrw.Net.Reader.Readers;
using Ofdrw.Net.Signatures.Verification;

using var shutdown = new CancellationTokenSource();
Console.CancelKeyPress += (_, eventArgs) =>
{
    eventArgs.Cancel = true;
    shutdown.Cancel();
};
return await Cli.RunAsync(args, shutdown.Token);

internal static partial class Cli
{
    private const int MaximumSelectedPages = 10_000;

    public static async Task<int> RunAsync(string[] args, CancellationToken cancellationToken = default)
    {
        if (args.Length == 0 || IsHelp(args[0]))
        {
            PrintHelp();
            return args.Length == 0 ? 1 : 0;
        }

        var command = args[0].Trim().ToLowerInvariant();
        if (command is not ("convert" or "docx-to-pdf" or "docx-to-ofd" or
            "text-to-ofd" or "pdf-to-ofd" or "ofd-to-pdf" or "ofd-to-svg" or "ofd-to-html" or "ofd-to-image" or "image-to-ofd" or
            "extract-text" or "merge" or "reorder" or "verify-signatures" or "watermark" or "split" or "mix" or "clean-signatures" or "replace-text" or "preflight" or "delete-pages" or "crop" or "attachments" or "areas" or "locate" or "derive-ofd" or
            "inspect" or "tags" or "medical" or "agent-skill"))
        {
            Console.Error.WriteLine($"Unknown command: {args[0]}");
            PrintHelp();
            return 1;
        }

        try
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (command == "text-to-ofd")
                return await PlainTextAsync(args.Skip(1).ToArray(), cancellationToken).ConfigureAwait(false);
            if (command == "ofd-to-html")
                return await ConvertHtmlAsync(args.Skip(1).ToArray(), cancellationToken).ConfigureAwait(false);
            if (command is "ofd-to-image" or "image-to-ofd")
                return await ConvertImagesAsync(command, args.Skip(1).ToArray(), cancellationToken).ConfigureAwait(false);


            if (command == "replace-text")
                return await ReplaceTextAsync(args.Skip(1).ToArray(), cancellationToken).ConfigureAwait(false);
            if (command == "preflight")
                return await PreflightAsync(args.Skip(1).ToArray(), cancellationToken).ConfigureAwait(false);
            if (command == "attachments")
                return await AttachmentsAsync(args.Skip(1).ToArray(), cancellationToken).ConfigureAwait(false);
            if (command == "areas")
                return await AreasAsync(args.Skip(1).ToArray(), cancellationToken).ConfigureAwait(false);
            if (command == "locate")
                return await LocateAsync(args.Skip(1).ToArray(), cancellationToken).ConfigureAwait(false);
            if (command == "derive-ofd")
                return await DeriveOfdAsync(args.Skip(1).ToArray(), cancellationToken).ConfigureAwait(false);
            if (command == "inspect")
                return await InspectAsync(args.Skip(1).ToArray(), cancellationToken).ConfigureAwait(false);
            if (command == "tags")
                return await TagsAsync(args.Skip(1).ToArray(), cancellationToken).ConfigureAwait(false);
            if (command == "medical")
                return await MedicalAsync(args.Skip(1).ToArray(), cancellationToken).ConfigureAwait(false);
            if (command == "agent-skill")
                return await AgentSkillAsync(args.Skip(1).ToArray(), cancellationToken).ConfigureAwait(false);
            if (command is "watermark" or "split" or "mix" or "clean-signatures")
                return await DocumentToolsAsync(command, args.Skip(1).ToArray(), cancellationToken).ConfigureAwait(false);
            if (command == "merge")
            {
                return await MergeAsync(args.Skip(1).ToArray(), cancellationToken).ConfigureAwait(false);
            }

            var options = ParseOptions(args.Skip(1).ToArray());
            if (IsHelpRequested(options))
            {
                PrintHelp();
                return 0;
            }

            if (options.RequireSignatures && command != "verify-signatures")
                throw new ArgumentException("--require-signatures applies only to verify-signatures.");
            if (options.Box is not null && command != "crop")
                throw new ArgumentException("--box applies only to crop.");
            if (options.IncludeTemplates && command != "extract-text")
                throw new ArgumentException("--include-templates applies only to extract-text.");
            if (options.Json && command != "extract-text")
                throw new ArgumentException("--json applies only to extract-text among conversion commands.");
            if (options.Pages is not null && command is ("extract-text" or "verify-signatures"))
                throw new ArgumentException($"--pages does not apply to {command}.");
            if (command == "verify-signatures" && options.OutputPath is not null)
                throw new ArgumentException("verify-signatures does not take an output path.");
            if (command is not ("convert" or "docx-to-pdf" or "docx-to-ofd" or "pdf-to-ofd" or "ofd-to-pdf"))
                RejectDocxOnlyOptions(options);
            if (command is not ("convert" or "pdf-to-ofd"))
                RejectPdfToOfdOnlyOptions(options);

            if (command == "extract-text")
            {
                if (string.IsNullOrWhiteSpace(options.InputPath))
                {
                    throw new ArgumentException("An input OFD path is required.");
                }

                await ExtractTextAsync(
                    options.InputPath,
                    options.OutputPath,
                    options.IncludeTemplates, options.DocumentIndex ?? 0, options.Json, cancellationToken).ConfigureAwait(false);
                return 0;
            }

            if (command == "verify-signatures")
            {
                if (options.DocumentIndex.HasValue) throw new ArgumentException("--document does not apply to whole-package signature verification.");
                if (string.IsNullOrWhiteSpace(options.InputPath))
                {
                    throw new ArgumentException("An input OFD path is required.");
                }

                return await VerifySignaturesAsync(options.InputPath, options.RequireSignatures, cancellationToken)
                    .ConfigureAwait(false);
            }

            if (string.IsNullOrWhiteSpace(options.InputPath) || string.IsNullOrWhiteSpace(options.OutputPath))
            {
                throw new ArgumentException("Input and output paths are required.");
            }

            if (command == "delete-pages") return await DeletePagesAsync(options, cancellationToken).ConfigureAwait(false);
            if (command == "crop") return await CropAsync(options, cancellationToken).ConfigureAwait(false);

            if (command == "reorder")
            {
                var pageOrder = ParsePages(options.Pages)
                    ?? throw new ArgumentException("--pages is required for reorder.");
                await ReorderAsync(
                    options.InputPath,
                    options.OutputPath,
                    pageOrder, options.DocumentIndex ?? 0, cancellationToken).ConfigureAwait(false);
                WriteSuccessNotification($"Reordered {options.InputPath} -> {options.OutputPath}");
                return 0;
            }

            if (command == "ofd-to-svg")
            {
                var svgPages = ParsePages(options.Pages, maximumSelectedPages: 1);

                await ConvertToSvgAsync(
                    options.InputPath,
                    options.OutputPath,
                    svgPages is { Count: 1 } ? svgPages[0] : 0, options.DocumentIndex ?? 0, cancellationToken).ConfigureAwait(false);
                WriteSuccessNotification($"Converted {options.InputPath} -> {options.OutputPath}");
                return 0;
            }

            var mode = ResolveMode(command, options.InputPath, options.OutputPath);
            if (options.DocumentIndex.HasValue && mode != ConversionMode.OfdToPdf)
                throw new ArgumentException("--document applies only to OFD input commands.");
            if (mode is not (ConversionMode.DocxToPdf or ConversionMode.DocxToOfd))
                RejectDocxOnlyOptions(options);
            if (mode != ConversionMode.PdfToOfd)
                RejectPdfToOfdOnlyOptions(options);
            var pages = ParsePages(options.Pages);
            await ConvertAsync(
                mode,
                options.InputPath,
                options.OutputPath,
                pages,
                options.DocxEngine,
                options.DocxOfdMode,
                options.NativeEmbeddedBoldBehavior,
                options.NativeFontSelfContainment,
                options.LibreOfficePath,
                options.FontDirectories, options.DocumentIndex ?? 0,
                options.CopyBookmarks, options.CopyAttachments, cancellationToken).ConfigureAwait(false);
            WriteSuccessNotification($"Converted {options.InputPath} -> {options.OutputPath}");
            return 0;
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
        {
            Console.Error.WriteLine("Conversion canceled.");
            return 130;
        }
        catch (Ofdrw.Net.Core.Models.OfdArchivalOriginalException ex)
        {
            Console.Error.WriteLine($"Error: {TerminalText.Escape(ex.Message)}");
            return ArchivalOriginalExitCode;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error: {TerminalText.Escape(ex.Message)}");
            return 1;
        }
    }

    private static void RejectDocxOnlyOptions(CliOptions options)
    {
        if (options.DocxOnlyOptions.Count > 0)
            throw new ArgumentException($"{options.DocxOnlyOptions[0]} applies only to DOCX conversion.");
    }

    private static void RejectPdfToOfdOnlyOptions(CliOptions options)
    {
        if (options.CopyBookmarks)
            throw new ArgumentException("--copy-bookmarks applies only to PDF to OFD conversion.");
        if (options.CopyAttachments)
            throw new ArgumentException("--copy-attachments applies only to PDF to OFD conversion.");
    }

    private static async Task ConvertAsync(
        ConversionMode mode,
        string inputPath,
        string outputPath,
        IReadOnlyList<int>? pages,
        DocxConversionEngine docxEngine,
        DocxToOfdMode docxOfdMode,
        DocxEmbeddedBoldBehavior nativeEmbeddedBoldBehavior,
        DocxNativeFontSelfContainment nativeFontSelfContainment,
        string? libreOfficePath,
        IReadOnlyList<string> fontDirectories,
        int documentIndex,
        bool copyBookmarks,
        bool copyAttachments,
        CancellationToken cancellationToken)
    {
        if (!File.Exists(inputPath))
        {
            throw new FileNotFoundException("Input file does not exist.", inputPath);
        }

        if (mode == ConversionMode.DocxToPdf && pages is not null)
        {
            throw new ArgumentException("DOCX to PDF conversion does not support --pages.");
        }

        EnsureDifferentPaths(inputPath, outputPath);
        await using var input = File.OpenRead(inputPath);
        await using var output = new AtomicOutput(outputPath);

        if (mode == ConversionMode.DocxToPdf)
        {
            var converter = new DocxToPdfConverter(CreateDocxOptions(
                docxEngine,
                docxOfdMode,
                nativeEmbeddedBoldBehavior,
                nativeFontSelfContainment,
                libreOfficePath,
                fontDirectories));
            var result = await converter.ConvertWithResultAsync(input, output.Stream, cancellationToken).ConfigureAwait(false);
            PrintDocxDiagnostics(result.Diagnostics);
        }
        else if (mode == ConversionMode.DocxToOfd)
        {
            var converter = new DocxToOfdConverter(CreateDocxOptions(
                docxEngine,
                docxOfdMode,
                nativeEmbeddedBoldBehavior,
                nativeFontSelfContainment,
                libreOfficePath,
                fontDirectories));
            var result = await converter.ConvertWithResultAsync(input, output.Stream, pages, cancellationToken).ConfigureAwait(false);
            PrintDocxDiagnostics(result.Diagnostics);
        }
        else if (mode == ConversionMode.PdfToOfd)
        {
            var converter = new PdfToOfdConverter(new Ofdrw.Net.Converter.Pdf.PdfToOfdOptions
            {
                CopyBookmarks = copyBookmarks,
                CopyAttachments = copyAttachments,
            });
            var result = await converter.ConvertWithResultAsync(input, output.Stream, pages, cancellationToken).ConfigureAwait(false);
            foreach (var diagnostic in result.Diagnostics) Console.Error.WriteLine($"Warning: {TerminalText.Escape(diagnostic)}");
        }
        else
        {
            var ofdToPdf = new OfdToPdfConverter(new Ofdrw.Net.Converter.Pdf.OfdToPdfOptions
            { PackageLoadOptions = new OfdPackageLoadOptions { DocumentIndex = documentIndex } });
            var result = await ofdToPdf.ConvertWithResultAsync(input, output.Stream, pages, cancellationToken).ConfigureAwait(false);
            foreach (var diagnostic in result.Diagnostics)
                Console.Error.WriteLine($"{diagnostic.Severity}: {TerminalText.Escape(diagnostic.Code)}: {TerminalText.Escape(diagnostic.Message)}");
        }

        await output.CommitAsync(cancellationToken).ConfigureAwait(false);
    }

    private static DocxConversionOptions CreateDocxOptions(
        DocxConversionEngine engine,
        DocxToOfdMode ofdMode,
        DocxEmbeddedBoldBehavior nativeEmbeddedBoldBehavior,
        DocxNativeFontSelfContainment nativeFontSelfContainment,
        string? libreOfficePath,
        IEnumerable<string> fontDirectories)
    {
        var options = new DocxConversionOptions
        {
            Engine = engine,
            OfdMode = ofdMode,
            NativeEmbeddedBoldBehavior = nativeEmbeddedBoldBehavior,
            NativeFontSelfContainment = nativeFontSelfContainment,
            LibreOfficePath = libreOfficePath
        };
        foreach (var directory in fontDirectories)
        {
            options.FontDirectories.Add(directory);
        }

        return options;
    }

    private static void PrintDocxDiagnostics(IReadOnlyList<DocxConversionDiagnostic> diagnostics)
    {
        foreach (var diagnostic in diagnostics)
            Console.Error.WriteLine($"{diagnostic.Severity}: {TerminalText.Escape(diagnostic.Code)}: {TerminalText.Escape(diagnostic.Message)}");
    }

    private static async Task ExtractTextAsync(
        string inputPath,
        string? outputPath,
        bool includeTemplates,
        int documentIndex,
        bool json,
        CancellationToken cancellationToken)
    {
        if (!File.Exists(inputPath))
        {
            throw new FileNotFoundException("Input file does not exist.", inputPath);
        }

        await using var input = File.OpenRead(inputPath);
        var package = await new OfdReader().ReadAsync(input, new OfdPackageLoadOptions { DocumentIndex = documentIndex }, cancellationToken).ConfigureAwait(false);
        var text = json
            ? TextJson(inputPath, package, includeTemplates, documentIndex)
            : new OfdTextExtractor().Extract(package, includeTemplates);
        if (string.IsNullOrWhiteSpace(outputPath))
        {
            Console.WriteLine(text);
            return;
        }

        EnsureDifferentPaths(inputPath, outputPath);
        await using var output = new AtomicOutput(outputPath);
        var bytes = System.Text.Encoding.UTF8.GetBytes(text);
        await output.Stream.WriteAsync(bytes, cancellationToken).ConfigureAwait(false);
        await output.CommitAsync(cancellationToken).ConfigureAwait(false);
        WriteSuccessNotification($"Extracted text {inputPath} -> {outputPath}");
    }

    private static async Task ConvertToSvgAsync(
        string inputPath,
        string outputPath,
        int pageIndex,
        int documentIndex,
        CancellationToken cancellationToken)
    {
        if (!File.Exists(inputPath))
        {
            throw new FileNotFoundException("Input file does not exist.", inputPath);
        }

        EnsureDifferentPaths(inputPath, outputPath);
        await using var input = File.OpenRead(inputPath);
        await using var output = new AtomicOutput(outputPath);
        await new OfdToSvgConverter(new OfdPackageLoadOptions { DocumentIndex = documentIndex })
            .ConvertAsync(input, output.Stream, pageIndex, cancellationToken)
            .ConfigureAwait(false);
        await output.CommitAsync(cancellationToken).ConfigureAwait(false);
    }

    private static async Task<int> VerifySignaturesAsync(string inputPath, bool requireSignatures, CancellationToken cancellationToken)
    {
        if (!File.Exists(inputPath))
        {
            throw new FileNotFoundException("Input file does not exist.", inputPath);
        }

        await using var input = File.OpenRead(inputPath);
        var report = await new OfdSignatureVerifier()
            .VerifyAsync(input, cancellationToken)
            .ConfigureAwait(false);
        foreach (var issue in report.Issues)
        {
            Console.WriteLine($"Issue: {TerminalText.Escape(issue)}");
        }

        foreach (var signature in report.Signatures)
        {
            var matchingReferences = signature.References.Count(reference =>
                reference.EntryExists &&
                reference.DigestAlgorithmSupported &&
                reference.DigestMatches);
            Console.WriteLine(
                $"Signature {TerminalText.Escape(signature.Id)}: references " +
                $"{matchingReferences}/{signature.References.Count}, " +
                $"signed-value {signature.CryptographicStatus}, " +
                $"method {TerminalText.Escape(signature.SignatureMethod)}");
            if (!string.IsNullOrWhiteSpace(signature.CryptographicMessage))
            {
                Console.WriteLine($"  {TerminalText.Escape(signature.CryptographicMessage)}");
            }
        }

        if (!report.HasSignatureDeclarations && report.Issues.All(issue => issue == "The document does not declare a signatures list."))
        {
            if (requireSignatures)
            {
                Console.WriteLine("Signature verification: no signature declarations (required).");
                return 4;
            }
            Console.WriteLine("Signature verification: no signature declarations.");
            return 0;
        }

        if (report.FullyValid)
        {
            Console.WriteLine("Signature verification: fully valid.");
            return 0;
        }

        if (report.ReferenceIntegrityValid &&
            report.Signatures.All(signature =>
                signature.CryptographicStatus ==
                OfdCryptographicVerificationStatus.Unsupported))
        {
            Console.WriteLine(
                "Signature verification: reference integrity valid; " +
                "signed-value algorithm requires a registered verifier.");
            return 2;
        }

        Console.WriteLine("Signature verification: invalid or incomplete.");
        return 3;
    }

    private static async Task ReorderAsync(
        string inputPath,
        string outputPath,
        IReadOnlyList<int> pageOrder,
        int documentIndex,
        CancellationToken cancellationToken)
    {
        if (!File.Exists(inputPath))
        {
            throw new FileNotFoundException("Input file does not exist.", inputPath);
        }

        Ofdrw.Net.Core.Models.OfdDocumentPackage package;
        await using (var input = File.OpenRead(inputPath))
        {
            package = await new OfdReader().ReadAsync(input, new OfdPackageLoadOptions { DocumentIndex = documentIndex }, cancellationToken).ConfigureAwait(false);
        }
        OfdDocumentEditor.ReorderPages(package, pageOrder);
        await using var output = new AtomicOutput(outputPath);
        var result = await new OfdPackageWriter().WriteWithResultAsync(package, output.Stream, cancellationToken).ConfigureAwait(false);
        foreach (var diagnostic in result.Diagnostics) Console.Error.WriteLine($"Warning: {TerminalText.Escape(diagnostic)}");
        await output.CommitAsync(cancellationToken).ConfigureAwait(false);
    }

    private static async Task<int> MergeAsync(string[] args, CancellationToken cancellationToken)
    {
        if (args.Length == 0)
        {
            PrintHelp();
            return 0;
        }

        var skipUnsupported = false;
        var paths = new List<string>();
        foreach (var arg in args)
        {
            if (arg is "-h" or "--help") { PrintHelp(); return 0; }
            if (arg == "--skip-unsupported") skipUnsupported = true;
            else if (arg.StartsWith("-", StringComparison.Ordinal)) throw new ArgumentException($"Unknown option: {arg}");
            else paths.Add(arg);
        }
        if (paths.Count < 3)
        {
            throw new ArgumentException(
                "Merge requires an output path followed by at least two input OFD files.");
        }

        var outputPath = paths[0];
        var sources = new List<Ofdrw.Net.Core.Models.OfdDocumentPackage>();
        foreach (var inputPath in paths.Skip(1))
        {
            if (!File.Exists(inputPath))
            {
                throw new FileNotFoundException("Input file does not exist.", inputPath);
            }

            await using var input = File.OpenRead(inputPath);
            sources.Add(await new OfdReader().ReadAsync(input, cancellationToken).ConfigureAwait(false));
        }

        var merged = OfdDocumentMerger.MergeWithResult(
            sources,
            new OfdDocumentMergeOptions
            {
                SkipUnsupportedRawElements = skipUnsupported
            },
            cancellationToken);
        await using var output = new AtomicOutput(outputPath);
        foreach (var diagnostic in merged.Diagnostics) Console.Error.WriteLine($"Warning: {TerminalText.Escape(diagnostic)}");
        var writeResult = await new OfdPackageWriter().WriteWithResultAsync(merged.Package, output.Stream, cancellationToken).ConfigureAwait(false);
        foreach (var diagnostic in writeResult.Diagnostics) Console.Error.WriteLine($"Warning: {TerminalText.Escape(diagnostic)}");
        await output.CommitAsync(cancellationToken).ConfigureAwait(false);
        WriteSuccessNotification($"Merged {sources.Count} OFD files -> {outputPath}");
        return 0;
    }

    private static void EnsureDifferentPaths(string inputPath, string outputPath)
        => ConversionPathIdentity.RequireDifferentPaths(inputPath, outputPath);

    private static ConversionMode ResolveMode(string command, string inputPath, string outputPath)
    {
        return command switch
        {
            "docx-to-pdf" => ConversionMode.DocxToPdf,
            "docx-to-ofd" => ConversionMode.DocxToOfd,
            "pdf-to-ofd" => ConversionMode.PdfToOfd,
            "ofd-to-pdf" => ConversionMode.OfdToPdf,
            _ => InferMode(inputPath, outputPath)
        };
    }

    private static ConversionMode InferMode(string inputPath, string outputPath)
    {
        var inputExtension = Path.GetExtension(inputPath).ToLowerInvariant();
        var outputExtension = Path.GetExtension(outputPath).ToLowerInvariant();

        if (inputExtension == ".pdf" && outputExtension == ".ofd")
        {
            return ConversionMode.PdfToOfd;
        }

        if (inputExtension == ".ofd" && outputExtension == ".pdf")
        {
            return ConversionMode.OfdToPdf;
        }

        if (inputExtension == ".docx" && outputExtension == ".pdf")
        {
            return ConversionMode.DocxToPdf;
        }

        if (inputExtension == ".docx" && outputExtension == ".ofd")
        {
            return ConversionMode.DocxToOfd;
        }

        throw new ArgumentException(
            "Unable to infer conversion direction. Use docx-to-pdf, docx-to-ofd, pdf-to-ofd, or ofd-to-pdf.");
    }

    private static CliOptions ParseOptions(string[] args)
    {
        var options = new CliOptions();
        var positionals = new List<string>();
        var seen = new HashSet<string>(StringComparer.Ordinal);

        void Once(string name)
        {
            if (!seen.Add(name)) throw new ArgumentException($"Duplicate {name}.");
        }

        for (var i = 0; i < args.Length; i++)
        {
            var arg = args[i];
            switch (arg)
            {
                case "-h":
                case "--help":
                    options.Help = true;
                    break;
                case "-i":
                case "--input":
                    Once("--input");
                    options.InputPath = ReadValue(args, ref i, arg);
                    break;
                case "-o":
                case "--output":
                    Once("--output");
                    options.OutputPath = ReadValue(args, ref i, arg);
                    break;
                case "-p":
                case "--pages":
                    Once("--pages");
                    options.Pages = ReadValue(args, ref i, arg);
                    break;
                case "--box":
                    if (options.Box is not null) throw new ArgumentException("Duplicate --box.");
                    options.Box = ReadValue(args, ref i, arg);
                    break;
                case "--document":
                    if (options.DocumentIndex.HasValue) throw new ArgumentException("Duplicate --document.");
                    options.DocumentIndex = ParseOneBasedPage(ReadValue(args, ref i, arg));
                    break;
                case "--include-templates":
                    options.IncludeTemplates = true;
                    break;
                case "--json":
                    Once("--json");
                    options.Json = true;
                    break;
                case "--copy-bookmarks":
                    options.CopyBookmarks = true;
                    break;
                case "--copy-attachments":
                    options.CopyAttachments = true;
                    break;
                case "--require-signatures":
                    options.RequireSignatures = true;
                    break;
                case "--libreoffice":
                    Once(arg);
                    options.DocxOnlyOptions.Add(arg);
                    options.LibreOfficePath = ReadValue(args, ref i, arg);
                    break;
                case "--docx-engine":
                    Once(arg);
                    options.DocxOnlyOptions.Add(arg);
                    options.DocxEngine = ParseDocxEngine(ReadValue(args, ref i, arg));
                    break;
                case "--docx-ofd-mode":
                    Once(arg);
                    options.DocxOnlyOptions.Add(arg);
                    options.DocxOfdMode = ParseDocxToOfdMode(ReadValue(args, ref i, arg));
                    break;
                case "--native-embedded-bold-behavior":
                    Once(arg);
                    options.DocxOnlyOptions.Add(arg);
                    options.NativeEmbeddedBoldBehavior = ParseNativeEmbeddedBoldBehavior(ReadValue(args, ref i, arg));
                    break;
                case "--native-font-self-containment":
                    Once(arg);
                    options.DocxOnlyOptions.Add(arg);
                    options.NativeFontSelfContainment = ParseNativeFontSelfContainment(ReadValue(args, ref i, arg));
                    break;
                case "--font-directory":
                    options.DocxOnlyOptions.Add(arg);
                    options.FontDirectories.Add(ReadValue(args, ref i, arg));
                    break;
                default:
                    if (arg.StartsWith("-", StringComparison.Ordinal))
                    {
                        throw new ArgumentException($"Unknown option: {arg}");
                    }

                    positionals.Add(arg);
                    break;
            }
        }

        var next = 0;
        if (options.InputPath is null && next < positionals.Count)
        {
            options.InputPath = positionals[next++];
        }

        if (options.OutputPath is null && next < positionals.Count)
        {
            options.OutputPath = positionals[next++];
        }

        if (next < positionals.Count)
        {
            throw new ArgumentException("Too many positional arguments.");
        }

        return options;
    }

    private static string ReadValue(string[] args, ref int index, string option)
    {
        if (index + 1 >= args.Length)
        {
            throw new ArgumentException($"Missing value for {option}.");
        }

        // A required value owns the next token, including literal -h/--help paths.
        index++;
        return args[index];
    }

    private static IReadOnlyList<int>? ParsePages(string? value)
        => ParsePages(value, MaximumSelectedPages);

    private static IReadOnlyList<int>? ParsePages(string? value, int maximumSelectedPages)
    {
        // Bound splitting and whitespace scanning as well as the eventual page list.
        if (value is not null && value.Length > 32 * maximumSelectedPages)
        {
            throw new ArgumentException("Page selection expression capacity exceeded.");
        }

        if (string.IsNullOrWhiteSpace(value))
        {
            return null;
        }

        var pages = new List<int>();
        foreach (var part in value.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            var range = part.Split('-', StringSplitOptions.TrimEntries);
            if (range.Length is < 1 or > 2)
            {
                throw new ArgumentException($"Invalid page range: {part}");
            }

            var start = ParseOneBasedPage(range[0]);
            var end = range.Length == 1 ? start : ParseOneBasedPage(range[1]);
            if (end < start)
            {
                throw new ArgumentException($"Invalid descending page range: {part}");
            }

            var count = GetPageRangeCount(start, end, maximumSelectedPages - pages.Count);
            for (var offset = 0; offset < count; offset++)
            {
                pages.Add(checked(start + offset));
            }
        }

        return pages;
    }

    private static long GetPageRangeCount(int start, int end, int remainingCapacity)
    {
        var count = checked((long)end - start + 1);
        if (count > remainingCapacity)
        {
            throw new ArgumentException("Selected-page capacity exceeded.");
        }

        return count;
    }

    private static int ParseOneBasedPage(string value)
    {
        if (!int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out var page) || page <= 0)
        {
            throw new ArgumentException($"Invalid page number: {value}");
        }

        return page - 1;
    }

    private static DocxConversionEngine ParseDocxEngine(string value)
    {
        return value.Trim().ToLowerInvariant() switch
        {
            "auto" => DocxConversionEngine.Auto,
            "word" or "microsoft-word" => DocxConversionEngine.MicrosoftWord,
            "libreoffice" => DocxConversionEngine.LibreOffice,
            "builtin" or "built-in" => DocxConversionEngine.BuiltIn,
            _ => throw new ArgumentException(
                "Invalid --docx-engine value. Use auto, word, libreoffice, or built-in.")
        };
    }

    private static DocxToOfdMode ParseDocxToOfdMode(string value)
    {
        return value.Trim().ToLowerInvariant() switch
        {
            "native" => DocxToOfdMode.Native,
            "dual" or "dual-layer" => DocxToOfdMode.DualLayer,
            _ => throw new ArgumentException(
                "Invalid --docx-ofd-mode value. Use native or dual-layer.")
        };
    }

    private static DocxEmbeddedBoldBehavior ParseNativeEmbeddedBoldBehavior(string value)
    {
        return value.Trim().ToLowerInvariant() switch
        {
            "text-stroke" => DocxEmbeddedBoldBehavior.TextStroke,
            "throw" => DocxEmbeddedBoldBehavior.Throw,
            _ => throw new ArgumentException(
                "Invalid --native-embedded-bold-behavior value. Use text-stroke or throw.")
        };
    }

    private static DocxNativeFontSelfContainment ParseNativeFontSelfContainment(string value)
    {
        return value.Trim().ToLowerInvariant() switch
        {
            "compatibility" => DocxNativeFontSelfContainment.Compatibility,
            "require-embedded" => DocxNativeFontSelfContainment.RequireEmbedded,
            _ => throw new ArgumentException(
                "Invalid --native-font-self-containment value. Use compatibility or require-embedded.")
        };
    }

    private static bool IsHelp(string arg)
    {
        return arg is "-h" or "--help" or "help";
    }

    private static bool IsHelpRequested(CliOptions options)
    {
        return options.Help;
    }

    private static void PrintHelp()
    {
        Console.WriteLine("""
        Ofdrw.Net CLI

        Usage:
          ofdrw convert <input> <output> [--pages 1,3-5]
          ofdrw docx-to-pdf --input <input.docx> --output <output.pdf> [--docx-engine auto|word|libreoffice|built-in]
          ofdrw docx-to-ofd --input <input.docx> --output <output.ofd> [--pages 1,3-5] [--docx-ofd-mode native|dual-layer] [--docx-engine auto|word|libreoffice|built-in]
          ofdrw text-to-ofd <input.txt> <output.ofd> [--font-family NAME] [--font-size-mm NUMBER]
          ofdrw pdf-to-ofd --input <input.pdf> --output <output.ofd> [--pages 1,3-5] [--copy-bookmarks] [--copy-attachments]
          ofdrw ofd-to-pdf --input <input.ofd> --output <output.pdf> [--document 2] [--pages 1,3-5]
          ofdrw ofd-to-svg --input <input.ofd> --output <output.svg> [--document 2] [--pages 1]
          ofdrw ofd-to-html --input <input.ofd> --output <output.html> [--document 2] [--pages 3,1,3] [--title text] [--max-pages 200] [--max-output-bytes N] [--max-page-bytes N]
          ofdrw ofd-to-image <input.ofd> <output.png> [--document 2] [--pages 1] [--ppm 5.669291] [--format png|jpeg]
          ofdrw image-to-ofd <input.png> [input2.jpg ...] --output <output.ofd> [--ppm 5.669291] [--page-width 210 --page-height 297]
          ofdrw verify-signatures --input <input.ofd> [--require-signatures]
          ofdrw preflight <input.ofd> [--json] [--output <report.json>] [--allow-multiple-documents] [--allow-encryption]
          ofdrw extract-text <input.ofd> [output.txt] [--include-templates] [--json]
          ofdrw inspect <input.ofd> [--document 2] [--json]
          ofdrw tags <input.ofd> [--document 2] [--json]
          ofdrw medical assess <input.ofd> [--json] [--output <report.json>] [--patient-field NAME] [--file-type-field NAME] [--secret-level-field NAME] [--no-metadata-mapping]
          ofdrw agent-skill [--install <skills-dir>] [--force]
          ofdrw watermark <input.ofd> <output.ofd> [--document 2] --pages 1,2 --text DRAFT
          ofdrw watermark <input.ofd> <output.ofd> --image mark.png --layer-type Foreground
          ofdrw split <input.ofd> <output.ofd> --pages 3,1
          ofdrw mix <output.ofd> <input1.ofd> 1 <input2.ofd> 2
          ofdrw clean-signatures <input.ofd> <output.ofd>
          ofdrw replace-text <input.ofd> <output.ofd> --find TEXT --replace TEXT --trusted-font SHA256:BYTECOUNT [--pages 1,3-5]
          ofdrw locate <input.ofd> --find TEXT [--trusted-font SHA256:BYTECOUNT ...] [--pages 1,3-5] [--document 2] [--json]
          ofdrw reorder <input.ofd> <output.ofd> [--document 2] --pages 3,1,2
          ofdrw delete-pages <input.ofd> <output.ofd> --pages 2,4-5 [--document 2]
          ofdrw crop <input.ofd> <output.ofd> --box X,Y,W,H [--pages 1,3] [--document 2]
          ofdrw attachments list <input.ofd> [--document 2] [--json]
          ofdrw attachments extract <input.ofd> --id ID --output <file|-> [--document 2]
          ofdrw attachments remove <input.ofd> <output.ofd> --id ID [--physical] [--document 2]
          ofdrw areas list <input.ofd> [--document 2] [--json]
          ofdrw areas fill <input.ofd> <output.ofd> --name NAME (--text TEXT | --image FILE) [--font NAME] [--font-size MM] [--document 2]
          ofdrw merge <output.ofd> <input1.ofd> <input2.ofd> [...] [--skip-unsupported]
          ofdrw derive-ofd <input.ofd> <output.ofd> [--json]

        Commands:
          convert     Infer conversion direction from .docx/.pdf/.ofd extensions.
          docx-to-pdf Convert DOCX to PDF using Word on macOS when available, or LibreOffice.
          docx-to-ofd Convert DOCX directly to native OFD text, or use a dual visual/text layer.
          text-to-ofd Convert strict UTF-8 plain text to native OFD with Flow pagination.
          pdf-to-ofd  Convert PDF to OFD.
          ofd-to-pdf  Convert OFD to PDF.
          ofd-to-svg  Convert one OFD page to self-contained SVG.
          ofd-to-html Convert selected OFD pages to a static HTML preview.
          ofd-to-image Export one OFD page to white-background PNG (default) or JPEG.
          image-to-ofd Import PNG/JPEG, one image per page; centered, shrink to fit, no enlargement.
          verify-signatures Verify protected-entry digests and registered signed-value algorithms.
          preflight    Run local archival preflight rules APF-001..006 (not certification).
          extract-text Extract page text, optionally including template text.
          replace-text Replace literal simple text using vetted original Regular fonts and translation-only geometry.
          locate       Read-only keyword search with page and glyph bounds; preview for replace-text.
          reorder      Reorder every page using a complete 1-based page list.
          delete-pages Remove the listed 1-based pages; at least one page must remain.
          crop         Set the page box (millimeters) of the listed pages, default all; content is not moved.
          attachments  List, extract (by ID, to an explicit path) or remove (logical or --physical) attachments.
          areas        List named areas, or fill one blank area with text or a PNG/JPEG while preserving other content's position.
          watermark    Add ordinary text/image objects to selected layers (millimeters).
          split        Select distinct pages in 1-based list order into a new OFD.
          mix          Overlay source/page pairs in input order, first page dimensions.
          clean-signatures Remove all declarations and unreferenced owned signature payloads.
          merge        Merge OFD pages into a self-contained output document.
          derive-ofd   Copy an OFD-A original to a new ordinary OFD (root DocType only) for editing.
                       Content-changing commands refuse OFD-A input with exit code 5.
          inspect      Read-only JSON map of one OFD: DocType, metadata, pages, attachments, custom tags, next steps.
          tags         Read-only custom tags with payload XML and ObjectRef bound to the referenced page text.
          medical      medical assess: GB/T 48666 OFD-H clause assessment (never Pass; exit 2 Fail, 3 Unknown).
          agent-skill  Print the agent skill (SKILL.md) for these commands, or --install it into a skills directory.

        Options:
          text-to-ofd: positional paths or --input/--output; no mixing or duplicate options.
          --font-family, --font-size-mm text-to-ofd: family request and size in millimeters; no font embedding.
          --page-width, --page-height text-to-ofd: paired page dimensions in millimeters.
          --margin-left, --margin-right, --margin-top, --margin-bottom text-to-ofd: nonnegative millimeters.
          --max-input-bytes, --max-characters, --max-pages, --max-text-elements text-to-ofd: positive budgets.
          -i, --input   Input file path.
          -o, --output  Output file path.
          -p, --pages   1-based page list or ranges, for example 1,3-5.
          --document   1-based DocBody position for OFD read/export and supported edits; default 1.
          --ppm         Image commands: finite positive pixels per millimeter; default 144/25.4.
          --format      ofd-to-image: png (default) or jpeg, independent of filename.
          --jpeg-quality ofd-to-image: quality 1-100 (default 90).
          image-to-ofd: use --output, or a final positional .ofd destination; inputs retain argument order.
          --page-width, --page-height image-to-ofd: paired dimensions in millimeters; default natural image size.
          --max-pixels, --max-working-bytes, --max-input-bytes, --max-output-bytes Image command budgets.
          --max-pdf-bytes, --max-signature-appearances ofd-to-image: PDF bytes / selected stamp count budgets.
          --max-total-input-bytes, --max-pages, --max-entries image-to-ofd: cumulative input/page/entry budgets.
          --include-templates Include template text during extraction.
          --copy-bookmarks, --copy-attachments Copy PDF outline destinations and embedded files, respectively, during PDF to OFD conversion. Both default to off.
          --require-signatures verify-signatures: treat a document without signature declarations as a failure (exit 4).
          --skip-unsupported  Drop unsupported raw objects during merge.
          --docx-engine      DOCX renderer: auto, word (macOS), libreoffice, or built-in.
          --docx-ofd-mode    DOCX to OFD mode: native (default, no PDF) or dual-layer.
          --native-embedded-bold-behavior Native embedded bold: text-stroke (default) or throw.
                             throw requires a physical bold face for selected embedded text, not name-only text.
          --native-font-self-containment Native DOCX to OFD fonts: compatibility (default) or require-embedded.
                             require-embedded embeds every used font's own bytes (system Chinese families included)
                             or fails; fonts restricted by OS/2.fsType are rejected. fsType is not a licence grant.
          --libreoffice       Path to the LibreOffice soffice executable for DOCX conversion.
          --font-directory    Additional font directory for DOCX rendering; may be repeated.
          -h, --help    Show help.
        """);
    }

    private sealed class CliOptions
    {
        public bool Json { get; set; }

        public string? InputPath { get; set; }

        public string? OutputPath { get; set; }

        public string? Pages { get; set; }
        public string? Box { get; set; }
        public int? DocumentIndex { get; set; }

        public bool IncludeTemplates { get; set; }
        public bool RequireSignatures { get; set; }
        public bool CopyBookmarks { get; set; }
        public bool CopyAttachments { get; set; }

        public string? LibreOfficePath { get; set; }

        public DocxConversionEngine DocxEngine { get; set; } = DocxConversionEngine.Auto;

        public DocxToOfdMode DocxOfdMode { get; set; } = DocxToOfdMode.Native;

        public DocxEmbeddedBoldBehavior NativeEmbeddedBoldBehavior { get; set; } = DocxEmbeddedBoldBehavior.TextStroke;

        public DocxNativeFontSelfContainment NativeFontSelfContainment { get; set; } = DocxNativeFontSelfContainment.Compatibility;

        public List<string> FontDirectories { get; } = new();

        public List<string> DocxOnlyOptions { get; } = new();

        public bool Help { get; set; }
    }

    private enum ConversionMode
    {
        DocxToPdf,
        DocxToOfd,
        PdfToOfd,
        OfdToPdf
    }
}
