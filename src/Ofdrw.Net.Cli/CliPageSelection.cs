using System.Globalization;

internal static class CliPageSelection
{
    private readonly record struct RangeParseProfile(
        bool RemoveEmptyCommaEntries,
        bool TrimRangeParts,
        bool TrimSegmentsOnly,
        bool RequireDistinct,
        bool ReadOnlyWrapper,
        Func<string, string> InvalidRangeMessage,
        Func<string, string> DescendingRangeMessage,
        Func<string, string> InvalidNumberMessage,
        string CapacityMessage,
        string DuplicateMessage);

    private static readonly RangeParseProfile StandardProfile = new(
        RemoveEmptyCommaEntries: true,
        TrimRangeParts: true,
        TrimSegmentsOnly: false,
        RequireDistinct: false,
        ReadOnlyWrapper: false,
        InvalidRangeMessage: part => $"Invalid page range: {part}",
        DescendingRangeMessage: part => $"Invalid descending page range: {part}",
        InvalidNumberMessage: token => $"Invalid page number: {token}",
        CapacityMessage: "Selected-page capacity exceeded.",
        DuplicateMessage: string.Empty);

    private static readonly RangeParseProfile ReplacementProfile = new(
        RemoveEmptyCommaEntries: false,
        TrimRangeParts: false,
        TrimSegmentsOnly: false,
        RequireDistinct: true,
        ReadOnlyWrapper: true,
        InvalidRangeMessage: _ => "Page numbers must be positive 1-based integers.",
        DescendingRangeMessage: _ => "Invalid replacement page range.",
        InvalidNumberMessage: _ => "Page numbers must be positive 1-based integers.",
        CapacityMessage: "Replacement selected-page capacity exceeded.",
        DuplicateMessage: "Replacement page positions must be distinct.");

    private static readonly RangeParseProfile HtmlProfile = new(
        RemoveEmptyCommaEntries: false,
        TrimRangeParts: false,
        TrimSegmentsOnly: true,
        RequireDistinct: false,
        ReadOnlyWrapper: false,
        InvalidRangeMessage: _ => "Invalid HTML page selection.",
        DescendingRangeMessage: _ => "Invalid HTML page range.",
        InvalidNumberMessage: _ => "Invalid HTML page selection.",
        CapacityMessage: "HTML page selection capacity exceeded.",
        DuplicateMessage: string.Empty);

    internal static IReadOnlyList<int>? ParsePages(string? value, int maximumSelectedPages)
    {
        if (value is not null && value.Length > 32 * maximumSelectedPages)
            throw new ArgumentException("Page selection expression capacity exceeded.");
        if (string.IsNullOrWhiteSpace(value)) return null;
        return ParseRangesCore(value, maximumSelectedPages, StandardProfile, CancellationToken.None);
    }

    internal static IReadOnlyList<int> ParseDistinctPages(string value, int maximumSelectedPages)
    {
        if (value.Length == 0 || value.Length > 32 * maximumSelectedPages)
            throw new ArgumentException("Invalid replacement page selection.");
        return ParseRangesCore(value, maximumSelectedPages, ReplacementProfile, CancellationToken.None);
    }

    internal static IReadOnlyList<int>? ParseHtmlPages(string? value, int maximum, CancellationToken token)
    {
        if (value is null) return null;
        if (maximum <= 0 || value.Length == 0 || value.Length > 8192)
            throw new ArgumentException("Invalid HTML page selection length/limit.");
        return ParseRangesCore(value, maximum, HtmlProfile, token);
    }

    internal static long GetPageRangeCount(int start, int end, int remainingCapacity)
        => GetPageRangeCountCore(start, end, remainingCapacity, StandardProfile.CapacityMessage);

    internal static int ParseOneBasedPage(string value)
        => ParseOneBasedPageCore(value, StandardProfile.InvalidNumberMessage);

    private static IReadOnlyList<int> ParseRangesCore(string value, int maximumSelectedPages,
        RangeParseProfile profile, CancellationToken token)
    {
        var splitOptions = profile.RemoveEmptyCommaEntries
            ? StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries
            : StringSplitOptions.None;
        var rangeOptions = profile.TrimRangeParts ? StringSplitOptions.TrimEntries : StringSplitOptions.None;
        var pages = new List<int>();
        var seen = profile.RequireDistinct ? new HashSet<int>() : null;

        foreach (var rawSegment in value.Split(',', splitOptions))
        {
            token.ThrowIfCancellationRequested();
            var segment = profile.TrimSegmentsOnly ? rawSegment.Trim() : rawSegment;
            var range = segment.Split('-', rangeOptions);
            if (range.Length is < 1 or > 2)
                throw new ArgumentException(profile.InvalidRangeMessage(segment));

            var start = ParseOneBasedPageCore(range[0], profile.InvalidNumberMessage);
            int end;
            if (range.Length == 1)
                end = start;
            else
            {
                if (!int.TryParse(range[1], NumberStyles.None, CultureInfo.InvariantCulture, out var lastPage) || lastPage <= 0)
                    throw new ArgumentException(profile.TrimRangeParts
                        ? profile.InvalidNumberMessage(range[1])
                        : profile.DescendingRangeMessage(segment));
                end = lastPage - 1;
            }

            if (end < start) throw new ArgumentException(profile.DescendingRangeMessage(segment));
            var count = GetPageRangeCountCore(start, end, maximumSelectedPages - pages.Count, profile.CapacityMessage);
            for (var offset = 0; offset < count; offset++)
            {
                token.ThrowIfCancellationRequested();
                var index = checked(start + offset);
                if (seen is not null && !seen.Add(index)) throw new ArgumentException(profile.DuplicateMessage);
                pages.Add(index);
            }
        }

        return profile.ReadOnlyWrapper ? Array.AsReadOnly(pages.ToArray()) : pages;
    }

    private static long GetPageRangeCountCore(int start, int end, int remainingCapacity, string message)
    {
        var count = checked((long)end - start + 1);
        if (count > remainingCapacity) throw new ArgumentException(message);
        return count;
    }

    private static int ParseOneBasedPageCore(string value, Func<string, string> errorMessage)
    {
        if (!int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out var page) || page <= 0)
            throw new ArgumentException(errorMessage(value));
        return page - 1;
    }
}
