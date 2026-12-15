using System.Globalization;

internal static class CliOptionCursor
{
    internal static string ReadValue(string[] args, ref int index, string option)
    {
        if (index + 1 >= args.Length) throw new ArgumentException($"Missing value for {option}.");
        // A required value owns the next token, including literal -h/--help paths.
        index++;
        return args[index];
    }

    internal static string RequireValue(string[] args, ref int index, string option, bool rejectEmpty = false)
    {
        if (index + 1 >= args.Length || (rejectEmpty && args[index + 1].Length == 0))
            throw new ArgumentException($"{option} requires a value.");
        return args[++index];
    }

    internal static double ParsePositiveDouble(string value, string option, bool allowZero = false)
    {
        if (!double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ||
            !double.IsFinite(number) || (allowZero ? number < 0 : number <= 0))
            throw new ArgumentException($"{option} requires a finite {(allowZero ? "nonnegative" : "positive")} number.");
        return number;
    }

    internal static long ParsePositiveLong(string value, string option)
    {
        if (!long.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out var number) || number <= 0)
            throw new ArgumentException($"{option} requires a positive integer.");
        return number;
    }

    internal static int ParsePositiveInt(string value, string option)
    {
        var number = ParsePositiveLong(value, option);
        if (number > int.MaxValue) throw new ArgumentException($"{option} exceeds the integer limit.");
        return (int)number;
    }
}
