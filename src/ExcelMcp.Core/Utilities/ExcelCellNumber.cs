using System.Globalization;
using System.Text.Json;

namespace Sbroenne.ExcelMcp.Core.Utilities;

/// <summary>Validate numeric cell inputs before a write or an optimistic comparison.</summary>
internal static class ExcelCellNumber
{
    internal const string Requirements =
        "Excel cell values must use finite numbers that round-trip without losing precision or underflowing. " +
        "Use literal text for identifiers or digits that must be preserved exactly.";

    internal static double Read(JsonElement token)
    {
        // The entire safe integer range has a unique representation. Avoid allocating
        // the original JSON token for the common case of integer matrices.
        if (token.TryGetInt64(out long integer) && integer is >= -9_007_199_254_740_991 and <= 9_007_199_254_740_991)
            return integer;

        return RequireRoundTrip(token.GetDouble(), token.GetRawText());
    }

    internal static double ReadWideNumber(object value) =>
        RequireRoundTrip(Convert.ToDouble(value, CultureInfo.InvariantCulture),
            ((IFormattable)value).ToString(null, CultureInfo.InvariantCulture));

    internal static double RequireRoundTrip(double number, ReadOnlySpan<char> source)
    {
        // Excel flushes subnormal values to zero. A token may already have underflowed
        // to zero in the JSON reader, so checking the double alone is insufficient.
        Span<char> formatted = stackalloc char[32];
        if (!double.IsFinite(number) || double.IsSubnormal(number) ||
            !number.TryFormat(formatted, out int length, "R", CultureInfo.InvariantCulture) ||
            !TrySignificand(source, out ulong input) ||
            !TrySignificand(formatted[..length], out ulong output) || input != output)
        {
            throw new ArgumentException(Requirements);
        }
        return number;
    }

    // Both spellings already parse to the same finite double. For nonzero normal
    // values, equal significant digits therefore also imply the same decimal scale.
    // Compare digits directly, without rounding via decimal or expanding exponents.
    private static bool TrySignificand(ReadOnlySpan<char> text, out ulong digits)
    {
        digits = 0;
        int exponent = text.IndexOfAny('e', 'E');
        if (exponent >= 0)
            text = text[..exponent];
        int start = text.IndexOfAnyInRange('1', '9');
        if (start < 0)
            return true;
        int end = text.LastIndexOfAnyInRange('1', '9');
        if (end - start + 1 > 18) // At most 17 round-trip digits and a decimal point.
            return false;
        foreach (char c in text[start..(end + 1)])
        {
            if (c != '.')
                digits = digits * 10 + (uint)(c - '0');
        }
        return true;
    }
}
