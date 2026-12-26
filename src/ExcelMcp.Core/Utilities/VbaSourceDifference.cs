using Sbroenne.ExcelMcp.Core.Commands;
using Sbroenne.ExcelMcp.Core.Models;

namespace Sbroenne.ExcelMcp.Core.Utilities;

/// <summary>Explain a strict module-source difference without returning source or attribute values.</summary>
internal static class VbaSourceDifference
{
    private const string ControlPrefix = "Attribute VB_Control = \"";
    private const int MaxControlRecords = 4096;

    internal static WorkbookVbaSourceDifference Compare(string name, string before, string after, CancellationToken token)
    {
        string text = CompareLines(before, after, null, token);
        var attributes = new List<string>();
        string? controls = null;
        if (CompareLines(before, after, "*", token, checkPosition: text != "changed") != "unchanged")
        {
            foreach (string key in new[] { "VB_Base", "VB_Control", "other" })
            {
                string result = CompareLines(before, after, key, token);
                if (result == "unchanged") continue;
                attributes.Add(key);
                if (key == "VB_Control") controls = result;
            }
            // Identical per-key sequences can still differ in their interleaving.
            if (attributes.Count == 0) attributes.Add("other");
        }
        return new(name, text, attributes)
        {
            ControlChange = controls,
            BaseChange = attributes.Contains("VB_Base") ? CompareBase(before, after, token) : null,
            ControlOrderChange = controls == "changed" ? CompareControlOrder(before, after, token) : null
        };
    }

    private static string CompareLines(ReadOnlySpan<char> left, ReadOnlySpan<char> right, string? key,
        CancellationToken token, bool checkPosition = false)
    {
        string result = "unchanged";
        bool continued = false;
        while (true)
        {
            var a = Next(ref left, key, token, out int skippedLeft, continued);
            var b = Next(ref right, key, token, out int skippedRight, continued);
            if (a.IsEmpty && b.IsEmpty) return result;
            if (checkPosition && skippedLeft != skippedRight) return "changed";
            if (!a.SequenceEqual(b))
            {
                if (key == "VB_Control" && OnlyControlNumberDiffers(a, b))
                    result = "secondFieldOnly";
                else if (key is null && !continued && OnlyCaseDiffers(a, b))
                    result = "identifierCaseOnly";
                else
                    return "changed";
            }
            // A continued comment can make the next physical line look like executable code.
            continued = IsContinued(a);
        }
    }

    private static string CompareBase(ReadOnlySpan<char> left, ReadOnlySpan<char> right, CancellationToken token)
    {
        const string prefix = "Attribute VB_Base = \"0";
        var a = NextCandidate(ref left, "VB_Base", token);
        var b = NextCandidate(ref right, "VB_Base", token);
        int end = a.TrimEnd("\r\n").Length - 1;
        if (!a.StartsWith(prefix, StringComparison.Ordinal) || !b.StartsWith(prefix, StringComparison.Ordinal) ||
            end <= prefix.Length || a[end] != '"' || a.Length != b.Length || !a[end..].SequenceEqual(b[end..]) ||
            !NextCandidate(ref left, "VB_Base", token).IsEmpty || !NextCandidate(ref right, "VB_Base", token).IsEmpty)
            return "changed";

        return BracedGuid(a[prefix.Length..end], out var before) &&
            BracedGuid(b[prefix.Length..end], out var after) && before != after
            ? "guidOnly" : "changed";

        static bool BracedGuid(ReadOnlySpan<char> text, out Guid value) =>
            Guid.TryParseExact(text, "B", out value) && text.Equals(value.ToString("B"), StringComparison.OrdinalIgnoreCase);
    }

    private static string? CompareControlOrder(ReadOnlySpan<char> left, ReadOnlySpan<char> right, CancellationToken token)
    {
        // Case variants are ambiguous as identities. The actual matched records must still agree exactly.
        var originals = new Dictionary<string, (int Position, string Line)>(StringComparer.OrdinalIgnoreCase);
        while (true)
        {
            var line = NextCandidate(ref left, "VB_Control", token);
            if (line.IsEmpty) break;
            if (originals.Count == MaxControlRecords || ControlName(line) is not string name ||
                !originals.TryAdd(name, (originals.Count, line.ToString())))
                return null;
        }

        bool reordered = false, renumbered = false;
        int position = 0;
        while (true)
        {
            var line = NextCandidate(ref right, "VB_Control", token);
            if (line.IsEmpty) break;
            if (ControlName(line) is not string name || !originals.Remove(name, out var original))
                return null;
            reordered |= original.Position != position++;
            if (line.SequenceEqual(original.Line)) continue;
            if (!OnlyControlNumberDiffers(original.Line, line)) return null;
            renumbered = true;
        }
        if (!reordered || originals.Count != 0) return null;
        return renumbered ? "orderAndSecondField" : "orderOnly";
    }

    private static string? ControlName(ReadOnlySpan<char> line)
    {
        line = line.TrimEnd("\r\n");
        if (!line.StartsWith(ControlPrefix, StringComparison.Ordinal) || line.Length == ControlPrefix.Length || !line.EndsWith('"'))
            return null;
        var value = line[ControlPrefix.Length..^1];
        Span<Range> fields = stackalloc Range[6];
        if (value.Split(fields, ", ") != 5 || !Identifier(value[fields[0]]) || !Digits(value[fields[1]]) ||
            !Digits(value[fields[2]]) || !Identifier(value[fields[3]]) || !Identifier(value[fields[4]]))
            return null;
        return value[fields[0]].ToString();

        static bool Digits(ReadOnlySpan<char> field) => !field.IsEmpty && !field.ContainsAnyExceptInRange('0', '9');
        static bool Identifier(ReadOnlySpan<char> field)
        {
            if (field.IsEmpty || !char.IsLetter(field[0])) return false;
            foreach (char c in field)
                if (!char.IsLetterOrDigit(c) && c != '_') return false;
            return true;
        }
    }

    // Only classify a numeric second field when the entire surrounding record matches.
    private static bool OnlyControlNumberDiffers(ReadOnlySpan<char> a, ReadOnlySpan<char> b)
    {
        if (!a.StartsWith(ControlPrefix, StringComparison.Ordinal) || !a.TrimEnd().EndsWith('"'))
            return false;
        int comma = a.IndexOf(',');
        if (comma <= ControlPrefix.Length || a[comma + 1] != ' ' || a.TrimEnd()[ControlPrefix.Length..^1].Contains('"'))
            return false;
        int start = comma + 2;
        if (!b.StartsWith(a[..start], StringComparison.Ordinal))
            return false;
        a = a[start..];
        b = b[start..];
        int i = a.IndexOf(',');
        int j = b.IndexOf(',');
        return i > 0 && j > 0 && !a[..i].ContainsAnyExceptInRange('0', '9') &&
            !b[..j].ContainsAnyExceptInRange('0', '9') && a[i..].SequenceEqual(b[j..]);
    }

    // Include malformed candidates so they cannot silently drop out of a GUID or permutation check.
    private static ReadOnlySpan<char> NextCandidate(ref ReadOnlySpan<char> source, string key, CancellationToken token) =>
        Next(ref source, key, token, out _, continued: false, includeMalformed: true);

    private static bool IsContinued(ReadOnlySpan<char> line)
    {
        var trimmed = line.TrimEnd();
        return trimmed.Length >= 2 && trimmed[^1] == '_' && char.IsWhiteSpace(trimmed[^2]);
    }

    // Keep line endings and repeated attributes. Avoid allocating one object per line.
    private static ReadOnlySpan<char> ReadLine(ref ReadOnlySpan<char> source, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        int split = source.IndexOfAny('\r', '\n');
        int length = split < 0 ? source.Length : split + 1;
        if (length < source.Length && source[length - 1] == '\r' && source[length] == '\n')
            length++;
        var line = source[..length];
        source = source[length..];
        return line;
    }

    private static ReadOnlySpan<char> Next(ref ReadOnlySpan<char> source, string? key, CancellationToken token,
        out int skipped, bool continued, bool includeMalformed = false)
    {
        skipped = 0;
        while (!source.IsEmpty)
        {
            var line = ReadLine(ref source, token);
            if (includeMalformed)
            {
                const string prefix = "Attribute";
                var trimmed = line.TrimStart();
                if (!continued && trimmed.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) &&
                    trimmed[prefix.Length..].TrimStart().StartsWith(key, StringComparison.OrdinalIgnoreCase))
                    return line;
            }
            else
            {
                var label = continued ? null : AttributeKey(line);
                if (key == "*" ? label is not null : label == key)
                    return line;
            }
            continued = IsContinued(line);
            skipped++;
        }
        return default;
    }

    private static string? AttributeKey(ReadOnlySpan<char> line)
    {
        const string prefix = "Attribute ";
        if (!line.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
            return null;
        line = line[prefix.Length..];
        int equals = line.IndexOf('=');
        if (equals <= 0)
            return null;
        var name = line[..equals].Trim();
        var value = line[(equals + 1)..].Trim();
        if (value.IsEmpty) return null;
        foreach (char c in name)
            if (!char.IsLetterOrDigit(c) && c is not ('_' or '.')) return null;
        var member = name[(name.LastIndexOf('.') + 1)..];
        if (!member.StartsWith("VB_", StringComparison.OrdinalIgnoreCase))
            return null;
        // Reject compound statements even if their first token resembles a hidden attribute.
        bool quoted = false;
        foreach (char c in value)
        {
            if (c == '"') quoted = !quoted;
            if (!quoted && c is ':' or '\'') return null;
        }
        if (quoted) return null;
        return name switch { "VB_Base" => "VB_Base", "VB_Control" => "VB_Control", _ => "other" };
    }

    private static bool OnlyCaseDiffers(ReadOnlySpan<char> a, ReadOnlySpan<char> b)
    {
        if (a.Length != b.Length || a.ContainsAny('[', ']', '#') || a.Contains('&'))
            return false;
        var body = a.TrimEnd("\r\n");
        if (!a[body.Length..].SequenceEqual(b[body.Length..])) return false;
        a = body;
        b = b[..body.Length];
        int comment = VbaModuleSource.CommentStart(a);
        bool inToken = false;
        bool inNumber = false;
        bool quoted = false;
        for (int i = 0; i < a.Length; i++)
        {
            if (a[i] == '"') quoted = !quoted;
            if (!inToken) inNumber = char.IsDigit(a[i]);
            inToken = char.IsLetterOrDigit(a[i]) || a[i] == '_';
            if (a[i] == b[i]) continue;
            if (quoted || inNumber || i >= comment || !char.IsLetter(a[i]) || !char.IsLetter(b[i]) ||
                !a.Slice(i, 1).Equals(b.Slice(i, 1), StringComparison.OrdinalIgnoreCase))
                return false;
        }
        return !quoted;
    }
}
