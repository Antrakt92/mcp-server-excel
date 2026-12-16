using Sbroenne.ExcelMcp.Core.Commands;
using Sbroenne.ExcelMcp.Core.Models;

namespace Sbroenne.ExcelMcp.Core.Utilities;

/// <summary>Explain a strict module-source difference without returning source or attribute values.</summary>
internal static class VbaSourceDifference
{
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
        return new(name, text, attributes) { ControlChange = controls };
    }

    private static string CompareLines(ReadOnlySpan<char> left, ReadOnlySpan<char> right, string? key,
        CancellationToken token, bool checkPosition = false)
    {
        string result = "unchanged";
        bool continued = false;
        while (true)
        {
            var a = Next(ref left, key, token, out int skippedLeft);
            var b = Next(ref right, key, token, out int skippedRight);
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
            continued = a.TrimEnd().EndsWith(" _", StringComparison.Ordinal);
        }
    }

    // Only classify a numeric second field when the entire surrounding record matches.
    private static bool OnlyControlNumberDiffers(ReadOnlySpan<char> a, ReadOnlySpan<char> b)
    {
        const string prefix = "Attribute VB_Control = \"";
        if (!a.StartsWith(prefix, StringComparison.Ordinal) || !a.TrimEnd().EndsWith('"'))
            return false;
        int comma = a.IndexOf(',');
        if (comma <= prefix.Length || a[comma + 1] != ' ' || a.TrimEnd()[prefix.Length..^1].Contains('"'))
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

    // Keep line endings and repeated attributes. Avoid allocating one object per line.
    private static ReadOnlySpan<char> Next(ref ReadOnlySpan<char> source, string? key, CancellationToken token, out int skipped)
    {
        skipped = 0;
        while (!source.IsEmpty)
        {
            token.ThrowIfCancellationRequested();
            int split = source.IndexOfAny('\r', '\n');
            int length = split < 0 ? source.Length : split + 1;
            if (length < source.Length && source[length - 1] == '\r' && source[length] == '\n')
                length++;
            var line = source[..length];
            source = source[length..];
            var label = AttributeKey(line);
            if (key == "*" ? label is not null : label == key)
                return line;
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
