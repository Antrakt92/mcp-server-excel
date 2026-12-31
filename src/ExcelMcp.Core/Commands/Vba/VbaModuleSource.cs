using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using Sbroenne.ExcelMcp.Core.Models;

namespace Sbroenne.ExcelMcp.Core.Commands;

internal static class VbaModuleSource
{
    private static readonly Regex ExportAttribute = new(@"^\s*Attribute\s+VB_[A-Za-z0-9_]+\s*=", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    internal static string Normalize(string source)
    {
        ArgumentNullException.ThrowIfNull(source);
        var lines = NormalizeLines(source).Split('\n');
        var retained = new List<string>();
        var seenCode = false;
        var comments = new CommentScanner();
        foreach (var line in lines)
        {
            var trimmed = comments.Continued ? string.Empty : line.TrimStart();
            comments.Advance(line);
            if (line.Contains('\0') || line.Length > 1023 ||
                Regex.IsMatch(trimmed, @"^VERSION\s+\d", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant) ||
                trimmed.Equals("BEGIN", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Unsupported VBA export header, NUL, or source line longer than 1023 characters.", nameof(source));
            if (trimmed.StartsWith("Attribute ", StringComparison.OrdinalIgnoreCase))
            {
                if (seenCode || !ExportAttribute.IsMatch(line))
                    throw new ArgumentException("Only leading module export Attribute VB_* metadata can be omitted safely.", nameof(source));
                continue;
            }
            if (!string.IsNullOrWhiteSpace(line)) seenCode = true;
            retained.Add(line);
        }
        return string.Join("\r\n", retained).TrimEnd('\r', '\n');
    }

    internal static string ComputeHash(string source) =>
        Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(NormalizeLines(source).TrimEnd('\n'))));

    internal static int CountLines(string source)
    {
        var normalized = NormalizeLines(source).TrimEnd('\n');
        return normalized.Length == 0 ? 0 : normalized.Count(character => character == '\n') + 1;
    }

    internal static void ValidateExpectedHash(string? expectedHash)
    {
        if (expectedHash is not null && (expectedHash.Length != 64 || expectedHash.Any(character => !Uri.IsHexDigit(character))))
            throw new ArgumentException("expectedSourceHash must be a 64-character source fingerprint.", nameof(expectedHash));
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "After a source mutation fails, preserve the primary exception and separately transport any read-back failure in VbaSourceEditState. No failure is treated as success and no rollback runs.")]
    internal static string Replace(string moduleName, string? expectedHash, string source,
        Func<string> read, Action delete, Action<string> insert, Action<string, string>? prepare = null,
        CancellationToken cancellationToken = default)
    {
        string normalized = Normalize(source);
        ValidateExpectedHash(expectedHash);
        string current = read();
        if (expectedHash is not null && !CryptographicOperations.FixedTimeEquals(
            Convert.FromHexString(ComputeHash(current)), Convert.FromHexString(expectedHash)))
            throw new OperationFailureException(OperationFailureCategory.Conflict, "The module changed after it was read. Read it again before replacing it.");
        if (prepare is not null)
        {
            if (MatchesStoredSource(current, normalized))
            {
                cancellationToken.ThrowIfCancellationRequested();
                return current;
            }

            prepare(current, normalized);
        }

        cancellationToken.ThrowIfCancellationRequested();
        string phase = "deleting";
        (int Line, string Kind)? mismatch = null;
        try
        {
            delete();
            phase = "inserting";
            if (normalized.Length != 0) insert(normalized);
            phase = "verifying";
            string stored = read();
            mismatch = FindReadBackMismatch(normalized, stored, allowTrimmedCodeLineEnds: true);
            if (mismatch is not null)
                throw new InvalidOperationException("The source read back from Excel differs from the supplied replacement.");
            return stored;
        }
        catch (Exception ex)
        {
            throw DescribeEditFailure(moduleName, phase, ex, read, mismatch);
        }
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "Import owns the created-component state. Report the primary error and independent name/source read-back failures without deleting a created component or reporting success.")]
    internal static void Import(string moduleName, string source, IEnumerable<string> existingNames,
        Action create, Action<string> rename, Action<string> insert, Func<string> actualName, Func<string> read)
    {
        string normalized = Normalize(source);
        if (existingNames.Contains(moduleName, StringComparer.OrdinalIgnoreCase))
            throw new OperationFailureException(OperationFailureCategory.Conflict,
                $"Module '{moduleName}' already exists. Use update or replace-module to modify it.");
        string phase = "creating";
        (int Line, string Kind)? mismatch = null;
        try
        {
            create();
            phase = "naming";
            rename(moduleName);
            phase = "inserting";
            if (normalized.Length != 0) insert(normalized);
            phase = "verifying";
            mismatch = FindReadBackMismatch(normalized, read(), allowTrimmedCodeLineEnds: true);
            if (mismatch is not null)
                throw new InvalidOperationException("Imported source read back from Excel differs from the supplied source.");
        }
        catch (Exception ex)
        {
            string observedName = string.Empty;
            string? hash = null;
            int? lineCount = null;
            var readBackErrors = new List<string>();
            try { observedName = actualName(); }
            catch (Exception nameFailure) { readBackErrors.Add($"Component name: {nameFailure.Message}"); }
            try
            {
                string observed = read();
                hash = ComputeHash(observed);
                lineCount = CountLines(observed);
            }
            catch (Exception readFailure) { readBackErrors.Add($"Source: {readFailure.Message}"); }
            throw new VbaSourceEditException(
                $"VBA import of '{moduleName}' failed after component creation started. No component was removed or source restored; inspect the observed state before continuing.", ex,
                new VbaSourceEditState
                {
                    ModuleName = observedName,
                    Phase = phase,
                    SourceHash = hash,
                    LineCount = lineCount,
                    ReadBackError = readBackErrors.Count == 0 ? null : string.Join(" ", readBackErrors),
                    FirstDifferentLine = mismatch?.Line,
                    MismatchKind = mismatch?.Kind
                });
        }
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "Observed source is secondary to the primary mutation failure. Preserve both and never roll back.")]
    internal static VbaSourceEditException DescribeEditFailure(string moduleName, string phase,
        Exception failure, Func<string> read, (int Line, string Kind)? mismatch)
    {
        string? hash = null;
        int? lineCount = null;
        string? readBackError = null;
        try
        {
            string observed = read();
            hash = ComputeHash(observed);
            lineCount = CountLines(observed);
        }
        catch (Exception readFailure) { readBackError = readFailure.Message; }
        return new VbaSourceEditException("VBA source editing failed after mutation started. No rollback was attempted; inspect the observed module state before continuing.", failure,
            new VbaSourceEditState
            {
                ModuleName = moduleName,
                Phase = phase,
                SourceHash = hash,
                LineCount = lineCount,
                ReadBackError = readBackError,
                FirstDifferentLine = mismatch?.Line,
                MismatchKind = mismatch?.Kind
            });
    }

    internal static (int Line, string Kind)? FindReadBackMismatch(string expected, string observed, bool allowTrimmedCodeLineEnds = false)
    {
        return CompareLines(expected, observed, allowTrimmedCodeLineEnds, ignoreIdentifierCase: true);
    }

    // Before the edit, keep casing changes intentional. After it, allow VBE to recase identifiers.
    private static bool MatchesStoredSource(string stored, string supplied) =>
        CompareLines(supplied, stored, allowTrimmedCodeLineEnds: true, ignoreIdentifierCase: false) is null;

    private static (int Line, string Kind)? CompareLines(string expected, string observed,
        bool allowTrimmedCodeLineEnds, bool ignoreIdentifierCase)
    {
        expected = NormalizeLines(expected).TrimEnd('\n');
        observed = NormalizeLines(observed).TrimEnd('\n');
        if (expected.Equals(observed, StringComparison.Ordinal))
            return null;

        string[] expectedLines = expected.Length == 0 ? [] : expected.Split('\n');
        string[] observedLines = observed.Length == 0 ? [] : observed.Split('\n');
        int sharedLines = Math.Min(expectedLines.Length, observedLines.Length);
        int? firstDifferentLine = null;
        bool spacingOnly = expectedLines.Length == observedLines.Length;
        var comments = new CommentScanner();
        for (int index = 0; index < sharedLines; index++)
        {
            string expectedLine = expectedLines[index];
            string observedLine = observedLines[index];
            bool inComment = comments.Continued;
            int comment = comments.Advance(expectedLine);
            if (expectedLine == observedLine)
                continue;
            if (inComment)
                return (firstDifferentLine ?? index + 1, "sourceChanged");

            if (ignoreIdentifierCase)
                expectedLine = CanonicalLine(expectedLine, comment);
            observedLine = CanonicalLine(observedLine, CommentStart(observedLine), expectedLine, ignoreIdentifierCase);
            if (expectedLine == observedLine)
                continue;
            if (allowTrimmedCodeLineEnds && EditorTrimmedCodeLineEnd(expectedLine, observedLine))
                continue;

            firstDifferentLine ??= index + 1;
            if (!spacingOnly || !ignoreIdentifierCase)
                break;

            string? expectedSpacing = CollapseCodeSpacing(expectedLine);
            if (expectedSpacing is null || !expectedSpacing.Equals(CollapseCodeSpacing(observedLine), StringComparison.Ordinal))
            {
                spacingOnly = false;
                break;
            }
        }
        if (firstDifferentLine is null && expectedLines.Length == observedLines.Length)
            return null;

        return (firstDifferentLine ?? sharedLines + 1, spacingOnly ? "codeSpacing" : "sourceChanged");
    }

    private static bool EditorTrimmedCodeLineEnd(string expected, string observed)
    {
        if (observed.Length >= expected.Length || !expected.StartsWith(observed, StringComparison.Ordinal) ||
            expected.AsSpan(observed.Length).IndexOfAnyExcept(' ') >= 0)
            return false;

        // Compare only a physical code line and leave strings, comments and
        // continuation lines strict. Bracketed expressions and date literals
        // are outside this comparison's lexer.
        var code = observed.AsSpan().TrimEnd(" \t");
        if (code.IsWhiteSpace() || (code[^1] == '_' && (code.Length == 1 || char.IsWhiteSpace(code[^2]))) ||
            CommentStart(observed) != observed.Length)
            return false;

        bool quoted = false;
        foreach (char character in code)
        {
            if (character == '"')
                quoted = !quoted;
            else if (!quoted && character is '[' or ']' or '#')
                return false;
        }

        return !quoted;
    }

    // Used only to describe a failed comparison. Keep token boundaries, strings and comments verbatim.
    private static string? CollapseCodeSpacing(string line)
    {
        int comment = CommentStart(line);
        var result = new StringBuilder(line.Length);
        bool quoted = false;
        for (int index = 0; index < comment; index++)
        {
            char character = line[index];
            if (!quoted && character is '[' or ']' or '#')
                return null; // Excel bracket expressions and VBA date literals need separate parsing.
            if (!quoted && character is ' ' or '\t')
            {
                int next = index + 1;
                while (next < comment && line[next] is ' ' or '\t')
                    next++;
                // VBE can insert a space after an argument separator. A space
                // before a continuation marker still matters.
                if (index == 0 || line[index - 1] != ',' || next == comment || line[next] == '_')
                    result.Append(' ');
                index = next - 1;
                continue;
            }
            if (character == '"')
                quoted = !quoted;
            result.Append(character);
        }
        return quoted ? null : result.Append(line.AsSpan(comment)).ToString();
    }

    // Shared by procedure parsing and read-back comparison. Rem starts after labels, Then, Else, or a colon.
    internal static int CommentStart(ReadOnlySpan<char> line)
    {
        bool quoted = false;
        bool statementStart = true;
        for (int index = 0; index < line.Length; index++)
        {
            char character = line[index];
            if (character == '"')
            {
                if (quoted && index + 1 < line.Length && line[index + 1] == '"') { index++; continue; }
                quoted = !quoted;
                statementStart = false;
                continue;
            }
            if (quoted) continue;
            if (TrySkipBracket(line, ref index))
            {
                statementStart = false;
                continue;
            }
            if (character == '\'') return index;
            if (char.IsLetter(character))
            {
                int end = index + 1;
                while (end < line.Length && (char.IsLetterOrDigit(line[end]) || line[end] == '_')) end++;
                var token = line[index..end];
                if (statementStart && token.Equals("Rem", StringComparison.OrdinalIgnoreCase)
                    && (end == line.Length || char.IsWhiteSpace(line[end]))) return index;
                statementStart = token.Equals("Then", StringComparison.OrdinalIgnoreCase) || token.Equals("Else", StringComparison.OrdinalIgnoreCase);
                index = end - 1;
                continue;
            }
            if (statementStart && char.IsDigit(character))
            {
                while (index + 1 < line.Length && char.IsDigit(line[index + 1])) index++;
                continue;
            }
            if (!char.IsWhiteSpace(character)) statementStart = character == ':';
        }
        return line.Length;
    }

    // Bracketed Excel expressions can contain quoted sheet names, nested
    // references and strings. Their punctuation is not VBA syntax.
    internal static bool TrySkipBracket(ReadOnlySpan<char> line, ref int index)
    {
        if (line[index] != '[')
            return false;

        int depth = 1;
        char quote = default;
        for (int i = index + 1; i < line.Length; i++)
        {
            char c = line[i];
            if (quote != default)
            {
                if (c == quote) quote = default;
            }
            else if (c is '\'' or '"') quote = c;
            else if (c == '[') depth++;
            else if (c == ']' && --depth == 0)
            {
                index = i;
                return true;
            }
        }
        return false;
    }

    // A continued comment owns whole physical lines, even when they resemble declarations.
    internal struct CommentScanner
    {
        internal bool Continued { get; private set; }

        internal int Advance(ReadOnlySpan<char> line)
        {
            int start = Continued ? 0 : CommentStart(line);
            Continued = start < line.Length && HasContinuationMarker(line);
            return start;
        }

        internal string Code(string line) => line[..Advance(line)];
    }

    internal static bool HasContinuationMarker(ReadOnlySpan<char> line)
    {
        var trimmed = line.TrimEnd();
        return trimmed.Length >= 2 && trimmed[^1] == '_' && char.IsWhiteSpace(trimmed[^2]);
    }

    private static string CanonicalLine(string line, int comment, string? supplied = null, bool ignoreCase = true)
    {
        // Only discard a space inserted by VBE before an argument. Never remove
        // supplied whitespace or normalize date literals and continuation markers.
        bool checkCommas = supplied is not null && !line.AsSpan(0, comment).Contains('#');
        var result = new StringBuilder(line.Length);
        bool quoted = false;
        for (int index = 0; index < comment; index++)
        {
            char character = line[index];
            int start = index;
            if (!quoted && TrySkipBracket(line, ref index))
            {
                result.Append(line, start, index - start + 1);
                continue;
            }
            if (checkCommas && !quoted && character == ' ' && index > 0 && line[index - 1] == ',' &&
                index + 1 < comment && line[index + 1] != '_' && !char.IsWhiteSpace(line[index + 1]) &&
                result.Length < supplied!.Length && !char.IsWhiteSpace(supplied[result.Length]))
                continue;

            result.Append(quoted || !ignoreCase ? character : char.ToUpperInvariant(character));
            if (character == '"') quoted = !quoted;
        }
        if (comment < line.Length)
        {
            if (!ignoreCase || line[comment] == '\'') result.Append(line.AsSpan(comment));
            else result.Append("REM").Append(line.AsSpan(comment + 3));
        }
        return result.ToString();
    }

    internal static string NormalizeLines(string source) =>
        source.Replace("\r\r\n", "\n", StringComparison.Ordinal)
            .Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');
}
