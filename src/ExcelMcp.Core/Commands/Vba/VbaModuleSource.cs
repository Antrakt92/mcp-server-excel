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
        foreach (var line in lines)
        {
            var trimmed = line.TrimStart();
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
        string expectedCanonical = CanonicalReadBack(expected);
        string observedCanonical = CanonicalReadBack(observed);
        if (expectedCanonical.Equals(observedCanonical, StringComparison.Ordinal))
            return null;

        string[] expectedLines = expectedCanonical.Length == 1 ? [] : expectedCanonical[..^1].Split('\n');
        string[] observedLines = observedCanonical.Length == 1 ? [] : observedCanonical[..^1].Split('\n');
        int sharedLines = Math.Min(expectedLines.Length, observedLines.Length);
        int? firstDifferentLine = null;
        bool spacingOnly = expectedLines.Length == observedLines.Length;
        for (int index = 0; index < sharedLines; index++)
        {
            string expectedLine = expectedLines[index];
            string observedLine = observedLines[index];
            if (expectedLine.Equals(observedLine, StringComparison.Ordinal) ||
                (allowTrimmedCodeLineEnds && EditorTrimmedCodeLineEnd(expectedLine, observedLine)))
                continue;

            firstDifferentLine ??= index + 1;
            if (!spacingOnly)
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

    // Avoid rewriting an otherwise unchanged module when Excel would remove the
    // added spaces. Keep every other difference, including casing, editable.
    private static bool MatchesStoredSource(string stored, string supplied)
    {
        stored = NormalizeLines(stored).TrimEnd('\n');
        supplied = NormalizeLines(supplied).TrimEnd('\n');
        if (stored.Equals(supplied, StringComparison.Ordinal))
            return true;
        if (supplied.Length <= stored.Length)
            return false;

        string[] storedLines = stored.Split('\n');
        string[] suppliedLines = supplied.Split('\n');
        if (storedLines.Length != suppliedLines.Length)
            return false;

        for (int index = 0; index < storedLines.Length; index++)
        {
            if (storedLines[index] != suppliedLines[index] &&
                !EditorTrimmedCodeLineEnd(suppliedLines[index], storedLines[index]))
                return false;
        }
        return true;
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

    // VBE recases identifiers. Literal text and comments must still read back exactly.
    private static string CanonicalReadBack(string source)
    {
        var result = new StringBuilder();
        foreach (string line in NormalizeLines(source).TrimEnd('\n').Split('\n'))
        {
            int comment = CommentStart(line);
            bool quoted = false;
            for (int index = 0; index < comment; index++)
            {
                char character = line[index];
                result.Append(quoted ? character : char.ToUpperInvariant(character));
                if (character == '"') quoted = !quoted;
            }
            if (comment < line.Length)
            {
                if (line[comment] == '\'') result.Append(line.AsSpan(comment));
                else result.Append("REM").Append(line.AsSpan(comment + 3));
            }
            result.Append('\n');
        }
        return result.ToString();
    }

    internal static string NormalizeLines(string source) =>
        source.Replace("\r\r\n", "\n", StringComparison.Ordinal)
            .Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');
}
