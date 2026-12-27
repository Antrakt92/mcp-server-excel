using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;

namespace Sbroenne.ExcelMcp.Core.Commands;

internal sealed record VbaProcedureDeclaration(string Name, string Kind);

internal static class VbaProcedureSource
{
    private static readonly Regex ProcedureHeader = new(
        @"^\s*(?:(?:Public|Private|Friend|Global|Static)\s+)*(Sub|Function|Property\s+(?:Get|Let|Set))\s+([\p{L}_][\p{L}\p{Nd}_]*)\b",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    private static readonly Regex ProcedureEnd = new(
        @"^\s*End\s+(Sub|Function|Property)\s*$",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    public static VbaProcedureDeclaration ParseSingleProcedure(string source, bool retainEndLine = false)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(source);

        source = VbaModuleSource.Normalize(source);
        string[] physicalLines = source.Split(["\r\n", "\n", "\r"], StringSplitOptions.None);
        int first = Array.FindIndex(physicalLines, line => !string.IsNullOrWhiteSpace(line));
        int last = Array.FindLastIndex(physicalLines, line => !string.IsNullOrWhiteSpace(line));
        bool continuesPastEnd = last >= 0 && VbaModuleSource.HasContinuationMarker(physicalLines[last]);
        var comments = new VbaModuleSource.CommentScanner();
        for (int i = 0; i < physicalLines.Length; i++)
            physicalLines[i] = comments.Code(physicalLines[i]);

        if (first < 0 || (continuesPastEnd && !retainEndLine) || !ProcedureHeader.IsMatch(physicalLines[first]) ||
            !ProcedureEnd.IsMatch(physicalLines[last]))
        {
            throw new ArgumentException("Replacement code must start with and end at one VBA procedure.", nameof(source));
        }

        var statements = GetLogicalStatements(physicalLines);
        if (statements.Count < 2)
        {
            throw new ArgumentException("Replacement code must contain one complete VBA procedure.", nameof(source));
        }

        Match header = ProcedureHeader.Match(statements[0]);
        if (!header.Success)
        {
            throw new ArgumentException("Replacement code must start with one VBA procedure declaration.", nameof(source));
        }

        string kind = NormalizeKind(header.Groups[1].Value);
        string name = header.Groups[2].Value;

        for (int i = 1; i < statements.Count - 1; i++)
        {
            if (ProcedureHeader.IsMatch(statements[i]) || ProcedureEnd.IsMatch(statements[i]))
            {
                throw new ArgumentException("Replacement code must contain exactly one complete VBA procedure.", nameof(source));
            }
        }

        Match end = ProcedureEnd.Match(statements[^1]);
        if (!end.Success || !EndMatchesKind(end.Groups[1].Value, kind))
        {
            throw new ArgumentException("Replacement code must end with the matching End Sub, End Function, or End Property statement.", nameof(source));
        }

        return new VbaProcedureDeclaration(name, kind);
    }

    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "Procedure mutation owns observed source state. Preserve all failures including cancellation and independent read-back failure without rollback.")]
    internal static string Replace(string moduleName, string source, Action delete, Action<string> insert,
        Func<string> readBody, Func<string> readModule, CancellationToken cancellationToken = default)
    {
        string normalized = VbaModuleSource.Normalize(source);
        ParseSingleProcedure(normalized);
        cancellationToken.ThrowIfCancellationRequested();
        string phase = "deleting";
        (int Line, string Kind)? mismatch = null;
        try
        {
            delete();
            phase = "inserting";
            insert(normalized);
            phase = "verifying";
            cancellationToken.ThrowIfCancellationRequested();
            string stored = readBody();
            mismatch = VbaModuleSource.FindReadBackMismatch(normalized, stored, allowTrimmedCodeLineEnds: true);
            if (mismatch is not null)
                throw new InvalidOperationException("The procedure source read back from Excel differs from the supplied replacement.");
            return stored;
        }
        catch (Exception failure)
        {
            throw VbaModuleSource.DescribeEditFailure(moduleName, phase, failure, readModule, mismatch);
        }
    }

    public static VbaProcedureDeclaration? TryParseProcedureHeader(string sourceLine)
    {
        Match header = ProcedureHeader.Match(RemoveComment(sourceLine));
        return header.Success
            ? new VbaProcedureDeclaration(header.Groups[2].Value, NormalizeKind(header.Groups[1].Value))
            : null;
    }

    public static string ComputeHash(string source)
    {
        ArgumentNullException.ThrowIfNull(source);
        string normalized = source.Replace("\r\n", "\n", StringComparison.Ordinal)
            .Replace('\r', '\n');
        return Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(normalized)));
    }

    public static int GetBodyLineCount(string bodySource, string kind, bool retainEndLine = false)
    {
        string[] lines = bodySource.Split(["\r\n", "\n", "\r"], StringSplitOptions.None);
        var comments = new VbaModuleSource.CommentScanner();
        for (int index = 0; index < lines.Length; index++)
        {
            Match end = ProcedureEnd.Match(comments.Code(lines[index]));
            if (end.Success && EndMatchesKind(end.Groups[1].Value, kind))
            {
                if (comments.Continued && !retainEndLine)
                    throw new ArgumentException("The End statement continues a comment outside the procedure. No source was changed.", nameof(bodySource));
                return index + 1;
            }
        }

        throw new ArgumentException("The existing procedure has no supported matching End statement; no source was changed.", nameof(bodySource));
    }

    internal static (int DeclarationLines, int DeleteCount, string? InsertText)? PlanBodyEdit(
        string currentProcedure, int procedureLineCount, string replacement)
    {
        var current = currentProcedure.Split("\r\n", StringSplitOptions.None).AsSpan(0, procedureLineCount);
        string[] updated = replacement.Split("\r\n", StringSplitOptions.None);
        int declarationLines = 1;
        while (declarationLines < current.Length - 1 &&
            HasLineContinuation(RemoveComment(current[declarationLines - 1]).TrimEnd()))
        {
            declarationLines++;
        }

        if (updated.Length < declarationLines + 1 ||
            !MatchesBoundary(current[..declarationLines], updated.AsSpan(0, declarationLines)) ||
            !MatchesBoundary(current[^1..], updated.AsSpan(updated.Length - 1)))
        {
            return null;
        }

        var oldBody = current[declarationLines..^1];
        var newBody = updated.AsSpan(declarationLines, updated.Length - declarationLines - 1);
        if (oldBody.SequenceEqual(newBody))
            return (declarationLines, 0, null);

        // An empty string is ambiguous to InsertLines, so retain the existing full
        // replacement path when the new body consists of one empty physical line.
        string? text = newBody.IsEmpty ? null : string.Join("\r\n", newBody.ToArray());
        return text == string.Empty ? null : (declarationLines, oldBody.Length, text);

        // Keep the declaration on the same narrowly verified editor changes.
        // The read-back comparison still requires exact strings and comments.
        static bool MatchesBoundary(ReadOnlySpan<string> stored, ReadOnlySpan<string> supplied) =>
            stored.SequenceEqual(supplied) || VbaModuleSource.FindReadBackMismatch(
                string.Join("\r\n", supplied.ToArray()), string.Join("\r\n", stored.ToArray()),
                allowTrimmedCodeLineEnds: true) is null;
    }

    public static string NormalizeKind(string kind)
    {
        string normalized = string.Join(' ', kind.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
        return normalized.Equals("Sub", StringComparison.OrdinalIgnoreCase) ? "Sub" :
            normalized.Equals("Function", StringComparison.OrdinalIgnoreCase) ? "Function" :
            normalized.Equals("Property Get", StringComparison.OrdinalIgnoreCase) ? "Property Get" :
            normalized.Equals("Property Let", StringComparison.OrdinalIgnoreCase) ? "Property Let" :
            normalized.Equals("Property Set", StringComparison.OrdinalIgnoreCase) ? "Property Set" :
            string.Empty;
    }

    private static bool EndMatchesKind(string endKind, string procedureKind)
    {
        if (procedureKind.StartsWith("Property ", StringComparison.Ordinal))
        {
            return endKind.Equals("Property", StringComparison.OrdinalIgnoreCase);
        }

        return endKind.Equals(procedureKind, StringComparison.OrdinalIgnoreCase);
    }

    private static List<string> GetLogicalStatements(string[] source)
    {
        var statements = new List<string>();
        var current = new StringBuilder();

        foreach (string physicalLine in source)
        {
            string code = physicalLine.Trim();
            if (code.Length == 0)
            {
                continue;
            }

            bool continues = HasLineContinuation(code);
            if (continues)
            {
                code = code[..^1].TrimEnd();
            }

            if (current.Length > 0)
            {
                current.Append(' ');
            }

            current.Append(code);
            if (!continues)
            {
                statements.AddRange(SplitStatements(current.ToString()));
                current.Clear();
            }
        }

        if (current.Length > 0)
        {
            throw new ArgumentException("Replacement code ends with an incomplete continued line.", nameof(source));
        }

        return statements;
    }

    private static IEnumerable<string> SplitStatements(string line)
    {
        bool inString = false;
        int start = 0;
        for (int index = 0; index <= line.Length; index++)
        {
            if (index < line.Length && !inString && VbaModuleSource.TrySkipBracket(line, ref index))
                continue;
            if (index < line.Length && line[index] == '"')
            {
                if (inString && index + 1 < line.Length && line[index + 1] == '"')
                {
                    index++;
                }
                else
                {
                    inString = !inString;
                }
            }
            else if (index == line.Length || line[index] == ':' && !inString)
            {
                string statement = line[start..index].Trim();
                if (Regex.IsMatch(statement, @"^Rem(?:\s|$)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant))
                {
                    yield break;
                }
                if (statement.Length > 0)
                {
                    yield return statement;
                }
                start = index + 1;
            }
        }
    }

    private static string RemoveComment(string line) => line[..VbaModuleSource.CommentStart(line)];

    private static bool HasLineContinuation(string line)
    {
        if (!line.EndsWith('_'))
        {
            return false;
        }

        bool inString = false;
        for (int i = 0; i < line.Length - 1; i++)
        {
            if (!inString && VbaModuleSource.TrySkipBracket(line, ref i))
                continue;
            if (line[i] == '"')
            {
                if (inString && i + 1 < line.Length - 1 && line[i + 1] == '"')
                {
                    i++;
                }
                else
                {
                    inString = !inString;
                }
            }
        }

        return !inString && (line.Length == 1 || char.IsWhiteSpace(line[^2]));
    }
}
