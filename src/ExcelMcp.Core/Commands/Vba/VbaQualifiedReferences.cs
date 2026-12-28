using Sbroenne.ExcelMcp.Core.Models;

namespace Sbroenne.ExcelMcp.Core.Commands;

/// <summary>Lexical candidates only. VBA name resolution and dynamic dispatch require separate review.</summary>
internal sealed class VbaQualifiedReferences
{
    private readonly string _component;
    private readonly string? _member;
    private readonly StringComparison _comparison;

    private VbaQualifiedReferences(string[] parts, bool matchCase)
    {
        _component = parts[0];
        _member = parts.Length == 2 ? parts[1] : null;
        _comparison = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
    }

    internal static VbaQualifiedReferences? Parse(string text, bool matchCase)
    {
        string[] parts = text.Split('.', 3);
        return parts.Length <= 2 && parts.All(p => p.Length > 0 && char.IsLetter(p[0]) && p.All(IsNameCharacter))
            ? new VbaQualifiedReferences(parts, matchCase) : null;
    }

    internal void Collect(string source, string moduleName, int firstLine, int count,
        ref VbaModuleSource.CommentScanner comments, VbaSearchResult result, int maxMatches)
    {
        string[] lines = VbaModuleSource.NormalizeLines(source).Split('\n');
        if (lines.Length < count)
            throw new InvalidOperationException("VBA returned fewer lines than requested during reference search.");

        for (int offset = 0; offset < count; offset++)
        {
            ReadOnlySpan<char> line = lines[offset];
            line = line[..comments.Advance(line)];
            bool quoted = false;
            for (int i = 0; i < line.Length; i++)
            {
                if (line[i] == '"') { quoted = !quoted; continue; }
                if (quoted) continue;
                if (line[i] == '[')
                {
                    if (!VbaModuleSource.TrySkipBracket(line, ref i)) break;
                    continue;
                }
                if (!IsNameCharacter(line[i])) continue;
                int start = i;
                while (i + 1 < line.Length && IsNameCharacter(line[i + 1])) i++;
                if (!line[start..(i + 1)].Equals(_component, _comparison)) continue;
                var prefix = line[..start].TrimEnd();
                if (!prefix.IsEmpty && prefix[^1] is '.' or '!') continue;
                var tail = line[(i + 1)..].TrimStart();
                if (tail.IsEmpty || tail[0] != '.') continue;
                var member = tail[1..].TrimStart();
                if (member.IsEmpty || !char.IsLetter(member[0])) continue;
                int length = 1;
                while (length < member.Length && IsNameCharacter(member[length])) length++;
                if (_member is not null && !member[..length].Equals(_member, _comparison)) continue;

                if (result.Matches.Count >= maxMatches)
                {
                    result.HasMore = true;
                    return;
                }
                result.Matches.Add(new VbaSearchMatch
                {
                    ModuleName = moduleName,
                    Line = firstLine + offset,
                    Column = start + 1
                });
            }
        }
    }

    private static bool IsNameCharacter(char c) => char.IsLetterOrDigit(c) || c == '_';
}
