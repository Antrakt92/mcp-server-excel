using System.Text;
using System.Text.Json;
using Sbroenne.ExcelMcp.Core.Utilities;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

/// <summary>
/// Unit tests for ParameterTransforms.ResolveValuesOrFile and ResolveFormulasOrFile.
/// These are pure utility methods (file I/O + parsing) — no COM interop required.
/// </summary>
[Trait("Layer", "Core")]
[Trait("Category", "Unit")]
[Trait("Feature", "ParameterTransforms")]
[Trait("Speed", "Fast")]
[Trait("RequiresExcel", "false")]
public sealed class ParameterTransformsFileTests : IDisposable
{
    private readonly string _tempDir;

    public ParameterTransformsFileTests()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), $"ExcelMcp_PT_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_tempDir);
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempDir))
        {
            Directory.Delete(_tempDir, recursive: true);
        }
    }

    private string CreateTempFile(string name, string content)
    {
        var path = Path.Combine(_tempDir, name);
        File.WriteAllText(path, content);
        return path;
    }

    [Theory]
    [InlineData("utf8")]
    [InlineData("utf8-bom")]
    [InlineData("utf16le")]
    [InlineData("utf16be")]
    [InlineData("utf32le")]
    [InlineData("utf32be")]
    public void TextFiles_PreserveUnicodeAndLiteralReplacementCharacter(string format)
    {
        Encoding encoding = format switch
        {
            "utf8" => new UTF8Encoding(false),
            "utf8-bom" => Encoding.UTF8,
            "utf16le" => Encoding.Unicode,
            "utf16be" => Encoding.BigEndianUnicode,
            "utf32le" => Encoding.UTF32,
            "utf32be" => new UTF32Encoding(true, true),
            _ => throw new ArgumentOutOfRangeException(nameof(format))
        };
        const string text = "Café \uFFFD \U0001F680";
        var csv = Path.Combine(_tempDir, "data.csv");
        var json = Path.Combine(_tempDir, "data.json");
        File.WriteAllText(csv, text + ",007\r\n", encoding);
        File.WriteAllText(json, $"[[\"{text}\"]]", encoding);

        var rows = ParameterTransforms.ResolveValuesOrFile(null, csv, "rows", literalText: true);
        Assert.Equal(new object?[] { text, "007" }, Assert.Single(rows));
        var values = ParameterTransforms.ResolveValuesOrFile(null, json);
        Assert.Equal(text, Assert.IsType<JsonElement>(Assert.Single(Assert.Single(values))).GetString());
        Assert.Equal(text, Assert.Single(Assert.Single(ParameterTransforms.ResolveFormulasOrFile(null, json, "formats"))));
        Assert.Equal(text, Assert.Single(Assert.Single(ParameterTransforms.ResolveFormulaCellsOrFile(null, json))));
        Assert.Equal(text + ",007\r\n", ParameterTransforms.ResolveFileOrValue(null, csv, "mCode"));
    }

    [Theory]
    [InlineData("values", "data.csv", false)]
    [InlineData("rows", "rows.csv", true)]
    [InlineData("values", "data.json", false)]
    [InlineData("formats", "formats.json", true)]
    [InlineData("formulas", "formulas.json", false)]
    [InlineData("vbaCode", "module.bas", true)]
    public void TextFiles_RejectInvalidBytesInsideOtherwiseValidText(string parameter, string fileName, bool withBom)
    {
        var path = Path.Combine(_tempDir, fileName);
        string text = fileName.EndsWith(".json", StringComparison.Ordinal) ? "[[\"Café\"]]" : "Café,007\r\n";
        byte[] bytes = Encoding.Latin1.GetBytes(text);
        if (withBom)
            bytes = [.. Encoding.UTF8.GetPreamble(), .. bytes];
        File.WriteAllBytes(path, bytes);

        var error = Assert.Throws<ArgumentException>(() =>
        {
            switch (parameter)
            {
                case "values":
                case "rows": ParameterTransforms.ResolveValuesOrFile(null, path, parameter, literalText: true); break;
                case "formats": ParameterTransforms.ResolveFormulasOrFile(null, path, parameter); break;
                case "formulas": ParameterTransforms.ResolveFormulaCellsOrFile(null, path); break;
                case "vbaCode": ParameterTransforms.ResolveFileOrValue(null, path, parameter); break;
                default: throw new ArgumentOutOfRangeException(nameof(parameter));
            }
        });

        Assert.Equal(parameter + "File", error.ParamName);
        Assert.Contains("UTF-8", error.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("Caf", error.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("FFFE410000D8")] // UTF-16 LE, unpaired high surrogate
    [InlineData("FEFF0041D800")] // UTF-16 BE, unpaired high surrogate
    [InlineData("FFFE00004100000000001100")] // UTF-32 LE, above U+10FFFF
    [InlineData("0000FEFF0000004100110000")] // UTF-32 BE, above U+10FFFF
    [InlineData("FFFE410042")] // Truncated UTF-16
    public void TextFiles_RejectMalformedBomMarkedUnicode(string hex)
    {
        var path = Path.Combine(_tempDir, "invalid.csv");
        File.WriteAllBytes(path, Convert.FromHexString(hex));
        var error = Assert.Throws<ArgumentException>(() => ParameterTransforms.ResolveValuesOrFile(null, path));
        Assert.Equal("valuesFile", error.ParamName);
        Assert.Contains("encoding", error.Message, StringComparison.OrdinalIgnoreCase);
    }

    // === ResolveValuesOrFile: Inline values and file selection ===

    [Fact]
    public void ResolveValuesOrFile_InlineValues_ReturnsInlineDirectly()
    {
        var inline = new List<List<object?>> { new() { 1, 2 }, new() { 3, 4 } };
        var result = ParameterTransforms.ResolveValuesOrFile(inline, null);

        Assert.Same(inline, result);
    }

    [Fact]
    public void ResolveValuesOrFile_InlineAndFile_RejectsBeforeReadingFile()
    {
        var inline = new List<List<object?>> { new() { "A" } };
        var missingPath = Path.Combine(_tempDir, "missing.json");

        var error = Assert.Throws<ArgumentException>(
            () => ParameterTransforms.ResolveValuesOrFile(inline, missingPath, "rows"));

        Assert.Equal("rows", error.ParamName);
        Assert.Contains("rowsFile, not both", error.Message);
    }

    [Fact]
    public void ResolveValuesOrFile_MissingTableInputDoesNotRecommendRangeCommand()
    {
        var error = Assert.Throws<ArgumentException>(() => ParameterTransforms.ResolveValuesOrFile(null, null, "rows"));
        Assert.Equal("rows", error.ParamName);
        Assert.Contains("rowsFile", error.Message);
        Assert.DoesNotContain("set-values", error.Message);
    }

    // === ResolveValuesOrFile: Neither provided ===

    [Fact]
    public void ResolveValuesOrFile_NeitherProvided_ThrowsArgumentException()
    {
        var ex = Assert.Throws<ArgumentException>(
            () => ParameterTransforms.ResolveValuesOrFile(null, null));

        Assert.Contains("values", ex.Message);
        Assert.Contains("valuesFile", ex.Message);
    }

    [Fact]
    public void ResolveValuesOrFile_EmptyListAndNoFile_ThrowsArgumentException()
    {
        var empty = new List<List<object?>>();
        var ex = Assert.Throws<ArgumentException>(
            () => ParameterTransforms.ResolveValuesOrFile(empty, null));

        Assert.Contains("values", ex.Message);
    }

    // === ResolveValuesOrFile: File not found ===

    [Fact]
    public void ResolveValuesOrFile_FileNotFound_ThrowsFileNotFoundException()
    {
        var missingPath = Path.Combine(_tempDir, "does_not_exist.json");

        var ex = Assert.Throws<FileNotFoundException>(
            () => ParameterTransforms.ResolveValuesOrFile(null, missingPath));

        Assert.Contains(missingPath, ex.Message);
    }

    // === ResolveValuesOrFile: JSON file ===

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ResolveValuesOrFile_JsonFile_Parses2DArray(bool useEmptyInline)
    {
        var path = CreateTempFile("data.json", "[[1,2,3],[4,5,6]]");

        var result = ParameterTransforms.ResolveValuesOrFile(useEmptyInline ? [] : null, path);

        Assert.Equal(2, result.Count);
        Assert.Equal(3, result[0].Count);
        Assert.Equal(3, result[1].Count);
    }

    [Fact]
    public void ResolveValuesOrFile_JsonFile_PreservesStringValues()
    {
        var path = CreateTempFile("strings.json", "[[\"Hello\",\"World\"],[\"Foo\",\"Bar\"]]");

        var result = ParameterTransforms.ResolveValuesOrFile(null, path);

        Assert.Equal(2, result.Count);
        Assert.Equal("Hello", result[0][0]?.ToString());
        Assert.Equal("Bar", result[1][1]?.ToString());
    }

    [Fact]
    public void ResolveValuesOrFile_JsonFile_PreservesNulls()
    {
        var path = CreateTempFile("nulls.json", "[[1,null,3],[null,5,null]]");

        var result = ParameterTransforms.ResolveValuesOrFile(null, path);

        Assert.Equal(2, result.Count);
        Assert.Null(result[0][1]);
        Assert.Null(result[1][0]);
        Assert.Null(result[1][2]);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ResolveValuesOrFile_NullRow_ReportsPosition(bool fromFile)
    {
        var path = fromFile ? CreateTempFile("null-row.json", "[[1],null]") : null;
        List<List<object?>>? inline = fromFile ? null : [[1], null!];

        var error = Assert.Throws<ArgumentException>(
            () => ParameterTransforms.ResolveValuesOrFile(inline, path, "rows"));

        Assert.Equal("rows", error.ParamName);
        Assert.Contains("rows[1] must be an array", error.Message);
    }

    [Fact]
    public void ResolveValuesOrFile_JsonFile_MixedTypes()
    {
        var path = CreateTempFile("mixed.json", "[[\"Name\",\"Age\"],[\"Alice\",30],[\"Bob\",25]]");

        var result = ParameterTransforms.ResolveValuesOrFile(null, path);

        Assert.Equal(3, result.Count);
        Assert.Equal("Name", result[0][0]?.ToString());
        Assert.Equal("Age", result[0][1]?.ToString());
    }

    [Fact]
    public void ResolveValuesOrFile_InvalidJson_ThrowsArgumentException()
    {
        var path = CreateTempFile("bad.json", "{ this is not valid }");

        var ex = Assert.Throws<ArgumentException>(
            () => ParameterTransforms.ResolveValuesOrFile(null, path));

        Assert.Contains("Invalid JSON", ex.Message);
        Assert.Contains("bad.json", ex.Message);
    }

    // === ResolveValuesOrFile: CSV file ===

    [Fact]
    public void ResolveValuesOrFile_CsvFile_ParsesRowsAndColumns()
    {
        var csv = "Alice,30,Engineering\nBob,25,Marketing\nCharlie,35,Sales";
        var path = CreateTempFile("data.csv", csv);

        var result = ParameterTransforms.ResolveValuesOrFile(null, path);

        Assert.Equal(3, result.Count);
        Assert.Equal(3, result[0].Count);
        Assert.Equal("Alice", result[0][0]);
        Assert.Equal("30", result[0][1]);
        Assert.Equal("Engineering", result[0][2]);
        Assert.Equal("Bob", result[1][0]);
    }

    [Fact]
    public void ResolveValuesOrFile_CsvFile_HandlesQuotedValues()
    {
        var csv = "\"Alice\",\"30\"\n\"Bob\",\"25\"";
        var path = CreateTempFile("quoted.csv", csv);

        var result = ParameterTransforms.ResolveValuesOrFile(null, path);

        Assert.Equal(2, result.Count);
        Assert.Equal("Alice", result[0][0]);
        Assert.Equal("30", result[0][1]);
    }

    [Fact]
    public void ResolveValuesOrFile_CsvFile_PreservesQuotedCommasQuotesAndNewlines()
    {
        var path = CreateTempFile("quoted-fields.csv",
            "Name,Notes,Amount\r\n\"Doe, Jane\", \" Said \"\"hello\"\"\r\n\r\nnext line \" ,\r\nSmith,plain,2");

        var result = ParameterTransforms.ResolveValuesOrFile(null, path);

        Assert.Equal(3, result.Count);
        Assert.Equal(new object?[] { "Doe, Jane", " Said \"hello\"\r\n\r\nnext line ", null }, result[1]);
        Assert.Equal(new object?[] { "Smith", "plain", "2" }, result[2]);
    }

    [Fact]
    public void ResolveValuesOrFile_LiteralCsvPreservesUnquotedWhitespace()
    {
        var path = CreateTempFile("literal.csv", " 007 ,   ,\tx\t, \" a,b \" ,,\r\n");

        var literal = ParameterTransforms.ResolveValuesOrFile(null, path, literalText: true);
        var standard = ParameterTransforms.ResolveValuesOrFile(null, path);

        Assert.Equal(new object?[] { " 007 ", "   ", "\tx\t", " a,b ", null, null }, Assert.Single(literal));
        Assert.Equal(new object?[] { "007", null, "x", " a,b ", null, null }, Assert.Single(standard));
    }

    [Fact]
    public void ResolveValuesOrFile_LiteralCsvPreservesWhitespaceOnlyFile()
    {
        var path = CreateTempFile("spaces.csv", " \t ");

        var rows = ParameterTransforms.ResolveValuesOrFile(null, path, "rows", literalText: true);

        Assert.Equal(" \t ", Assert.Single(Assert.Single(rows)));
    }

    [Fact]
    public void ResolveValuesOrFile_CsvFile_RejectsUnclosedQuoteWithLineNumber()
    {
        var path = CreateTempFile("unclosed.csv", "Name,Notes\r\nAlice,\"unclosed");

        var error = Assert.Throws<ArgumentException>(
            () => ParameterTransforms.ResolveValuesOrFile(null, path, "rows"));

        Assert.Equal("rows", error.ParamName);
        Assert.Contains("line 2", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ResolveValuesOrFile_CsvFile_SkipsEmptyLines()
    {
        var csv = "A,B\n\nC,D\n\n";
        var path = CreateTempFile("gaps.csv", csv);

        var result = ParameterTransforms.ResolveValuesOrFile(null, path);

        Assert.Equal(2, result.Count);
        Assert.Equal("A", result[0][0]);
        Assert.Equal("C", result[1][0]);
    }

    [Fact]
    public void ResolveValuesOrFile_NonJsonExtension_TreatedAsCsv()
    {
        var csv = "1,2,3\n4,5,6";
        var path = CreateTempFile("data.txt", csv);

        var result = ParameterTransforms.ResolveValuesOrFile(null, path);

        Assert.Equal(2, result.Count);
        Assert.Equal("1", result[0][0]);
    }

    [Fact]
    public void ResolveValuesOrFile_EmptyCsvFile_ThrowsArgumentException()
    {
        var path = CreateTempFile("empty.csv", "   ");

        var ex = Assert.Throws<ArgumentException>(
            () => ParameterTransforms.ResolveValuesOrFile(null, path));

        Assert.Contains("empty or contains no parseable data", ex.Message);
    }

    // === ResolveValuesOrFile: Custom parameterName ===

    [Fact]
    public void ResolveValuesOrFile_CustomParameterName_UsedInErrorMessage()
    {
        var ex = Assert.Throws<ArgumentException>(
            () => ParameterTransforms.ResolveValuesOrFile(null, null, "rows"));

        Assert.Contains("rows", ex.Message);
        Assert.Contains("rowsFile", ex.Message);
    }

    // === ResolveFormulasOrFile: Inline formulas and file selection ===

    [Fact]
    public void ResolveFormulasOrFile_InlineFormulas_ReturnsInlineDirectly()
    {
        var inline = new List<List<string>> { new() { "=A1+B1", "=SUM(A:A)" } };
        var result = ParameterTransforms.ResolveFormulasOrFile(inline, null);

        Assert.Same(inline, result);
    }

    [Fact]
    public void ResolveFormulasOrFile_InlineAndFile_RejectsBeforeReadingFile()
    {
        var missingPath = Path.Combine(_tempDir, "missing.json");

        var error = Assert.Throws<ArgumentException>(
            () => ParameterTransforms.ResolveFormulasOrFile([["0.00"]], missingPath, "formats"));

        Assert.Equal("formats", error.ParamName);
        Assert.Contains("formatsFile, not both", error.Message);
    }

    // === ResolveFormulasOrFile: Neither provided ===

    [Fact]
    public void ResolveFormulasOrFile_NeitherProvided_ThrowsArgumentException()
    {
        var ex = Assert.Throws<ArgumentException>(
            () => ParameterTransforms.ResolveFormulasOrFile(null, null));

        Assert.Contains("formulas", ex.Message);
        Assert.Contains("formulasFile", ex.Message);
    }

    [Fact]
    public void ResolveFormulasOrFile_EmptyListAndNoFile_ThrowsArgumentException()
    {
        var empty = new List<List<string>>();
        var ex = Assert.Throws<ArgumentException>(
            () => ParameterTransforms.ResolveFormulasOrFile(empty, null));

        Assert.Contains("formulas", ex.Message);
    }

    // === ResolveFormulasOrFile: File not found ===

    [Fact]
    public void ResolveFormulasOrFile_FileNotFound_ThrowsFileNotFoundException()
    {
        var missingPath = Path.Combine(_tempDir, "no_such_file.json");

        var ex = Assert.Throws<FileNotFoundException>(
            () => ParameterTransforms.ResolveFormulasOrFile(null, missingPath));

        Assert.Contains(missingPath, ex.Message);
    }

    // === ResolveFormulasOrFile: JSON file ===

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ResolveFormulasOrFile_JsonFile_Parses2DStringArray(bool useEmptyInline)
    {
        var json = "[[\"=A1+B1\",\"=C1*2\"],[\"=SUM(A:A)\",\"=AVERAGE(B:B)\"]]";
        var path = CreateTempFile("formulas.json", json);

        var result = ParameterTransforms.ResolveFormulasOrFile(useEmptyInline ? [] : null, path);

        Assert.Equal(2, result.Count);
        Assert.Equal("=A1+B1", result[0][0]);
        Assert.Equal("=C1*2", result[0][1]);
        Assert.Equal("=SUM(A:A)", result[1][0]);
        Assert.Equal("=AVERAGE(B:B)", result[1][1]);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ResolveFormulasOrFile_NullRow_ReportsPosition(bool fromFile)
    {
        var path = fromFile ? CreateTempFile("null-row.json", "[[\"0.00\"],null]") : null;
        List<List<string>>? inline = fromFile ? null : [["0.00"], null!];

        var error = Assert.Throws<ArgumentException>(
            () => ParameterTransforms.ResolveFormulasOrFile(inline, path, "formats"));

        Assert.Equal("formats", error.ParamName);
        Assert.Contains("formats[1] must be an array", error.Message);
    }

    [Fact]
    public void ResolveFormulasOrFile_InvalidJson_ThrowsArgumentException()
    {
        var path = CreateTempFile("bad_formulas.json", "not json at all");

        var ex = Assert.Throws<ArgumentException>(
            () => ParameterTransforms.ResolveFormulasOrFile(null, path));

        Assert.Contains("Invalid JSON", ex.Message);
    }

    // === ResolveFormulasOrFile: Custom parameterName ===

    [Fact]
    public void ResolveFormulasOrFile_CustomParameterName_UsedInErrorMessage()
    {
        var ex = Assert.Throws<ArgumentException>(
            () => ParameterTransforms.ResolveFormulasOrFile(null, null, "formats"));

        Assert.Contains("formats", ex.Message);
        Assert.Contains("formatsFile", ex.Message);
    }

    // === ResolveFormulaCellsOrFile: formulas mixed with constants ===

    private static readonly string[] s_mixedFormulaCellsExpected =
        ["Label", "5.86", "TRUE", "", "=1+1", "FALSE", "42", "-1500"];

    private const string MixedFormulaCellsJson =
        "[[\"Label\", 5.86, true, null, \"=1+1\", false, 42, -1.5e3]]";

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ResolveFormulaCellsOrFile_JsonFile_AcceptsNumbersBooleansAndNull(bool useEmptyInline)
    {
        var path = CreateTempFile("mixed.json", MixedFormulaCellsJson);

        var result = ParameterTransforms.ResolveFormulaCellsOrFile(useEmptyInline ? [] : null, path);

        Assert.Equal(s_mixedFormulaCellsExpected, Assert.Single(result));
    }

    [Fact]
    public void ResolveFormulaCellsOrFile_InlineAndFile_RejectsBeforeReadingFile()
    {
        var missingPath = Path.Combine(_tempDir, "missing.json");

        var error = Assert.Throws<ArgumentException>(
            () => ParameterTransforms.ResolveFormulaCellsOrFile([["=1+1"]], missingPath));

        Assert.Equal("formulas", error.ParamName);
        Assert.Contains("formulasFile, not both", error.Message);
    }

    [Fact]
    public void ResolveFormulaCellsOrFile_InlineJsonElements_AcceptsNumbersBooleansAndNull()
    {
        var inline = System.Text.Json.JsonSerializer.Deserialize<List<List<object?>>>(MixedFormulaCellsJson)!;
        Assert.IsType<System.Text.Json.JsonElement>(inline[0][1]);

        var result = ParameterTransforms.ResolveFormulaCellsOrFile(inline, null);

        Assert.Equal(s_mixedFormulaCellsExpected, Assert.Single(result));
    }

    [Fact]
    public void ResolveFormulaCellsOrFile_InlineClrValues_AcceptsNumbersBooleansAndNull()
    {
        var inline = new List<List<object?>>
        {
            new() { "Label", 5.86, true, null, "=1+1", false, 42, -1500m }
        };

        var result = ParameterTransforms.ResolveFormulaCellsOrFile(inline, null);

        Assert.Equal(s_mixedFormulaCellsExpected, Assert.Single(result));
    }

    [Fact]
    public void ResolveFormulaCellsOrFile_CommaDecimalCulture_WritesInvariantNumbers()
    {
        var previous = System.Globalization.CultureInfo.CurrentCulture;
        try
        {
            System.Globalization.CultureInfo.CurrentCulture = new System.Globalization.CultureInfo("de-DE");
            var path = CreateTempFile("mixed_de.json", "[[5.86, 1234.5]]");

            var fromFile = ParameterTransforms.ResolveFormulaCellsOrFile(null, path);
            var inline = ParameterTransforms.ResolveFormulaCellsOrFile([[5.86, 1234.5f]], null);

            Assert.Equal(["5.86", "1234.5"], Assert.Single(fromFile));
            Assert.Equal(["5.86", "1234.5"], Assert.Single(inline));
        }
        finally
        {
            System.Globalization.CultureInfo.CurrentCulture = previous;
        }
    }

    [Theory]
    [InlineData("[[\"=1\", [1, 2]]]", "formulas[0][1]")]
    [InlineData("[[\"=1\"], [\"=2\", {\"a\": 1}]]", "formulas[1][1]")]
    [InlineData("[[\"=1\"], null]", "formulas[1]")]
    [InlineData("[[\"=1\", 1e400]]", "formulas[0][1]")]
    [InlineData("[[\"=1\", -1e400]]", "formulas[0][1]")]
    public void ResolveFormulaCellsOrFile_UnsupportedCell_NamesPosition(string json, string position)
    {
        var path = CreateTempFile("unsupported.json", json);

        var ex = Assert.Throws<ArgumentException>(
            () => ParameterTransforms.ResolveFormulaCellsOrFile(null, path));

        Assert.Contains(position, ex.Message, StringComparison.Ordinal);
        Assert.Equal("formulas", ex.ParamName);
    }

    [Fact]
    public void ResolveFormulaCellsOrFile_InlineOutOfRangeJsonNumber_NamesPosition()
    {
        var cell = JsonElement.Parse("1e400");

        var ex = Assert.Throws<ArgumentException>(
            () => ParameterTransforms.ResolveFormulaCellsOrFile([["=1", cell]], null));

        Assert.Contains("formulas[0][1]", ex.Message, StringComparison.Ordinal);
        Assert.Equal("formulas", ex.ParamName);
    }

    [Fact]
    public void ResolveFormulaCellsOrFile_NonFiniteClrNumber_NamesPosition()
    {
        var ex = Assert.Throws<ArgumentException>(
            () => ParameterTransforms.ResolveFormulaCellsOrFile([["=1", double.NaN]], null));

        Assert.Contains("formulas[0][1]", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ResolveFormulaCellsOrFile_NeitherProvided_ThrowsArgumentException()
    {
        var ex = Assert.Throws<ArgumentException>(
            () => ParameterTransforms.ResolveFormulaCellsOrFile(null, null));

        Assert.Contains("formulas", ex.Message);
        Assert.Contains("formulasFile", ex.Message);
    }

    [Fact]
    public void ResolveFormulaCellsOrFile_FileNotFound_ThrowsFileNotFoundException()
    {
        var missingPath = Path.Combine(_tempDir, "no_such_formulas.json");

        var ex = Assert.Throws<FileNotFoundException>(
            () => ParameterTransforms.ResolveFormulaCellsOrFile(null, missingPath));

        Assert.Contains(missingPath, ex.Message);
    }

    [Fact]
    public void ResolveFormulaCellsOrFile_InvalidJson_ThrowsArgumentException()
    {
        var path = CreateTempFile("bad_mixed.json", "not json at all");

        var ex = Assert.Throws<ArgumentException>(
            () => ParameterTransforms.ResolveFormulaCellsOrFile(null, path));

        Assert.Contains("Invalid JSON", ex.Message);
    }

    // === ParseCsvToRows ===

    [Fact]
    public void ParseCsvToRows_NullInput_ReturnsNull()
    {
        var result = ParameterTransforms.ParseCsvToRows(null);
        Assert.Null(result);
    }

    [Fact]
    public void ParseCsvToRows_WhitespaceOnly_ReturnsNull()
    {
        var result = ParameterTransforms.ParseCsvToRows("   ");
        Assert.Null(result);
    }

    [Fact]
    public void ParseCsvToRows_SingleRow_ReturnsOneRow()
    {
        var result = ParameterTransforms.ParseCsvToRows("A,B,C");

        Assert.NotNull(result);
        Assert.Single(result);
        Assert.Equal(3, result[0].Count);
        Assert.Equal("A", result[0][0]);
        Assert.Equal("B", result[0][1]);
        Assert.Equal("C", result[0][2]);
    }

    [Fact]
    public void ParseCsvToRows_MultipleRows_ParsesCorrectly()
    {
        var result = ParameterTransforms.ParseCsvToRows("1,2\n3,4\n5,6");

        Assert.NotNull(result);
        Assert.Equal(3, result.Count);
        Assert.Equal("1", result[0][0]);
        Assert.Equal("6", result[2][1]);
    }

    [Fact]
    public void ParseCsvToRows_EmptyCells_TreatedAsNull()
    {
        var result = ParameterTransforms.ParseCsvToRows("A,,C\n,B,");

        Assert.NotNull(result);
        Assert.Null(result[0][1]);
        Assert.Null(result[1][0]);
        Assert.Null(result[1][2]);
    }
}
