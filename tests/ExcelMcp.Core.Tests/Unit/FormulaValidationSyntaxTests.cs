using Sbroenne.ExcelMcp.Core.Commands.Range;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Layer", "Core")]
[Trait("Category", "Unit")]
[Trait("Feature", "Range")]
[Trait("Speed", "Fast")]
[Trait("RequiresExcel", "false")]
public sealed class FormulaValidationSyntaxTests
{
    [Theory]
    [InlineData("=sum(a1:a3)", "=SUM(A1:A3)", true)]
    [InlineData("=if(a1,\"aA\",\"A\")", "=IF(A1,\"aA\",\"A\")", true)]
    [InlineData("=if(a1,\"aA\",\"A\")", "=IF(A1,\"aa\",\"A\")", false)]
    [InlineData("=\"A\"\"a\"", "=\"A\"\"A\"", false)]
    [InlineData("='Data''s'!A1", "='DATA''s'!A1", false)]
    [InlineData("=T[Name]", "=T[NAME]", false)]
    [InlineData("=T[Na']me]", "=T[Na']ME]", false)]
    [InlineData("=T[Name]", "=T[Other]", false)]
    [InlineData("=a3", "=A4", false)]
    [InlineData("=a3", "=@A3", false)]
    [InlineData("=Δ", "=δ", false)]
    public void FormulaEntry_OnlyAllowsAsciiRecasingOutsideLiteralsAndLabels(string input, string stored, bool equivalent) =>
        Assert.Equal(equivalent, RangeCommands.MatchesFormulaEntry(input, stored));

    [Theory]
    [InlineData("=\"(\"")]
    [InlineData("=\"text \"\"(\"\"\"")]
    [InlineData("=ExistingSheet!A1")]
    [InlineData("='O''Brien (Data)'!$A$1")]
    [InlineData("=SUM(Table1[Column (label)])")]
    [InlineData("=SUM(Table1[[#Data],[Missing!B8]:[O''Brien (Data)]])")]
    [InlineData("=GETVM3(1)")]
    [InlineData("=CustomUdf(1)")]
    [InlineData("=IFERROR(#REF!,0)")]
    [InlineData("=IFERROR(#DIV/0!,42)")]
    [InlineData("=IFERROR(#div/0!,ExistingSheet!A1)")]
    [InlineData("=SUM(ExistingSheet!B6:ExistingSheet!B8)")]
    [InlineData("=SUM(ExistingSheet!$B:ExistingSheet!$D)")]
    [InlineData("=SUM(ExistingSheet!$6:ExistingSheet!$8)")]
    [InlineData("=SUM(B6:ExistingSheet!B8)")]
    [InlineData("=SUM($b$6:ExistingSheet!$B$8)")]
    [InlineData("=SUM('O''Brien (Data)'!$B6:ExistingSheet!B$8)")]
    [InlineData("=SUM(ExistingSheet!B6:'O''Brien (Data)'!B8)")]
    [InlineData("=SUM('ExistingSheet:O''Brien (Data)'!A1)")]
    [InlineData("=SUM('O''Brien (Data):ExistingSheet'!A1)")]
    [InlineData("=SUM('O''Brien (Data)':ExistingSheet!A1)")]
    [InlineData("=SUM(ExistingSheet:'O''Brien (Data)'!A1)")]
    [InlineData("='Book.xlsm'!CustomUdf(1)")]
    [InlineData("='Book1'!CustomUdf(1)")]
    public void ValidLiteralOrLocalReference_IsNotRejected(string formula)
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "ExistingSheet", "O'Brien (Data)" };
        Assert.Empty(RangeCommands.ValidateSingleFormula(formula, "A1", 1, 1, names));
    }

    [Theory]
    [InlineData("=IFERROR(#DIV/0!,Missing!B8)", "Missing")]
    [InlineData("=SUM(Missing!B6:ExistingSheet!B8)", "Missing")]
    [InlineData("=SUM(ExistingSheet!B6:Missing!B8)", "Missing")]
    [InlineData("=SUM($B$6:Missing!B8)", "Missing")]
    [InlineData("=SUM(Missing:ExistingSheet!B8)", "Missing")]
    [InlineData("=SUM(ExistingSheet:Missing!B8)", "Missing")]
    [InlineData("=SUM('Missing.xlsx:ExistingSheet'!A1)", "Missing.xlsx")]
    [InlineData("=SUM('ExistingSheet:Missing.xlsm'!A1)", "Missing.xlsm")]
    [InlineData("=SUM('O''Brien (Data)':ExistingSheet!B8)", "O'Brien (Data)")]
    [InlineData("=SUM(ExistingSheet:'O''Brien (Data)'!B8)", "O'Brien (Data)")]
    [InlineData("=SUM(Table1[Ignored!A1],Missing!B8)", "Missing")]
    [InlineData("=SUM('B6:ExistingSheet'!B8)", "B6")]
    [InlineData("=SUM('ExistingSheet:Missing Sheet'!B8)", "Missing Sheet")]
    [InlineData("=SUM(XFE1:ExistingSheet!B8)", "XFE1")]
    [InlineData("=SUM(A1048577:ExistingSheet!B8)", "A1048577")]
    [InlineData("=1/0!B8", "0")]
    public void MissingSheet_ReportsOnlyTheMissingEndpoint(string formula, string missing)
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "ExistingSheet" };
        var error = Assert.Single(RangeCommands.ValidateSingleFormula(formula, "C5", 5, 3, names));
        Assert.Equal("invalid-reference", error.Category);
        Assert.Contains($"'{missing}'", error.Message, StringComparison.Ordinal);
        Assert.Equal(("C5", 5, 3), (error.CellAddress, error.Row, error.Column));
        Assert.Equal(formula, error.Formula);
    }

    [Theory]
    [InlineData("=SUM(FirstSheet:LastSheet!A1)", "FirstSheet", "LastSheet")]
    [InlineData("=SUM('Q1:Q4'!A1)", "Q1", "Q4")]
    [InlineData("=SUM('O''Brien:O''Donnell'!A1)", "O'Brien", "O'Donnell")]
    [InlineData("=SUM('O''Brien':'O''Donnell'!A1)", "O'Brien", "O'Donnell")]
    public void MissingThreeDimensionalSheets_ReportBothNamesInOrder(string formula, string first, string last)
    {
        var errors = RangeCommands.ValidateSingleFormula(formula, "C5", 5, 3, new HashSet<string>());
        Assert.All(errors, error => Assert.Equal("invalid-reference", error.Category));
        Assert.Collection(errors,
            error => Assert.Contains($"'{first}'", error.Message, StringComparison.Ordinal),
            error => Assert.Contains($"'{last}'", error.Message, StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("$A$1", 1, 1)]
    [InlineData("$aa$12", 12, 27)]
    [InlineData("XFD1048576", 1048576, 16384)]
    public void TargetAddress_AcceptsAbsoluteAndCaseInsensitiveCells(string address, int row, int column) =>
        Assert.Equal((row, column), RangeCommands.ParseCellAddress(address));

    [Theory]
    [InlineData("=SUM(A1", "syntax-error")]
    [InlineData("=)(", "syntax-error")]
    [InlineData("=\"unterminated", "syntax-error")]
    [InlineData("=Missing!$A$1", "invalid-reference")]
    [InlineData("='Missing (Data)'!A1", "invalid-reference")]
    [InlineData("=missing!a1", "invalid-reference")]
    public void DefiniteLexicalOrMissingLocalReference_ReturnsAnError(string formula, string category)
    {
        var errors = RangeCommands.ValidateSingleFormula(formula, "A1", 1, 1, new HashSet<string>());
        Assert.Contains(errors, error => error.Category == category);
    }

    [Theory]
    [InlineData("='C:\\data\\[Book.xlsx]Missing'!A1")]
    [InlineData("=[Book.xlsx]Missing!A1")]
    [InlineData("='C:\\Data\\Book.xlsx'!RemoteName")]
    [InlineData("='Book.xlsx'!RemoteName")]
    [InlineData("=\"Missing!A1(\"")]
    public void ExternalOrLiteralReference_IsNotReportedAsMissingLocalSheet(string formula) =>
        Assert.Empty(RangeCommands.ValidateSingleFormula(formula, "A1", 1, 1, new HashSet<string>()));

    [Theory]
    [InlineData("XFE1")]
    [InlineData("A1048577")]
    [InlineData("A0")]
    [InlineData("A1\n")]
    [InlineData("not-an-address")]
    public void InvalidTarget_IsRejectedBeforeValidation(string address) =>
        Assert.Throws<ArgumentException>(() => RangeCommands.ParseCellAddress(address));
}
