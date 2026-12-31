using Sbroenne.ExcelMcp.Core.Commands;
using Sbroenne.ExcelMcp.Core.Models;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Layer", "Core")]
[Trait("Category", "Unit")]
[Trait("Feature", "VBA")]
[Trait("Speed", "Fast")]
[Trait("RequiresExcel", "false")]
public sealed class VbaModuleSourceTests
{
    [Fact]
    public void Normalize_RemovesExportMetadataAfterBrokenNewlines_AndPreservesCode()
    {
        const string source = "Attribute VB_Name = \"Module1\"\r\r\nOption Explicit\r\r\nPublic Sub Test()\r\r\n  Debug.Print \"Attribute VB_Name = literal\"\r\r\nEnd Sub\r\r\n";
        Assert.Equal("Option Explicit\r\nPublic Sub Test()\r\n  Debug.Print \"Attribute VB_Name = literal\"\r\nEnd Sub", VbaModuleSource.Normalize(source));
    }

    [Theory]
    [InlineData("VERSION 1.0 CLASS\nBEGIN\nEND")]
    [InlineData("Option Explicit\0")]
    [InlineData("Attribute InvalidWhatever = 1\nSub A()\nEnd Sub")]
    [InlineData("Sub A()\nAttribute VB_Name = \"Oops\"\nEnd Sub")]
    public void Normalize_RejectsUnsupportedExportOrEmbeddedMetadataBeforeMutation(string source) =>
        Assert.Throws<ArgumentException>(() => VbaModuleSource.Normalize(source));

    [Fact]
    public void Normalize_DoesNotChangeContinuationOrComment()
    {
        const string code = "' Attribute VB_Name = comment\nPublic Function F( _\n x As String) As String\nF = x\nEnd Function";
        Assert.Equal(code.Replace("\n", "\r\n", StringComparison.Ordinal), VbaModuleSource.Normalize(code));
        Assert.Equal(VbaModuleSource.ComputeHash(code), VbaModuleSource.ComputeHash(code.Replace("\n", "\r\n", StringComparison.Ordinal)));
    }

    [Fact]
    public void Replace_StaleFingerprint_DoesNotDelete()
    {
        var writes = 0;
        Assert.Throws<OperationFailureException>(() => VbaModuleSource.Replace("M", new string('0', 64), "new", () => "old", () => writes++, _ => writes++));
        Assert.Equal(0, writes);
    }

    [Fact]
    public void Replace_PreparationRunsOnlyForChangedSourceWithMatchingFingerprint()
    {
        const string current = "Option Explicit\nSub F()\nEnd Sub";
        const string changed = "Option Private Module\r\nSub F()\r\nEnd Sub";
        var state = current;
        var hash = VbaModuleSource.ComputeHash(current);
        var calls = new List<string>();
        void Prepare(string before, string after)
        {
            Assert.Equal(current, before);
            Assert.Equal(changed, after);
            calls.Add("prepare");
        }
        void Delete() { calls.Add("delete"); state = ""; }
        void Insert(string source) { calls.Add("insert"); state = source; }

        Assert.Throws<OperationFailureException>(() => VbaModuleSource.Replace("M", new string('0', 64), changed,
            () => state, Delete, Insert, Prepare));
        Assert.Equal(current, VbaModuleSource.Replace("M", hash, current.Replace("\n", "\r\n", StringComparison.Ordinal),
            () => state, Delete, Insert, Prepare));
        Assert.Empty(calls);

        Assert.Equal(changed, VbaModuleSource.Replace("M", hash, changed, () => state, Delete, Insert, Prepare));
        Assert.Equal(["prepare", "delete", "insert"], calls);
    }

    [Fact]
    public void Replace_EditorTrimmedSourceAlreadyMatches_LeavesModuleUntouched()
    {
        const string current = "Option Explicit\r\nPublic Sub ShortcutTarget()\r\n    Debug.Print \"literal \"\r\nEnd Sub";
        const string supplied = "Option Explicit  \nPublic Sub ShortcutTarget()\n    Debug.Print \"literal \" \nEnd Sub  ";
        var hash = VbaModuleSource.ComputeHash(current);
        var calls = new List<string>();

        var result = VbaModuleSource.Replace("M", hash, supplied, () => current,
            () => calls.Add("delete"), _ => calls.Add("insert"), (_, _) => calls.Add("prepare"));

        Assert.Equal(current, result);
        Assert.Empty(calls);
    }

    [Theory]
    [InlineData("Debug.Print \"literal \"", "Debug.Print \"literal\"")]
    [InlineData("Debug.Print 1 'comment ", "Debug.Print 1 'comment")]
    [InlineData("Debug.Print 1 + _ ", "Debug.Print 1 + _")]
    [InlineData("Debug.Print 1\t", "Debug.Print 1")]
    [InlineData("Debug.Print 1", "Debug.Print 1 ")]
    [InlineData("Debug.Print Example ", "Debug.Print EXAMPLE")]
    public void Replace_OnlyVerifiedTrimmingQualifiesForNoOp(string supplied, string current)
    {
        var changed = false;
        var state = current;

        var result = VbaModuleSource.Replace("M", VbaModuleSource.ComputeHash(current), supplied,
            () => state, () => changed = true, source => state = source, (_, _) => { });

        Assert.True(changed);
        Assert.Equal(supplied, result);
    }

    [Fact]
    public void Replace_CancelledAfterPreparationDoesNotReportOrAttemptAMutation()
    {
        using var cancellation = new CancellationTokenSource();
        int writes = 0;
        Assert.Throws<OperationCanceledException>(() => VbaModuleSource.Replace(
            "M", null, "new", () => "old", () => writes++, _ => writes++,
            (_, _) => cancellation.Cancel(), cancellation.Token));
        Assert.Equal(0, writes);
    }

    [Fact]
    public void Replace_PreparationFailureDoesNotReachMutation()
    {
        int writes = 0;
        var primary = new InvalidOperationException("preflight failed");

        var failure = Assert.Throws<InvalidOperationException>(() => VbaModuleSource.Replace(
            "M", null, "new", () => "old", () => writes++, _ => writes++, (_, _) => throw primary));

        Assert.Same(primary, failure);
        Assert.Equal(0, writes);
    }

    [Fact]
    public void Replace_InsertFailure_ReportsReadBackAndNeverRollsBack()
    {
        var current = "old";
        var inserts = 0;
        var failure = Assert.Throws<VbaSourceEditException>(() => VbaModuleSource.Replace("M", VbaModuleSource.ComputeHash(current), "new", () => current,
            () => current = "", _ => { inserts++; throw new InvalidOperationException("synthetic insert failure"); }));
        Assert.Equal(1, inserts);
        Assert.Equal("", current);
        Assert.Equal("inserting", failure.State.Phase);
        Assert.Equal(VbaModuleSource.ComputeHash(""), failure.State.SourceHash);
        Assert.Equal(0, failure.State.LineCount);
        Assert.Equal("synthetic insert failure", failure.InnerException!.Message);
        Assert.Null(failure.State.FirstDifferentLine);
        Assert.Null(failure.State.MismatchKind);
    }

    [Fact]
    public void Replace_ChangedReadBackFailsAndPreservesObservedState()
    {
        var current = "old";
        var failure = Assert.Throws<VbaSourceEditException>(() => VbaModuleSource.Replace("M", VbaModuleSource.ComputeHash(current), "new", () => current,
            () => current = "", _ => current = "unexpected"));
        Assert.Equal("verifying", failure.State.Phase);
        Assert.Equal(VbaModuleSource.ComputeHash("unexpected"), failure.State.SourceHash);
        Assert.Equal("unexpected", current);
        Assert.Equal(1, failure.State.FirstDifferentLine);
        Assert.Equal("sourceChanged", failure.State.MismatchKind);
    }

    [Theory]
    [InlineData("x = Array(\"a\",\"b\")", "X = Array(\"a\", \"b\")")]
    [InlineData("Cells(1,field)", "Cells(1, Field)")]
    [InlineData("x = F(1,2,G(3,4)) 'a,b", "x = F(1, 2, G(3, 4)) 'a,b")]
    public void ReadBack_AcceptsEditorArgumentSpacing(string supplied, string stored) =>
        Assert.Null(VbaModuleSource.FindReadBackMismatch(supplied, stored));

    [Theory]
    [InlineData("Cells(1,field)", "Cells(1, other)", "sourceChanged")]
    [InlineData("Cells(1, field)", "Cells(1,field)", "codeSpacing")]
    [InlineData("Cells(1,field)", "Cells(1,  field)", "codeSpacing")]
    [InlineData("Cells(1,field)", "Cells(1,\tfield)", "codeSpacing")]
    [InlineData("Rem x,y", "Rem x, y", "sourceChanged")]
    [InlineData("x = [a,b]", "x = [a, b]", "sourceChanged")]
    [InlineData("x = #Jan 1,2024#", "x = #Jan 1, 2024#", "sourceChanged")]
    [InlineData("x  = 1", "X = 1", "codeSpacing")]
    [InlineData("x\t  = 1", "X = 1", "codeSpacing")]
    [InlineData("x = Array(\"a\", \t\"b\")", "X = Array(\"a\",\"b\")", "codeSpacing")]
    [InlineData("x = Array(\"a,b\")", "X = Array(\"a, b\")", "sourceChanged")]
    [InlineData("x = Array(\"a\",_) \n", "X = Array(\"a\", _) \n", "sourceChanged")]
    [InlineData("x = Array(\"a\",\"b\") 'a,b", "X = Array(\"a\", \"b\") 'a, b", "sourceChanged")]
    [InlineData("Debug.Print  \"Keep # and [ here  exactly\"  'two  spaces", "Debug.Print \"Keep # and [ here  exactly\" 'two  spaces", "codeSpacing")]
    [InlineData("Debug.Print \"two  spaces\"", "Debug.Print \"two spaces\"", "sourceChanged")]
    [InlineData("Debug.Print \"He said \"\"two  spaces\"\"\"", "Debug.Print \"He said \"\"two spaces\"\"\"", "sourceChanged")]
    [InlineData("x = 1 'two  spaces", "x = 1 'two spaces", "sourceChanged")]
    [InlineData("If ready Then Rem two  spaces", "If ready Then Rem two spaces", "sourceChanged")]
    [InlineData("Debug.Print [two  spaces]", "Debug.Print [two spaces]", "sourceChanged")]
    [InlineData("x = #1  Jan 2020#", "x = #1 Jan 2020#", "sourceChanged")]
    [InlineData("Debug.Print x", "Debug.Printx", "sourceChanged")]
    [InlineData("x  = 1\ny = 2", "x = 1\ny = 3", "sourceChanged")]
    public void Replace_MismatchReportsLineAndClassificationWithoutReturningSource(string expected, string observed, string kind)
    {
        string current = "old";
        string stored = $"Sub F()\n{observed}\nEnd Sub";
        var failure = Assert.Throws<VbaSourceEditException>(() => VbaModuleSource.Replace("M", VbaModuleSource.ComputeHash(current),
            $"Sub F()\n{expected}\nEnd Sub", () => current, () => current = "", _ => current = stored));
        Assert.Equal("verifying", failure.State.Phase);
        Assert.Equal(2, failure.State.FirstDifferentLine);
        Assert.Equal(kind, failure.State.MismatchKind);
        Assert.Equal(VbaModuleSource.ComputeHash(stored), failure.State.SourceHash);
        Assert.Equal(stored, current);
        Assert.DoesNotContain(observed, failure.ToString(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("public sub F()\n  Debug.Print \"Literal\" ' Comment\nend sub", true)]
    [InlineData("Public Sub F()\n  Debug.Print \"literal\" ' Comment\nEnd Sub", false)]
    [InlineData("Public Sub F()\n  Debug.Print \"Literal\" ' comment\nEnd Sub", false)]
    [InlineData("Public Sub F()\n  Debug.Print \"Literal\" ' Comment\nEnd Sub", true)]
    public void Replace_AcceptsEditorRecasingButPreservesLiteralsAndComments(string stored, bool accepted)
    {
        const string source = "Public Sub F()\n  Debug.Print \"Literal\" ' Comment\nEnd Sub";
        var current = "old";
        if (accepted)
            Assert.Equal(stored, VbaModuleSource.Replace("M", null, source, () => current, () => current = "", _ => current = stored));
        else
            Assert.Throws<VbaSourceEditException>(() => VbaModuleSource.Replace("M", null, source, () => current, () => current = "", _ => current = stored));
    }

    [Theory]
    [InlineData("  x = 1 ", "  X = 1")]
    [InlineData("  x = 1   ", "  X = 1 ")]
    [InlineData("  x = \"A\"\" \" ", "  X = \"A\"\" \"")]
    public void Replace_AcceptsOnlyEditorRemovedCodeLineEndSpaces(string supplied, string observed)
    {
        string source = $"Sub F()\n{supplied}\nEnd Sub";
        string stored = $"Sub F()\n{observed}\nEnd Sub";
        var current = "old";
        string? inserted = null;
        var result = VbaModuleSource.Replace("M", null, source, () => current, () => current = "",
            code => { inserted = code; current = stored; });

        Assert.Equal(VbaModuleSource.Normalize(source), inserted);
        Assert.Equal(stored, result);
        Assert.NotEqual(VbaModuleSource.ComputeHash(source), VbaModuleSource.ComputeHash(result));
    }

    [Theory]
    [InlineData("x = 1", "x = 1 ")]
    [InlineData("x = 1\t", "x = 1")]
    [InlineData("x = 1 'Exact ", "x = 1 'Exact")]
    [InlineData("If flag Then Rem Exact ", "If flag Then Rem Exact")]
    [InlineData("Debug.Print \"Unclosed ", "Debug.Print \"Unclosed")]
    [InlineData("Debug.Print \"Exact \" ", "Debug.Print \"Exact\"")]
    [InlineData("Debug.Print 1 + _ ", "Debug.Print 1 + _")]
    [InlineData("Debug.Print 1 + _\t ", "Debug.Print 1 + _\t")]
    [InlineData("Debug.Print [A1] ", "Debug.Print [A1]")]
    [InlineData("Debug.Print #1 Jan 2020# ", "Debug.Print #1 Jan 2020#")]
    [InlineData("  ", "")]
    public void Import_DoesNotAcceptUnverifiedLineEndOrLiteralChanges(string supplied, string observed)
    {
        var failure = Assert.Throws<VbaSourceEditException>(() => VbaModuleSource.Import(
            "M", $"Sub F()\n{supplied}\nEnd Sub", [], () => { }, _ => { }, _ => { },
            () => "M", () => $"Sub F()\n{observed}\nEnd Sub"));

        Assert.Equal(2, failure.State.FirstDifferentLine);
    }

    [Fact]
    public void Import_ReportsFirstSubstantiveDifferenceAfterEditorTrimmedCodeLine()
    {
        const string source = "Sub F()\nx = 1 \ny = 2\nEnd Sub";
        const string observed = "Sub F()\nX = 1\nY = 3\nEnd Sub";
        var failure = Assert.Throws<VbaSourceEditException>(() => VbaModuleSource.Import(
            "M", source, [], () => { }, _ => { }, _ => { }, () => "M", () => observed));

        Assert.Equal(3, failure.State.FirstDifferentLine);
        Assert.Equal("sourceChanged", failure.State.MismatchKind);
    }

    [Fact]
    public void Import_AcceptsEditorRemovedCodeLineEndSpace()
    {
        const string source = "Sub F()\nx = 1 \nEnd Sub";
        const string observed = "Sub F()\nX = 1\nEnd Sub";
        string? inserted = null;

        VbaModuleSource.Import("M", source, [], () => { }, _ => { }, code => inserted = code,
            () => "M", () => observed);

        Assert.Equal(VbaModuleSource.Normalize(source), inserted);
    }

    [Fact]
    public void Replace_PrimaryAndReadBackErrorsRemainAvailable()
    {
        var reads = 0;
        var failure = Assert.Throws<VbaSourceEditException>(() => VbaModuleSource.Replace("M", VbaModuleSource.ComputeHash("old"), "new",
            () => ++reads == 1 ? "old" : throw new InvalidOperationException("readback failure"),
            () => throw new InvalidOperationException("delete failure"), _ => { }));
        Assert.Equal("delete failure", failure.InnerException!.Message);
        Assert.Equal("readback failure", failure.State.ReadBackError);
        Assert.Null(failure.State.SourceHash);
    }

    [Theory]
    [InlineData("10 Rem Keep Exact", "10 Rem keep exact")]
    [InlineData("If ready Then Rem Keep Exact", "If ready Then Rem keep exact")]
    [InlineData("If ready Then x = 1 Else Rem Keep Exact", "If ready Then x = 1 Else Rem keep exact")]
    public void Replace_PreservesNumberedAndConditionalRemComments(string source, string changed)
    {
        var current = "old";
        Assert.Throws<VbaSourceEditException>(() => VbaModuleSource.Replace("M", null, source,
            () => current, () => current = "", _ => current = changed));
    }

    [Theory]
    [InlineData("' note _", "PrivateNote", "privateNote")]
    [InlineData("Debug.Print 1 ' note _", "PrivateNote ", "PrivateNote")]
    [InlineData("10 Rem note _", "Private  Note", "Private Note")]
    [InlineData("If ready Then Rem note _", "PrivateNote", "privateNote")]
    public void Import_ContinuedCommentReadBackMustMatchExactly(string comment, string supplied, string observed)
    {
        string prefix = $"Sub F()\n{comment}\ncontinued _\n";
        string stored = prefix + observed + "\nEnd Sub";
        var failure = Assert.Throws<VbaSourceEditException>(() => VbaModuleSource.Import(
            "M", prefix + supplied + "\nEnd Sub", [], () => { }, _ => { }, _ => { }, () => "M", () => stored));

        Assert.Equal("verifying", failure.State.Phase);
        Assert.Equal(4, failure.State.FirstDifferentLine);
        Assert.Equal("sourceChanged", failure.State.MismatchKind);
        Assert.Equal(VbaModuleSource.ComputeHash(stored), failure.State.SourceHash);
    }

    [Fact]
    public void Replace_ContinuedCommentWhitespaceIsAnEdit()
    {
        const string current = "Sub F()\n' note _\nKeep\nEnd Sub";
        const string supplied = "Sub F()\n' note _\nKeep \nEnd Sub";
        string state = current;

        var result = VbaModuleSource.Replace("M", VbaModuleSource.ComputeHash(current), supplied,
            () => state, () => state = "", source => state = source, (_, _) => { });

        Assert.Equal(VbaModuleSource.Normalize(supplied), result);
        Assert.Equal(result, state);
    }

    [Fact]
    public void Import_ContinuedCommentEndsBeforeTheNextCodeStatement()
    {
        const string supplied = "Sub F()\n' note _\nKeep Exact\nx = 1 + _\n    value\nEnd Sub";
        const string stored = "Sub F()\n' note _\nKeep Exact\nX = 1 + _\n    Value\nEnd Sub";
        string? inserted = null;

        VbaModuleSource.Import("M", supplied, [], () => { }, _ => { }, source => inserted = source,
            () => "M", () => stored);

        Assert.Equal(VbaModuleSource.Normalize(supplied), inserted);
    }

    [Fact]
    public void ContinuedComment_BracketedSheetApostrophesDoNotStartAComment()
    {
        const string expression = "x = ['Data 1'!A1]";
        const string code = expression + " + _\n    secondValue";
        const string comment = expression + " ' note _\n    secondValue";

        Assert.Null(VbaModuleSource.FindReadBackMismatch(code, expression + " + _\n    SecondValue"));
        Assert.Equal((2, "sourceChanged"),
            VbaModuleSource.FindReadBackMismatch(comment, expression + " ' note _\n    SecondValue"));
    }

    [Fact]
    public void BracketedReference_SheetNameQuoteKeepsFollowingLiteralCaseSensitive()
    {
        const string prefix = "Debug.Print ['A\"B'!A1], ";

        Assert.Equal((1, "sourceChanged"),
            VbaModuleSource.FindReadBackMismatch(prefix + "\"Alpha\"", prefix + "\"alpha\""));
    }

    [Fact]
    public void BracketedReference_SheetNameQuoteAllowsFollowingIdentifierRecasing()
    {
        const string prefix = "Debug.Print ['A\"B'!A1], ";

        Assert.Null(VbaModuleSource.FindReadBackMismatch(prefix + "myValue", prefix + "MyValue"));
    }

    [Theory]
    [InlineData("Attribute VB_Name = \"Ignored\"")]
    [InlineData("VERSION 1.0 CLASS")]
    [InlineData("BEGIN")]
    public void Normalize_ContinuedCommentRetainsMetadataLikeText(string text)
    {
        string source = $"Sub F()\n' sample _\ncontinued _\n{text}\nEnd Sub";

        Assert.Equal(source.ReplaceLineEndings("\r\n"), VbaModuleSource.Normalize(source));
        Assert.Equal("F", VbaProcedureSource.ParseSingleProcedure(source).Name);
        Assert.Throws<ArgumentException>(() => VbaModuleSource.Normalize($"Sub F()\n' sample\n{text}\nEnd Sub"));
    }

    [Fact]
    public void Normalize_ContinuedCommentStillChecksPhysicalLineLimits()
    {
        const string prefix = "Sub F()\n' sample _\n";
        Assert.Throws<ArgumentException>(() => VbaModuleSource.Normalize(prefix + "bad\0text\nEnd Sub"));
        Assert.Throws<ArgumentException>(() => VbaModuleSource.Normalize(prefix + new string('x', 1024) + "\nEnd Sub"));
    }

    [Fact]
    public void Import_CaseInsensitiveConflict_DoesNotCreateOrRename()
    {
        int writes = 0;
        var failure = Assert.Throws<OperationFailureException>(() => VbaModuleSource.Import("tools", "new", ["Tools"],
            () => writes++, _ => writes++, _ => writes++, () => "Tools", () => "old"));
        Assert.Equal(OperationFailureCategory.Conflict, failure.ErrorCategory);
        Assert.Equal(0, writes);
    }

    [Fact]
    public void Import_RenameFailure_ReportsCreatedActualNameAndEmptySource()
    {
        int creates = 0;
        int inserts = 0;
        var failure = Assert.Throws<VbaSourceEditException>(() => VbaModuleSource.Import("Target", "new", [],
            () => creates++, _ => throw new InvalidOperationException("rename failure"), _ => inserts++,
            () => "Module1", () => string.Empty));
        Assert.Equal(1, creates);
        Assert.Equal(0, inserts);
        Assert.Equal("rename failure", failure.InnerException!.Message);
        Assert.Equal("Module1", failure.State.ModuleName);
        Assert.Equal("naming", failure.State.Phase);
        Assert.Equal(VbaModuleSource.ComputeHash(""), failure.State.SourceHash);
        Assert.Equal(0, failure.State.LineCount);
        Assert.Null(failure.State.ReadBackError);
    }

    [Fact]
    public void Import_PartialInsertionFailure_ReportsActualRemainingSourceWithoutBody()
    {
        string name = "Module1";
        string source = "";
        var failure = Assert.Throws<VbaSourceEditException>(() => VbaModuleSource.Import("Target", "new", [],
            () => { }, value => name = value,
            _ => { source = "partial private source"; throw new InvalidOperationException("insert failure"); },
            () => name, () => source));
        Assert.Equal("Target", failure.State.ModuleName);
        Assert.Equal("inserting", failure.State.Phase);
        Assert.Equal(VbaModuleSource.ComputeHash(source), failure.State.SourceHash);
        Assert.Equal(1, failure.State.LineCount);
        Assert.DoesNotContain(source, failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Import_ExtraLineReportsFirstMissingLineOfTheExpectedSource()
    {
        const string expected = "Option Explicit";
        const string observed = "Option Explicit\nPrivate Const TestValue = 1";
        var failure = Assert.Throws<VbaSourceEditException>(() => VbaModuleSource.Import("M", expected, [],
            () => { }, _ => { }, _ => { }, () => "M", () => observed));
        Assert.Equal("verifying", failure.State.Phase);
        Assert.Equal(2, failure.State.FirstDifferentLine);
        Assert.Equal("sourceChanged", failure.State.MismatchKind);
        Assert.Equal(VbaModuleSource.ComputeHash(observed), failure.State.SourceHash);
        Assert.DoesNotContain("TestValue", failure.ToString(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("", "\nPrivate Const TestValue = 1")]
    [InlineData("Option Explicit", "")]
    public void Import_MismatchBetweenEmptyAndNonemptySourceStartsAtFirstLine(string expected, string observed)
    {
        var failure = Assert.Throws<VbaSourceEditException>(() => VbaModuleSource.Import("M", expected, [],
            () => { }, _ => { }, _ => { }, () => "M", () => observed));
        Assert.Equal(1, failure.State.FirstDifferentLine);
        Assert.Equal("sourceChanged", failure.State.MismatchKind);
    }

    [Fact]
    public void Import_CreationFailure_PreservesPrimaryAndBothReadBackFailures()
    {
        var failure = Assert.Throws<VbaSourceEditException>(() => VbaModuleSource.Import("Target", "new", [],
            () => throw new InvalidOperationException("create failure"), _ => { }, _ => { },
            () => throw new InvalidOperationException("name unavailable"),
            () => throw new InvalidOperationException("source unavailable")));
        Assert.Equal("create failure", failure.InnerException!.Message);
        Assert.Equal("creating", failure.State.Phase);
        Assert.Equal("", failure.State.ModuleName);
        Assert.Null(failure.State.SourceHash);
        Assert.Null(failure.State.LineCount);
        Assert.Contains("name unavailable", failure.State.ReadBackError);
        Assert.Contains("source unavailable", failure.State.ReadBackError);
    }
}
