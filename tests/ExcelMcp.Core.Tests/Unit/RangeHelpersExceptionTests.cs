using System.Runtime.InteropServices;
using Sbroenne.ExcelMcp.Core.Commands.Range;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.Tests.Helpers;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Layer", "Core")]
[Trait("Category", "Unit")]
[Trait("Feature", "Range")]
[Trait("Speed", "Fast")]
[Trait("RequiresExcel", "false")]
public class RangeHelpersExceptionTests
{
    [Fact]
    public void AbsoluteAddress_RoundTripsEveryExcelColumn()
    {
        Assert.Equal("$A$1", RangeHelpers.AbsoluteAddress(1, 1));
        Assert.Equal("$AA$42", RangeHelpers.AbsoluteAddress(27, 42));
        Assert.Equal("$XFD$1048576", RangeHelpers.AbsoluteAddress(16_384, 1_048_576));
        for (int column = 1; column <= 16_384; column++)
        {
            string address = RangeHelpers.AbsoluteAddress(column, 17);
            Assert.True(RangeHelpers.TryParseCellReference(address, out var actual, out var row), address);
            Assert.Equal(column, actual);
            Assert.Equal(17, row);
        }

        Assert.Throws<ArgumentOutOfRangeException>(() => RangeHelpers.ColumnLetters(0));
        Assert.Throws<ArgumentOutOfRangeException>(() => RangeHelpers.ColumnLetters(16_385));
    }

    [Fact]
    public void ResolveRange_WhenNamedRangeLookupThrowsUnexpectedError_PropagatesError()
    {
        var expected = new InvalidOperationException("Unexpected lookup failure.");

        var actual = Assert.Throws<InvalidOperationException>(() =>
            RangeHelpers.ResolveRange(
                ExcelInterfaceProxy.Create<Excel.Workbook>((_, _) => throw expected),
                string.Empty,
                "TestRange",
                out _));

        Assert.Same(expected, actual);
    }

    [Fact]
    public void ResolveRange_WhenNamedRangeDoesNotExist_ThrowsCategorizedNotFound()
    {
#pragma warning disable CA2201 // Synthetic COM exception exercises pure classification behavior.
        var comError = new COMException("Unknown name", unchecked((int)0x800A03EC));
#pragma warning restore CA2201

        var actual = Assert.Throws<OperationFailureException>(() =>
            RangeHelpers.ResolveRange(
                CreateWorkbook(comError),
                string.Empty,
                "MissingRange",
                out _));

        Assert.Equal(OperationFailureCategory.NotFound, actual.ErrorCategory);
        Assert.Same(comError, actual.InnerException);
    }

    [Theory]
    [InlineData(unchecked((int)0x800706BE))] // RPC call failed
    [InlineData(unchecked((int)0x800AC472))] // Excel is busy
    [InlineData(unchecked((int)0x80004005))] // Unspecified COM failure
    public void ResolveRange_WhenNameLookupFailsUnexpectedly_PreservesOriginalComError(int hresult)
    {
#pragma warning disable CA2201 // Synthetic COM exception exercises pure classification behavior.
        var expected = new COMException("Name lookup failed.", hresult);
#pragma warning restore CA2201

        var actual = Assert.Throws<COMException>(() =>
            RangeHelpers.ResolveRange(
                CreateWorkbook(expected, enumerationFailure: new InvalidOperationException("Unexpected name enumeration.")),
                string.Empty,
                "NamedRange",
                out _));

        Assert.Same(expected, actual);
    }

    [Fact]
    public void ResolveRange_WhenOnlyWorksheetScopedNameMatches_ThrowsCategorizedNotFound()
    {
#pragma warning disable CA2201 // Synthetic COM exception exercises pure classification behavior.
        var comError = new COMException("Unknown name", unchecked((int)0x800A03EC));
#pragma warning restore CA2201

        var actual = Assert.Throws<OperationFailureException>(() =>
            RangeHelpers.ResolveRange(
                CreateWorkbook(comError, resolvedName: "Sheet1!MissingRange"),
                string.Empty,
                "MissingRange",
                out _));

        Assert.Equal(OperationFailureCategory.NotFound, actual.ErrorCategory);
        Assert.Same(comError, actual.InnerException);
    }

    [Fact]
    public void ResolveRange_WhenNamedRangeCannotResolveToRange_PropagatesError()
    {
#pragma warning disable CA2201 // Synthetic COM exception exercises pure classification behavior.
        var expected = new COMException("Name does not refer to a range.", unchecked((int)0x800A03EC));
#pragma warning restore CA2201

        var actual = Assert.Throws<COMException>(() =>
            RangeHelpers.ResolveRange(
                CreateWorkbook(null, resolvedName: "FormulaName", rangeFailure: expected),
                string.Empty,
                "FormulaName",
                out _));

        Assert.Same(expected, actual);
    }

    [Fact]
    public void ResolveRange_WhenNameEnumerationFails_PropagatesError()
    {
#pragma warning disable CA2201 // Synthetic COM exception exercises pure classification behavior.
        var lookupException = new COMException("Unknown name", unchecked((int)0x800A03EC));
        var expected = new COMException("Name enumeration failed.", unchecked((int)0x800A03EC));
#pragma warning restore CA2201

        var actual = Assert.Throws<COMException>(() =>
            RangeHelpers.ResolveRange(
                CreateWorkbook(lookupException, enumerationFailure: expected),
                string.Empty,
                "MissingRange",
                out _));

        Assert.Same(expected, actual);
    }

    private static Excel.Workbook CreateWorkbook(
        Exception? lookupFailure, string? resolvedName = null,
        Exception? rangeFailure = null, Exception? enumerationFailure = null)
    {
        var name = ExcelInterfaceProxy.Create<Excel.Name>((member, _) => member.Name switch
        {
            "get_Name" => resolvedName,
            "get_RefersToRange" => throw rangeFailure!,
            _ => throw new InvalidOperationException($"Unexpected name read: {member.Name}")
        });
        var names = ExcelInterfaceProxy.Create<Excel.Names>((member, args) =>
        {
            if (member.Name == "get_Count")
                return resolvedName is not null || enumerationFailure is not null ? 1 : 0;
            if (member.Name == "Item")
            {
                if (args![0] is string && lookupFailure is not null)
                    throw lookupFailure;
                if (args[0] is int && enumerationFailure is not null)
                    throw enumerationFailure;
                return name;
            }
            throw new InvalidOperationException($"Unexpected names read: {member.Name}");
        });
        return ExcelInterfaceProxy.Create<Excel.Workbook>((member, _) => member.Name == "get_Names"
            ? names : throw new InvalidOperationException($"Unexpected workbook read: {member.Name}"));
    }
}
