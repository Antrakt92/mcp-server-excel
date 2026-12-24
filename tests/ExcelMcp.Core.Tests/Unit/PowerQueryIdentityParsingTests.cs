using Sbroenne.ExcelMcp.Core.PowerQuery;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("RequiresExcel", "false")]
public class PowerQueryIdentityParsingTests
{
    [Theory]
    [InlineData("OLEDB;Provider=Microsoft.Mashup.OleDb.1;Location=A", "a")]
    [InlineData("OLEDB;provider=microsoft.mashup.oledb.1;location=\"A;B\"", "a;b")]
    [InlineData("OLEDB;Provider=Microsoft.Mashup.OleDb.1;Location='A''B'", "a'b")]
    [InlineData("OLEDB;Provider=Microsoft.Mashup.OleDb.1;Location=Bob's Query;Extended Properties=\"\"", "bob's query")]
    [InlineData("OLEDB;Provider=Microsoft.Mashup.OleDb.1;Location=A\0", "a")]
    [InlineData("OLEDB;Provider=Microsoft.Mashup.OleDb.1;Location=\"A;Old\";Extended Properties=\"Keep;This\"", "a;old")]
    [InlineData("OLEDB; Location = \"A;\"\"B\"  ; Provider = 'Microsoft.Mashup.OleDb.1'\0 ", "a;\"b")]
    [InlineData("Provider=Microsoft.Mashup.OleDb.1;Location=\" A \"", " A ")]
    [InlineData("Provider=Microsoft.Mashup.OleDb.1;Location=A=B", "a=b")]
    public void MatchesMashupLocation_ExactCaseInsensitiveLocation_ReturnsTrue(
        string connectionString,
        string queryName)
    {
        Assert.True(PowerQueryHelpers.MatchesMashupLocation(connectionString, queryName));
    }

    [Theory]
    [InlineData("OLEDB;Provider=Microsoft.Mashup.OleDb.1;Location=AA", "A")]
    [InlineData("OLEDB;Provider=Other.Provider;Location=A", "A")]
    [InlineData("OLEDB;Provider=Microsoft.Mashup.OleDb.1;Other=A", "A")]
    [InlineData("Provider=Microsoft.Mashup.OleDb.1;Location=\"A;Old\"", "A")]
    [InlineData("Provider=Microsoft.Mashup.OleDb.1;Location=\" A \"", "A")]
    [InlineData("Provider=Microsoft.Mashup.OleDb.1;Extended Properties=\"A;Location=B;C\"", "B")]
    [InlineData("Extended Properties=\"X;Provider=Microsoft.Mashup.OleDb.1\";Location=A", "A")]
    public void MatchesMashupLocation_DifferentIdentity_ReturnsFalse(
        string connectionString,
        string queryName)
    {
        Assert.False(PowerQueryHelpers.MatchesMashupLocation(connectionString, queryName));
    }
}
