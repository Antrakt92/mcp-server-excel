using Xunit;

namespace Sbroenne.ExcelMcp.Service.Tests;

public sealed partial class PageLayoutPersistenceTests
{
    [Fact]
    public Task Outturn_RecalculatesOnlyRequestedRangesThenReopensForAudit() =>
        WithReportAsync(async report =>
        {
            const string sheetName = "Tanks";
            await report.Run("sheet.create", new { sheetName });
            await report.Run("calculationmode.set-settings", new { mode = "automatic" });
            await report.Run("range.set-values", new
            {
                sheetName,
                rangeAddress = "A1:C3",
                values = new double[][] { [100, 100, 0.8], [40, 60, 0.9], [10, 40, 0] }
            });
            await report.Run("range.set-formulas", new
            {
                sheetName,
                rangeAddress = "D1:F2",
                formulas = new string[][]
                {
                    ["=A1+B1-A2-B2", "=D1*C1", "=E1*3/5"],
                    ["=A2+B2-A3-B3", "=D2*C2", "=E1-F1"]
                }
            });
            await report.Run("range.set-formulas", new
            {
                sheetName,
                rangeAddress = "F3:F5",
                formulas = new string[][] { ["=E2"], ["=SUM(F1:F3)"], ["=SUM(D1:D2)"] }
            });
            await report.Run("range.set-formulas", new
            {
                sheetName,
                rangeAddress = "H1",
                formulas = new string[][] { ["=A2*2"] }
            });

            const string summary = "Receivers";
            await report.Run("sheet.create", new { sheetName = summary });
            await report.Run("range.set-formulas", new
            {
                sheetName = summary,
                rangeAddress = "A1:A2",
                formulas = new string[][] { ["=Tanks!F1"], ["=Tanks!F2+Tanks!F3"] }
            });

            async Task Check(string sheet, string rangeAddress, params double[] expected)
            {
                var values = (await report.Run("range.get-values", new { sheetName = sheet, rangeAddress })).GetProperty("values");
                Assert.Equal(expected.Length, values.GetArrayLength());
                for (int i = 0; i < expected.Length; i++)
                    Assert.Equal(expected[i], values[i][0].GetDouble(), 8);
            }

            await Check(sheetName, "F1:F5", 48, 32, 45, 125, 150);
            await Check(summary, "A1:A2", 48, 77);
            await report.Run("calculationmode.set-settings", new { mode = "manual" });
            await report.Run("range.set-values", new
            {
                sheetName,
                rangeAddress = "A2",
                values = new double[][] { [50] },
                overwritePolicy = "allow"
            });
            await report.Run("calculationmode.calculate", new { scope = "range", sheetName, rangeAddress = "D1:F5" });
            await Check(sheetName, "F1:F5", 43.2, 28.8, 54, 126, 150);
            await report.Run("calculationmode.calculate", new { scope = "range", sheetName = summary, rangeAddress = "A1:A2" });
            await Check(summary, "A1:A2", 43.2, 82.8);
            await Check(sheetName, "H1", 80);
            await report.Run("calculationmode.set-settings", new { mode = "automatic" });
            await Check(sheetName, "H1", 100);
            await report.SaveAndOpenAuditAsync();
            await Check(sheetName, "F1:F5", 43.2, 28.8, 54, 126, 150);
            await Check(summary, "A1:A2", 43.2, 82.8);
        });
}
