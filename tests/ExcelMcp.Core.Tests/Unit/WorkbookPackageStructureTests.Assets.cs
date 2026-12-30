using System.Text.Json;
using Sbroenne.ExcelMcp.ComInterop.ServiceClient;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.Utilities;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

public sealed partial class WorkbookPackageStructureTests
{
    [Fact]
    public void CompareStructure_RenumberedPayloadsMatchWithoutRelaxingThePartAllowlist()
    {
        string before = Workbook(macro: true, extraParts:
        [
            ("xl/activeX/activeX1.bin", "control"),
            ("xl/media/image1.png", "picture"),
            ("xl/media/image2.png", "picture")
        ]);
        string after = Workbook(macro: true, extraParts:
        [
            ("xl/activeX/activeX7.bin", "control"),
            ("xl/media/image8.png", "picture"),
            ("xl/media/image9.png", "picture")
        ]);

        var plain = WorkbookPackageComparison.Compare(before, after, null, default);
        Assert.True(plain.Success);
        Assert.DoesNotContain("assetPayloads", ServiceProtocol.Serialize(plain), StringComparison.Ordinal);

        var result = WorkbookPackageComparison.Compare(before, after, null, default, includeStructure: true, changeLimit: 1);
        Assert.True(result.Success);
        Assert.False(result.MatchesAllowlist);
        Assert.Equal(6, result.TotalChanges);
        Assert.Single(result.Changes);
        using var document = JsonDocument.Parse(ServiceProtocol.Serialize(result));
        var assets = document.RootElement.GetProperty("assetPayloads");
        Assert.Equal(new WorkbookPackagePayloadCounts(1, 1, 1, 0, 0),
            assets.GetProperty("activeXBinaries").Deserialize<WorkbookPackagePayloadCounts>(ServiceProtocol.JsonOptions));
        Assert.Equal(new WorkbookPackagePayloadCounts(2, 2, 2, 0, 0),
            assets.GetProperty("media").Deserialize<WorkbookPackagePayloadCounts>(ServiceProtocol.JsonOptions));
    }

    [Fact]
    public void CompareStructure_ConsumesEachPayloadOnceWithinItsOwnCategory()
    {
        string before = Workbook(macro: true, extraParts:
        [
            ("xl/activeX/activeX1.bin", "A"),
            ("xl/activeX/activeX2.bin", "A"),
            ("xl/activeX/activeX1.xml", "<control/>"),
            ("xl/media/image1.png", "B"),
            ("xl/media/nested/other.png", "other")
        ]);
        string after = Workbook(macro: true, extraParts:
        [
            ("xl/activeX/activeX1.bin", "B"),
            ("XL/ACTIVEX/other.BIN", "A"),
            ("xl/media/image1.png", "A"),
            ("xl/media/image2.png", "B"),
            ("xl/media/image3.png", "B")
        ]);

        var result = WorkbookPackageComparison.Compare(before, after, null, default, includeStructure: true);
        Assert.True(result.Success);
        var assets = Assert.IsType<WorkbookPackageAssetPayloads>(result.AssetPayloads);
        Assert.Equal(new WorkbookPackagePayloadCounts(2, 2, 1, 1, 1), assets.ActiveXBinaries);
        Assert.Equal(new WorkbookPackagePayloadCounts(1, 3, 1, 2, 0), assets.Media);
    }
}
