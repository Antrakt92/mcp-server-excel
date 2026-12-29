using Sbroenne.ExcelMcp.Core.Models;

namespace Sbroenne.ExcelMcp.Core.Utilities;

public static partial class WorkbookPackageComparison
{
    private static WorkbookPackageAssetPayloads CompareAssetPayloads(
        Dictionary<string, string> before, Dictionary<string, string> after, CancellationToken cancellationToken)
    {
        return new WorkbookPackageAssetPayloads(CompareFolder("xl/activeX/", ".bin"), CompareFolder("xl/media/", ""));

        WorkbookPackagePayloadCounts CompareFolder(string folder, string suffix)
        {
            bool Includes(string name) =>
                name.StartsWith(folder, StringComparison.OrdinalIgnoreCase) &&
                name.EndsWith(suffix, StringComparison.OrdinalIgnoreCase) &&
                name.LastIndexOf('/') == folder.Length - 1;

            var remaining = new Dictionary<string, int>(StringComparer.Ordinal);
            int beforeCount = 0, afterCount = 0, identical = 0;
            foreach (var (name, hash) in before)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!Includes(name))
                    continue;
                beforeCount++;
                remaining[hash] = remaining.GetValueOrDefault(hash) + 1;
            }
            foreach (var (name, hash) in after)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!Includes(name))
                    continue;
                afterCount++;
                if (remaining.TryGetValue(hash, out int copies) && copies > 0)
                {
                    remaining[hash] = copies - 1;
                    identical++;
                }
            }
            return new WorkbookPackagePayloadCounts(beforeCount, afterCount, identical, afterCount - identical, beforeCount - identical);
        }
    }
}
