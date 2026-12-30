namespace Sbroenne.ExcelMcp.Core.Models;

/// <summary>
/// Package-wide counts for direct xl/activeX/*.bin and xl/media/* entries, including unreachable parts.
/// Matching bytes do not establish the same sheet placement, relationships or control behavior.
/// </summary>
public sealed record WorkbookPackageAssetPayloads(WorkbookPackagePayloadCounts ActiveXBinaries, WorkbookPackagePayloadCounts Media);

/// <summary>
/// IdenticalCount pairs equal SHA-256 payloads once per occurrence regardless of part name.
/// Unmatched occurrences count as added or removed, including both sides of a replacement.
/// </summary>
public sealed record WorkbookPackagePayloadCounts(int BeforeCount, int AfterCount, int IdenticalCount, int AddedCount, int RemovedCount);
