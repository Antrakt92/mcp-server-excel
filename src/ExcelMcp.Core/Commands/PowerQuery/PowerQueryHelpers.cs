using System.Globalization;
using System.Runtime.InteropServices;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.Core.Models;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.PowerQuery;

/// <summary>
/// Helper methods for Power Query operations
/// </summary>
public static class PowerQueryHelpers
{
    private const string MashupProvider = "Microsoft.Mashup.OleDb.1";

    /// <summary>
    /// Determines if a Power Query connection is orphaned (no corresponding query exists).
    /// Ownership comes from the exact mashup Location property, not the display name.
    /// This commonly occurs after query deletions, renames, or copy/paste operations in Excel.
    /// 
    /// A mashup connection is orphaned when Location is absent or no exact
    /// case-insensitive query name matches that Location.
    /// </summary>
    /// <param name="workbook">Excel workbook COM object</param>
    /// <param name="connection">Connection COM object</param>
    /// <returns>True if connection is a Power Query connection with no corresponding query</returns>
    public static bool IsOrphanedPowerQueryConnection(
        Excel.Workbook workbook,
        Excel.WorkbookConnection connection)
    {
        if (!TryGetMashupIdentity(connection, out var identity))
        {
            return false;
        }

        return string.IsNullOrWhiteSpace(identity.Location) || !QueryExists(workbook, identity.Location);
    }

    internal static bool HasActivePowerQuery(Excel.Workbook workbook, Excel.WorkbookConnection connection) =>
        TryGetMashupLocationForInspection(connection, out var queryName) && QueryExists(workbook, queryName);

    private static bool QueryExists(Excel.Workbook workbook, string queryName)
    {
        Excel.WorkbookQuery? query = null;
        try
        {
            query = FindQueryByExactName(workbook, queryName);
            return query != null;
        }
        finally
        {
            ComUtilities.Release(ref query);
        }
    }

    /// <summary>
    /// Determines if a connection is a Power Query connection
    /// </summary>
    /// <param name="connection">Connection COM object</param>
    /// <returns>True if connection is a Power Query connection</returns>
    public static bool IsPowerQueryConnection(Excel.WorkbookConnection connection)
    {
        return TryGetMashupIdentity(connection, out _);
    }

    /// <summary>
    /// Determines whether a connection string belongs to the exact mashup query location.
    /// </summary>
    public static bool MatchesMashupLocation(string? connectionString, string queryName)
    {
        return TryParseMashupIdentity(connectionString, out var identity) &&
            string.Equals(identity.Location, queryName, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Reads the exact mashup query location from a workbook connection.
    /// </summary>
    public static bool TryGetMashupLocation(
        Excel.WorkbookConnection connection,
        out string location) =>
        TryParseMashupLocation(ReadOleDbSource(connection, allowMissingMember: true), out location);

    /// <summary>Inspection must not turn a COM failure into a "not loaded" result.</summary>
    internal static bool TryGetMashupLocationForInspection(
        Excel.WorkbookConnection connection,
        out string location) =>
        TryParseMashupLocation(ReadOleDbSource(connection, allowMissingMember: false), out location);

    private static bool TryParseMashupLocation(string? source, out string location)
    {
        if (TryParseMashupIdentity(source, out var identity) &&
            !string.IsNullOrWhiteSpace(identity.Location))
        {
            location = identity.Location;
            return true;
        }

        location = string.Empty;
        return false;
    }

    /// <summary>
    /// Removes QueryTables owned by the exact workbook connection.
    /// </summary>
    public static void RemoveQueryTables(
        Excel.Workbook workbook,
        Excel.WorkbookConnection expectedConnection)
    {
        Excel.Sheets? worksheets = null;
        var expectedConnectionName = expectedConnection.Name;
        try
        {
            worksheets = workbook.Worksheets;
            for (int ws = 1; ws <= worksheets.Count; ws++)
            {
                Excel.Worksheet? worksheet = null;
                Excel.QueryTables? queryTables = null;
                try
                {
                    worksheet = (Excel.Worksheet)worksheets.Item[ws];
                    queryTables = worksheet.QueryTables;
                    for (int qt = queryTables.Count; qt >= 1; qt--)
                    {
                        Excel.QueryTable? queryTable = null;
                        Excel.WorkbookConnection? queryTableConnection = null;
                        try
                        {
                            queryTable = queryTables.Item(qt);
                            if (queryTable.QueryType is not (Excel.XlQueryType.xlOLEDBQuery or Excel.XlQueryType.xlODBCQuery))
                                continue;
                            queryTableConnection = queryTable.WorkbookConnection;
                            if (string.Equals(
                                queryTableConnection.Name,
                                expectedConnectionName,
                                StringComparison.OrdinalIgnoreCase))
                            {
                                RequireSameConnection(expectedConnection, queryTableConnection);
                                queryTable.Delete();
                            }
                        }
                        finally
                        {
                            ComUtilities.Release(ref queryTableConnection);
                            ComUtilities.Release(ref queryTable);
                        }
                    }
                }
                finally
                {
                    ComUtilities.Release(ref queryTables);
                    ComUtilities.Release(ref worksheet);
                }
            }
        }
        finally
        {
            ComUtilities.Release(ref worksheets);
        }
    }

    /// <summary>
    /// Removes workbook connections whose mashup Location exactly matches the query.
    /// </summary>
    public static void RemoveConnectionsByMashupLocation(
        Excel.Workbook workbook,
        string queryName)
    {
        if (string.IsNullOrWhiteSpace(queryName))
            return;

        Excel.Connections? connections = null;
        var connectionNames = new List<string>();
        try
        {
            connections = workbook.Connections;
            for (int i = 1; i <= connections.Count; i++)
            {
                Excel.WorkbookConnection? connection = null;
                try
                {
                    connection = connections.Item(i);
                    if (MatchesMashupLocation(ReadOleDbSource(connection, allowMissingMember: true), queryName))
                    {
                        connectionNames.Add(connection.Name);
                    }
                }
                finally
                {
                    ComUtilities.Release(ref connection);
                }
            }

            foreach (var connectionName in connectionNames)
            {
                Excel.WorkbookConnection? connection = null;
                try
                {
                    connection = FindConnectionByExactName(workbook, connectionName);
                    if (connection is null)
                        continue;

                    // A display name can be reused between enumeration and removal.
                    if (!MatchesMashupLocation(ReadOleDbSource(connection, allowMissingMember: false), queryName))
                    {
                        throw new OperationFailureException(OperationFailureCategory.Conflict,
                            "The connection no longer matches the original Power Query. " +
                            "It was not deleted. Earlier tables or connections may already have been removed.");
                    }

                    connection.Delete();
                }
                finally
                {
                    ComUtilities.Release(ref connection);
                }
            }
        }
        finally
        {
            ComUtilities.Release(ref connections);
        }
    }

    internal static void RequireSameConnection(
        Excel.WorkbookConnection expected, Excel.WorkbookConnection current)
    {
        if (!ReferenceEquals(expected, current))
            throw new OperationFailureException(OperationFailureCategory.Conflict,
                "The named connection changed while removing its query tables. " +
                "Check the remaining tables and connections before retrying.");
    }

    internal static Excel.WorkbookConnection? FindConnectionByExactName(
        Excel.Workbook workbook,
        string connectionName)
    {
        Excel.Connections? connections = null;
        try
        {
            connections = workbook.Connections;
            for (int i = 1; i <= connections.Count; i++)
            {
                Excel.WorkbookConnection? connection = null;
                try
                {
                    connection = connections.Item(i);
                    if (string.Equals(
                        connection.Name,
                        connectionName,
                        StringComparison.OrdinalIgnoreCase))
                    {
                        var result = connection;
                        connection = null;
                        return result;
                    }
                }
                finally
                {
                    ComUtilities.Release(ref connection);
                }
            }

            return null;
        }
        finally
        {
            ComUtilities.Release(ref connections);
        }
    }

    internal static Excel.WorkbookQuery? FindQueryByExactName(
        Excel.Workbook workbook,
        string queryName)
    {
        Excel.Queries? queries = null;
        try
        {
            queries = workbook.Queries;
            for (int i = 1; i <= queries.Count; i++)
            {
                Excel.WorkbookQuery? query = null;
                try
                {
                    query = queries.Item(i);
                    if (string.Equals(
                        query.Name,
                        queryName,
                        StringComparison.OrdinalIgnoreCase))
                    {
                        var result = query;
                        query = null;
                        return result;
                    }
                }
                finally
                {
                    ComUtilities.Release(ref query);
                }
            }

            return null;
        }
        finally
        {
            ComUtilities.Release(ref queries);
        }
    }

    private static bool TryGetMashupIdentity(
        Excel.WorkbookConnection connection,
        out MashupIdentity identity) =>
        TryParseMashupIdentity(ReadOleDbSource(connection, allowMissingMember: true), out identity);

    internal static string? ReadNonMashupOleDbSource(Excel.WorkbookConnection connection)
    {
        var source = ReadOleDbSource(connection, allowMissingMember: false);
        if (TryParseMashupIdentity(source, out _))
            throw new InvalidOperationException(
                $"Connection '{connection.Name}' is a Power Query connection. Use 'powerquery load-to' instead.");
        return source;
    }

    private static string? ReadOleDbSource(Excel.WorkbookConnection connection, bool allowMissingMember)
    {
        if (connection.Type != Excel.XlConnectionType.xlConnectionTypeOLEDB)
            return null;

        Excel.OLEDBConnection? oleDbConnection = null;
        try
        {
            oleDbConnection = connection.OLEDBConnection
                ?? throw new InvalidOperationException("Excel did not return the OLE DB connection.");
            var source = Convert.ToString((object)oleDbConnection.Connection, CultureInfo.InvariantCulture);
            if (!allowMissingMember && string.IsNullOrWhiteSpace(source))
                throw new InvalidOperationException("Excel did not report the OLE DB source.");
            return source;
        }
        catch (COMException ex) when (allowMissingMember && ComErrors.IsMemberUnavailable(ex))
        {
            return null;
        }
        finally
        {
            ComUtilities.Release(ref oleDbConnection);
        }
    }

    private static bool TryParseMashupIdentity(
        string? connectionString,
        out MashupIdentity identity)
    {
        if (string.IsNullOrWhiteSpace(connectionString))
        {
            identity = default;
            return false;
        }

        string? provider = null;
        string? location = null;
        var segmentStart = 0;
        var quote = '\0';
        var seenEquals = false;
        var valueStarted = false;

        for (int index = 0; index <= connectionString.Length; index++)
        {
            var atEnd = index == connectionString.Length;
            var current = atEnd ? ';' : connectionString[index];

            if (!atEnd && quote != '\0')
            {
                if (current == quote)
                {
                    if (index + 1 < connectionString.Length &&
                        connectionString[index + 1] == quote)
                    {
                        index++;
                    }
                    else
                    {
                        quote = '\0';
                    }
                }

                continue;
            }

            if (!atEnd && current == '=' && !seenEquals)
            {
                seenEquals = true;
                continue;
            }

            if (!atEnd && seenEquals && !valueStarted)
            {
                if (char.IsWhiteSpace(current))
                {
                    continue;
                }

                valueStarted = true;
                if (current is '"' or '\'')
                {
                    quote = current;
                    continue;
                }
            }

            if (current != ';')
            {
                continue;
            }

            // Only Provider and Location determine ownership. Other properties can contain
            // quoted semicolons and must still participate in the segment scan.
            var segment = connectionString.AsSpan(segmentStart, index - segmentStart);
            int separator = segment.IndexOf('=');
            if (separator > 0)
            {
                var key = segment[..separator].Trim();
                if (key.Equals("Provider", StringComparison.OrdinalIgnoreCase))
                    provider = DecodePropertyValue(segment[(separator + 1)..]);
                else if (key.Equals("Location", StringComparison.OrdinalIgnoreCase))
                    location = DecodePropertyValue(segment[(separator + 1)..]);
            }

            segmentStart = index + 1;
            seenEquals = false;
            valueStarted = false;
        }

        if (!string.Equals(provider, MashupProvider, StringComparison.OrdinalIgnoreCase))
        {
            identity = default;
            return false;
        }

        identity = new MashupIdentity(location ?? string.Empty);
        return true;
    }

    private static string DecodePropertyValue(ReadOnlySpan<char> rawValue)
    {
        rawValue = rawValue.TrimStart();
        while (!rawValue.IsEmpty && (char.IsWhiteSpace(rawValue[^1]) || rawValue[^1] == '\0'))
            rawValue = rawValue[..^1];

        if (rawValue.Length >= 2 &&
            rawValue[0] == rawValue[^1] &&
            rawValue[0] is '"' or '\'')
        {
            var quote = rawValue[0];
            return rawValue[1..^1].ToString().Replace(
                new string(quote, 2),
                quote.ToString(),
                StringComparison.Ordinal);
        }

        return rawValue.ToString();
    }

    private readonly record struct MashupIdentity(string Location);

    /// <summary>
    /// Options for creating QueryTable connections
    /// </summary>
    public class QueryTableOptions
    {
        /// <summary>
        /// Name of the query or connection
        /// </summary>
        public required string Name { get; init; }

        /// <summary>
        /// Whether to refresh data in background
        /// </summary>
        public bool BackgroundQuery { get; init; }

        /// <summary>
        /// Whether to refresh data when file opens
        /// </summary>
        public bool RefreshOnFileOpen { get; init; }

        /// <summary>
        /// Whether to save password in connection
        /// </summary>
        public bool SavePassword { get; init; }

        /// <summary>
        /// Whether to preserve column information
        /// IMPORTANT: Set to FALSE to allow column structure changes when query is updated
        /// If TRUE, column structure is locked at QueryTable creation time
        /// </summary>
        public bool PreserveColumnInfo { get; init; }

        /// <summary>
        /// Whether to preserve formatting
        /// </summary>
        public bool PreserveFormatting { get; init; } = true;

        /// <summary>
        /// Whether to auto-adjust column width
        /// </summary>
        public bool AdjustColumnWidth { get; init; } = true;

        /// <summary>
        /// Whether to refresh immediately after creation
        /// </summary>
        public bool RefreshImmediately { get; init; }
    }
}
