using System.Security.Cryptography;
using System.Text;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.ComInterop.Session;

/// <summary>
/// Excel can use the same temporary name for different workbooks saved concurrently
/// in one folder. Coordinate our workers for the native write only, on the owning STA.
/// </summary>
internal sealed class WorkbookSaveLease : IDisposable
{
    private Mutex? _mutex;

    private WorkbookSaveLease(Mutex mutex) => _mutex = mutex;

    internal static WorkbookSaveLease? Acquire(string target, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        // A cloud URL or a never-saved workbook has no local destination directory.
        if (!Path.IsPathFullyQualified(target) || WorkbookLocation.IsRemote(target))
            return null;

        var directory = Path.GetDirectoryName(target)!;
        var key = DirectoryKey(directory);
        var name = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(key)));
        var mutex = new Mutex(false, $@"Local\ExcelMcp.WorkbookSave.{name}");
        bool acquired = false;
        try
        {
            try
            {
                var timeout = TimeSpan.FromSeconds(5);
                acquired = cancellationToken.CanBeCanceled
                    ? WaitHandle.WaitAny([mutex, cancellationToken.WaitHandle], timeout) == 0
                    : mutex.WaitOne(timeout);
            }
            catch (AbandonedMutexException ex)
            {
                // The wait transferred ownership even though the previous owner failed.
                acquired = true;
                throw new InvalidOperationException(
                    "An earlier Excel save in this folder ended unexpectedly. No new write started. Check the files before retrying.", ex);
            }
            cancellationToken.ThrowIfCancellationRequested();
            if (!acquired)
                throw new ExcelBusyException(
                    "Another Excel MCP write is still using this folder. This write did not start. Wait for it to finish before retrying.");
            if (DirectoryKey(directory) != key)
                throw new InvalidOperationException("The destination folder changed while waiting. No write started.");
            return new WorkbookSaveLease(mutex);
        }
        catch
        {
            if (acquired)
                mutex.ReleaseMutex();
            mutex.Dispose();
            throw;
        }
    }

    private static string DirectoryKey(string directory) =>
        WorkbookFileIdentity.Read(directory).FileKey?.ToUpperInvariant()
        ?? throw new DirectoryNotFoundException("The workbook destination folder is unavailable.");

    internal static void VerifyWorkbook(Excel.Workbook workbook, string originalFullName)
    {
        if (!string.Equals(workbook.FullName, originalFullName, StringComparison.Ordinal))
            throw new InvalidOperationException("The workbook path changed while preparing to save. This write did not start.");
    }

    public void Dispose()
    {
        using var mutex = _mutex;
        _mutex = null;
        mutex?.ReleaseMutex();
    }
}
