using Sbroenne.ExcelMcp.Core.Models;

namespace Sbroenne.ExcelMcp.Core.Utilities;

internal static class OperationCleanup
{
    internal static void Run(Action cleanup, Exception? operationFailure, string? unconfirmedMessage = null)
    {
        try
        {
            cleanup();
        }
        catch (Exception cleanupFailure) when (operationFailure is not null)
        {
            var failure = new AggregateException("The operation and restoring its temporary state both failed.",
                operationFailure, cleanupFailure);
            if (operationFailure is OperationCanceledException canceled)
                throw new OperationCanceledException(canceled.Message, failure, canceled.CancellationToken);
            throw failure;
        }
        catch (Exception cleanupFailure) when (unconfirmedMessage is not null)
        {
            throw new OperationCompletionUnconfirmedException(unconfirmedMessage, cleanupFailure);
        }
    }
}
