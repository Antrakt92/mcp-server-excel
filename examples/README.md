# Create a sample workbook

Use the Windows x64 CLI ZIP from the [fork releases](https://github.com/Antrakt92/mcp-server-excel/releases/latest). Run this in PowerShell from the extracted CLI directory on a Windows desktop with Excel installed.

The script creates a workbook in your temporary directory. It checks that the new `Sales` worksheet appears before saving and closing. If a step fails or a reply is lost, run `.\excelcli.exe session list` and [check the workbook and session](../docs/fork/RECOVERY.md#when-a-cli-subprocess-returns-no-json) before retrying.

```powershell
& {
    $ErrorActionPreference = 'Stop'
    $PSNativeCommandUseErrorActionPreference = $false
    function Invoke-ExcelSampleCommand {
        $command = $args[0..1] -join '.'
        $raw = .\excelcli.exe -q @args
        $code = $LASTEXITCODE
        try { $reply = ($raw -join "`n") | ConvertFrom-Json -ErrorAction Stop }
        catch { throw "$command returned invalid JSON (exit $code)." }
        if ($code -ne 0 -or $reply.command -cne $command -or
            $reply.success -isnot [bool] -or !$reply.success) {
            throw "$command failed or was not confirmed (exit $code). $($reply.error.message)"
        }
        $reply.data
    }

    $path = Join-Path $env:TEMP ("ExcelMcp-demo-{0:N}.xlsx" -f [guid]::NewGuid())
    $session = $null
    try {
        $session = (Invoke-ExcelSampleCommand session create $path).sessionId
        if ([string]::IsNullOrWhiteSpace($session)) { throw 'No session ID returned.' }

        $null = Invoke-ExcelSampleCommand sheet create --session $session --sheet-name Sales
        $sheets = (Invoke-ExcelSampleCommand sheet list --session $session).worksheets
        if ($sheets.name -cnotcontains 'Sales') { throw 'Sales sheet not confirmed.' }

        $null = Invoke-ExcelSampleCommand session close --session $session --save
        $path
    } catch {
        throw "$($_.Exception.Message) Check session list and $path before retrying. Session ID [$session]."
    }
}
```

Use the printed path in the [read-only audit example](../README.md#try-a-read-only-audit) to list the saved worksheets and check the workbook hash. You can delete the sample workbook after closing the audit session.
