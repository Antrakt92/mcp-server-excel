# Build an Excel application

**Example request** — Build a shift tracker with a form, overnight hours and a monthly report.

## Decide what the workbook must do

Agree on the rules that change the answer. Does an end time earlier than the start mean the next day? How are breaks, equal times, missing punches and month boundaries handled? When unspecified, flag ambiguous cases. Use synthetic records to define expected results separately from the implementation.

Inspect the target and ownership using [Getting started](start.md). Map inputs, keys, formulas, protected cells, events, queries and output areas. Find the maintained VBA source before editing a workbook that has a build process. Only choose a macro-enabled format when VBA is needed and the format is authorized.

## Build a vertical slice

1. Give each shift a stable key. Separate validated entry, stored records, duration calculation and report totals. Build persistent layout once. Keep opening and navigation free of destructive reconstruction.
2. Implement one path from input to report. Use real dates and times, explicit units and typed values. Check occupied destinations, formulas that display blanks and cells formatted as Text. Use `range_read` action `validate-formulas` before a formula write. Investigate `unverifiedChecks` and verify actual calculated results.
3. For an ordinary unmerged cell with known contents, see the conditional example below. Inspect all confirmations and read the value back. A late conflict can leave partial changes. For tables, spills or protected cells use the appropriate object-specific operation.
4. Wire controls through the [VBA workflow](vba.md). Make one successful submit produce one record. Prevent duplicates after a lost response using [recovery](recovery.md).

### Conditional change on a test sheet

Only use this on an authorized fixture where `Input!B2` holds the number 4. A single batch entry preserves JSON scalar types if the client projects direct values as strings.

```json
{
  "name":"batch",
  "arguments":{
    "action":"run","workbook_session_id":"<session>","stop_on_error":true,
    "commands":[{"command":"range.patch-cells","args":{
      "sheetName":"Input","patchOptions":{"edits":[
        {"address":"B2","expected":{"value":4},"replacement":{"value":5}}
      ]}
    }}]
  }
}
```

## Accept the result

With an agreed next-day rule and no breaks, 22:00 to 06:00 gives 8 hours. Test 08:00 to 16:00, a midnight end, a missing time, cancel, edit and a second record. Check both the stored row and monthly report. Verify a neighboring record and the first real button click separately. When authorized, save and reopen the same artifact in a fresh process. State any unverified UI, printing or persistence checks.
