# Change a procedure without losing its callers

**Example request** — Fix overnight hours and keep the existing form, button and shortcut.

1. Locate the authoritative source. If exported modules are maintained, use the project's import path. For a live edit inspect `vba_read` actions `status` and `references` in the intended session. Respect project protection, signatures and Office policy. Do not change trust settings. Map callers, worksheet events, form handlers, `OnAction` bindings and the existing shortcut before replacing code.
2. Prefer a scoped procedure change. Use `vba_read` action `read` with module, procedure and kind. Fetch all pages and retain the original full-procedure `sourceHash`. For a whole module use `view`. Read again just before editing. The editor may recase identifiers in other modules.
3. For an authorized edit use `vba` action `replace-procedure` or `replace-module` with the respective `expected_source_hash`. Supply either `vba_code` or `vba_code_file`. A stale hash requires a new comparison. If a failure follows deletion or insertion, inspect the phase and current source. Avoid overwriting partial changes with an automatic retry.
4. For a rename use `vba` action `rename-component` with `module_name` and `new_name`. For sheet modules verify the CodeName and visible tab separately. Check qualified calls, strings, buttons and external references. Renaming a component does not rewrite its callers. When the connected schema offers `qualified_references_only`, use it with `vba_read` action `search` and `search_text` such as `ShiftEntry.Submit`. Check `hasMore` and `qualifiedReferenceLimitations`. These line and column matches omit source excerpts. A variable can shadow a module name. Dynamic dispatch, unqualified calls and line continuations need separate inspection. Never fall back to an excerpt search if the user requested locations only.

## Request compilation

Check that the connected schema lists `vba` action `compile`. Obtain explicit approval for a possible blocking editor dialog. Use a single writable workbook in its own managed Excel process with the correct unlocked project and an existing active code pane. Pass `approved:true` only after that approval. Leave the user's other windows alone.

`commandReturned` means the command returned and became disabled. `disabled` before dispatch cannot establish a prior successful compile. For `unconfirmed`, a timeout or a modal dialog, pause further edits, inspect the session and follow [recovery](recovery.md). Never dismiss an unidentified dialog or retry blindly.

## Verify four distinct outcomes

- **Code.** Check stored source and compilation independently. Inspect procedure descriptions, category and keyboard assignment. Replacing source can lose hidden `VB_ProcData.VB_Invoke_Func` metadata. Verify the actual shortcut after a fresh open. Restore an intended assignment through an authorized native mechanism only when needed.
- **Execution.** Run only approved macros. Enabling macros can reopen a saved book and trigger events. Use `vba` action `invoke` for a typed return, `run` for no return. A conversion error may follow execution. Check effects before any retry.
- **UI.** A procedure call does not prove a click. Check the real button, form submission, cancel, tab order and destination in the intended window when interactive testing is authorized. Otherwise mark that path untested.
- **Persistence.** When continued locking is required, use the approved project protection procedure before saving. Keep passwords out of logs, files and command lines. After authorized save and fresh reopen, check `Locked`. A package metadata difference cannot establish effective protection. See the [fork's native limitations](https://github.com/Antrakt92/mcp-server-excel/blob/main/docs/fork/AGENT-WORKFLOWS.md#vba-project-passwords).

## What a click proves

Record the current book, window, pane, zoom and target. Verify that the hit belongs to the intended control and that its action changes the expected state once. Repeat the test after switching windows and check cancellation independently. A passing macro invocation alone leaves hit testing and UI routing untested.

The repository’s [private desktop runner](https://github.com/Antrakt92/mcp-server-excel/blob/main/docs/fork/ISOLATED-EXCEL-UI.md) exercises its own synthetic Excel fixture. It cannot certify a user's custom form. If ownership, focus or the destination is uncertain, stop before sending input.
