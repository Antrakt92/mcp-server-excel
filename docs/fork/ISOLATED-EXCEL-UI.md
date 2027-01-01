# Test Excel UI on a private Windows desktop

Use the test-only [isolated Excel UI runner](../../scripts/tests/native/isolated_excel_ui.py)
for disposable synthetic workbooks. It creates a new Windows desktop, launches
Excel there with `/x` and binds to the workbook through its native document window.
It checks the process creation time and desktop before using a window. It never
switches the input desktop or sends global mouse or keyboard input.

On Windows, use the local Excel testing Python environment with pywin32 available
and provide the absolute path to the installed `EXCEL.EXE`. Supply a new path
under your private test output directory. The runner creates its own fixture and
does not accept a workbook path. Run these scenarios sequentially.

```powershell
python scripts/tests/native/isolated_excel_ui.py --excel $excelExecutable --directory $newOutputDirectory --scenario isolation
```

| Scenario | Evidence |
| --- | --- |
| `isolation` | A new Excel process, its native workbook window and the synthetic startup sheet belong to the private desktop. |
| `sample` | The requested client-area pixels are readable from that window's device context over a bounded interval. |
| `form-controls` | An addressed click selects a real Excel option button (xlOptionButton). Its OnAction handler records Application.Caller. A double-click on the Product header cell C1 and another on data cell C2 fire Worksheet_BeforeDoubleClick. Each action must report its expected target exactly once. This fixture does not test push buttons, ActiveX, or arbitrary workbooks. |
| `navigation` | The named worksheet shape opens a modeless VBA menu. The addressed menu click moves the bound workbook to the expected sheet on the first attempt after activating each of two windows. The second window freezes the first row and column at 125% zoom. Escape stays on the starting sheet. Save As invalidates the old binding and the route works after a new native window bind. |
| `compile` | VBE's compile command completes for the selected synthetic project and remains disabled on a second observation of that same project and code pane. |
| `panel` | Inspect 19 dynamic buttons in two columns. Click each background and caption separately, verify the destination and return, scroll to row 900, change zoom to 80% and 120%, move the modeless panel, save and reopen. Inspect the panel and worksheet frame samples during the TK 16 transition. Sampling can miss intermediate changes. |
| `dialogs` | Address a synthetic Add Files shape. Cancel a question and a file chooser, select a single file, a folder and two files, then check a modal UserForm through its text field, toggle and command button. These are addressed messages on the isolated desktop, not hardware input. |
| `recover` | Compile a fixture with an undeclared variable. Check the VBE diagnostic and source selection, correct only the known fixture, compile again and verify the function returns 73. This does not reset a running macro or recover arbitrary break mode. |
| `compile-error` | VBE reports the expected undefined procedure in the selected synthetic project. The runner confirms that the matched dialog closes. |
| `form-packages` | Three saved copies of a synthetic form separate a VBA procedure change from a designer caption change. The runner reopens each read-only with macros disabled and verifies its source and caption independently. |

Navigation, compilation and form package checks require the existing VBA project
object-model access setting. They leave that setting alone. The compile-error
scenario addresses the enabled OK button only after confirming the new dialog's
exact English title, diagnostic and VBE owner on the private desktop. Other
dialog signatures remain untouched and the outcome stays unconfirmed.

Use `form-baseline.xlsm`, `form-code.xlsm` and `form-designer.xlsm` for the
two offline package comparisons. The runner writes the copies only under the
new test directory and records their SHA-256 values. Retire them after checking
the comparison results.

Before each navigation click on the synthetic worksheet rectangle, exactly one
pane must contain its bounds in worksheet points. The runner converts the four
inset corners and center through that pane. At each point, `Window.RangeFromPoint`
must identify the same shape ID and name on the expected sheet and workbook.
If Excel returns a legacy rectangle, its shape range must contain exactly one
matching shape. The disposable navigation thread uses per-monitor DPI awareness
so the native hit must match both the document client and the original point.
A failed check stops the action before dispatch. The `shapeHit` field on a completed route records
the one-based pane index, zoom, frozen state and shape ID. The five points test
that rectangle at those positions only. They cannot rule out every partial
occlusion. No macro invocation substitutes for a failed click.

The navigation run also samples the menu's client area during addressed hover.
The receipt counts complete samples in each known color state, other color
states, and invalid device-context reads. It preserves the first and last point
colors and a separate, hashed control frame in `hover-control.bmp`. The
synthetic form briefly paints a known third color to check whether the sampler
can catch an excursion between two expected states. The receipt records the
number of marker samples and the interval between the two addressed messages.
Sampling can miss transients between observations. The check exercises Excel's response
to addressed messages and the pixels exposed by the window's device context.

Read `result.json` after the controller exits. A passing result requires the
worker's assertion, empty cleanup failures, a normal Excel exit and a stable input
desktop. A timeout keeps the partial diagnostic and exact process identity.
Inspect those before starting another run. The runner leaves process
termination to the operator and handles only the known synthetic dialogs
described above. Keep the test directory private and retire its synthetic
fixtures after verifying the outcome.

For sessions opened through the CLI, use the recovery guide's example to
[keep operation and cleanup failures](RECOVERY.md#keep-operation-and-cleanup-failures).

If the original process is still running after ten seconds, the receipt
records `excelExitDelayed:true`. After a successful worker exit the controller
waits up to sixty additional seconds on the same process handle. A missing
exit code or nonzero exit still fails the test. This never repeats Quit.

If startup times out with a visible standard dialog in the owned process,
`startup_timeout_with_owned_dialog` records its presence. This does not identify
the dialog or its cause. No dialog text is collected or button pressed by this
check. Resolve startup separately before repeating the test.

The Excel-free checks cover the synthetic package, admission, coordinate bounds,
pane and shape rejection, color classification and preservation of both failures:

```powershell
python -m unittest discover -s scripts/tests/native -p "test_*.py"
```
