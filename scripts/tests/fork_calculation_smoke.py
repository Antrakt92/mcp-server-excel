"""Check selective recalculation and persistence through an owned MCP stdio host.

Synthetic mass readings in kg, densities in kg/m³, allocations in m³. Reopened
readback checks Excel results, without claiming raw cache or PDF verification.
"""

import argparse
import json
import math
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock

import fork_packaged_excel_smoke as native
from fork_packaged_excel_smoke import require
import fork_cli_batch_benchmark as identity
import fork_protocol_smoke as protocol


# One row per tank for A:C (opening, handover, closing). D lists the two
# product densities and E lists recipient weights for the second product.
INPUTS = [[21200, 10000, 1000, 800, 3], [22000, 14000, 5000, 900, 2]]
CHANGED = [[21200, 6400, 1000, 800, 3], INPUTS[1]]
# Fixed expectations calculated independently of the workbook formulas.
BASELINE = [[[14, 10], [10, 10]], [[24, 12, 8]], [[36, 8]], [[36]], [[8]]]
UPDATED = [[[18.5, 6], [10, 10]], [[28.5, 9.6, 6.4]], [[38.1, 6.4]], [[38.1]], [[6.4]]]
BLOCKS = [
    ("Volumes", "A1:B2", [
        ["=(Readings!A1-Readings!B1)/Readings!D1", "=(Readings!B1-Readings!C1)/Readings!D2"],
        ["=(Readings!A2-Readings!B2)/Readings!D1", "=(Readings!B2-Readings!C2)/Readings!D2"]]),
    ("Lots", "A1:C1", [["=Volumes!A1+Volumes!A2",
                        "=(Volumes!B1+Volumes!B2)*Readings!E1/(Readings!E1+Readings!E2)",
                        "=(Volumes!B1+Volumes!B2)*Readings!E2/(Readings!E1+Readings!E2)"]]),
    ("Totals", "A1:B1", [["=Lots!A1+Lots!B1", "=Lots!C1"]]),
    ("PageAlpha", "A1", [["=Totals!A1"]]),
    ("PageBeta", "A1", [["=Totals!B1"]]),
]


def equal_number(actual, expected):
    return type(actual) in (float, int) and math.isclose(actual, expected, rel_tol=0, abs_tol=1e-10)


def check_balance(inputs, results):
    volumes, lots, totals, alpha, beta = results
    first, share_a, share_b = lots[0]
    second = share_a + share_b
    require(equal_number(first, sum(row[0] for row in volumes))
            and equal_number(second, sum(row[1] for row in volumes))
            and equal_number(first * inputs[0][3] + second * inputs[1][3],
                             sum(row[0] - row[2] for row in inputs)),
            "Lots do not conserve measured mass and product volumes.")
    require(equal_number(share_a * inputs[1][4], share_b * inputs[0][4]),
            "Second product was not allocated pro rata.")
    require(equal_number(sum(totals[0]), first + second)
            and equal_number(alpha[0][0], first + share_a)
            and equal_number(beta[0][0], share_b),
            "Recipient pages or totals omit or double-count an allocation.")


def verify(host, sid, inputs, expected):
    source = host.call("range_read", dict(action="get-values", workbook_session_id=sid,
                                           sheet_name="Readings", range_address="A1:E2"))
    require(not source.get("cellErrors") and source.get("values") == inputs, "Source readings changed.")
    results = []
    for (sheet, address, formulas), values in zip(BLOCKS, expected, strict=True):
        reply = host.call("range_read", dict(action="get-formulas", workbook_session_id=sid,
                                             sheet_name=sheet, range_address=address))
        require(not reply.get("cellErrors") and reply.get("formulas") == formulas,
                f"{sheet} contains errors or lost a formula.")
        rows = reply.get("values")
        require(isinstance(rows, list) and len(rows) == len(values)
                and all(isinstance(row, list) and len(row) == len(wanted)
                        and all(equal_number(a, b) for a, b in zip(row, wanted))
                        for row, wanted in zip(rows, values)), f"{sheet} returned unexpected results.")
        results.append(rows)
    check_balance(inputs, results)


def workload(host, path, report):
    sid = host.call("file", dict(action="create", file_path=str(path)))[host.id_key]
    host.native.capture(required=True)
    session = dict(workbook_session_id=sid)
    settings = dict(session, action="get-settings")
    mode = host.call("calculation_mode_read", settings)["mode"]
    host.call("worksheet", dict(session, action="create", sheet_name="Readings"))
    source = dict(session, action="set-values", sheet_name="Readings")
    host.call("range", dict(source, range_address="A1:E2", values=INPUTS))
    for sheet, address, formulas in BLOCKS:
        host.call("worksheet", dict(session, action="create", sheet_name=sheet))
        host.call("range", dict(session, action="set-formulas", sheet_name=sheet,
                                range_address=address, formulas=formulas))

    def check_sentinel(value):
        row = host.call("range_read", dict(session, action="get-formulas", sheet_name="Volumes", range_address="G1"))
        require(row.get("formulas") == [["=Readings!B1*2"]] and row.get("values") == [[value]],
                "Unselected formula was recalculated unexpectedly or failed to refresh.")

    # This dedicated Excel instance is discarded without saving on failure.
    host.call("calculation_mode", dict(session, action="set-settings", mode="manual"))
    host.call("range", dict(session, action="set-formulas", sheet_name="Volumes",
                            range_address="G1", formulas=[["=Readings!B1*2"]]))
    host.call("calculation_mode", dict(session, action="calculate", scope="range", kind="normal",
                                      sheet_name="Volumes", range_address="G1"))
    for phase, inputs, expected in (("baseline", INPUTS, BASELINE), ("changed", CHANGED, UPDATED)):
        if phase == "changed":
            host.call("range", dict(source, range_address="B1", values=[[inputs[0][1]]], overwrite_policy="allow"))
            stale = host.call("range_read", dict(session, action="get-values", sheet_name="Volumes",
                                                  range_address="A1:B2"))
            require(stale.get("values") == BASELINE[0], "Manual mode did not preserve the stale input block.")
            check_sentinel(20000)
        for sheet, address, _ in BLOCKS:
            host.call("calculation_mode", dict(session, action="calculate", scope="range", kind="normal",
                                               sheet_name=sheet, range_address=address))
        verify(host, sid, inputs, expected)
        require(host.call("calculation_mode_read", settings)["mode"] == "manual", "Calculation mode changed.")
        check_sentinel(20000)
        report[phase + "_passed"] = True

    report["selective_passed"] = True
    host.call("calculation_mode", dict(session, action="set-settings", mode=mode))
    require(host.call("calculation_mode_read", settings)["mode"] == mode, "Calculation mode was not restored.")
    if mode == "automatic":
        check_sentinel(12800)
    host.call("file", dict(session, action="save"))
    host.close(sid)
    saved = identity.file_identity(path)
    audit = host.call("file", dict(action="open", file_path=str(path), read_only=True))
    host.native.capture(required=True)
    reopened = audit[host.id_key]
    require(reopened != sid and audit.get("auditOnly") is True
            and host.call("workbook_read", dict(action="get-info", workbook_session_id=reopened)).get("readOnly") is True,
            "Expected a new read-only audit session.")
    verify(host, reopened, CHANGED, UPDATED)
    overview = host.call("workbook_read", dict(action="inspect", workbook_session_id=reopened,
                         include_application=True, include_preview=True, sheet_name="Totals", range_address="A1:B1"))
    app = overview["applicationMap"]
    require(app["vbaStatus"] == "absent" and
            [(r["sourceAddress"], r["targetSheet"], r["targetAnchor"]) for r in app["previewReferences"]]
            == [("$A$1", "Lots", "A1"), ("$A$1", "Lots", "B1"), ("$B$1", "Lots", "C1")],
            "Unexpected live formula dependencies after reopening.")
    require(host.call("calculation_mode_read", dict(action="get-settings", workbook_session_id=reopened))["mode"]
            == mode, "Reopened calculation mode differs.")
    host.close(reopened)
    require(identity.file_identity(path) == saved, "Readback modified the saved workbook.")
    report.update(roundtrip_passed=True, audit_hash_unchanged=True, saved_fixture_sha256=saved["sha256"])


def run(exe, report):
    before = identity.binary_identity(exe)
    report.update(success=False, entry_point="mcp", sha256=identity.file_identity(exe)["sha256"])
    folder = Path(tempfile.mkdtemp(prefix="excelmcp-packaged-native-"))
    try:
        path = folder / "calculation.xlsx"
        host = native.McpHost(exe, protocol, report)
        host.native = None
        try:
            host.start()
            report["owned_host"] = identity.owned_process_identity(host.process)
            host.native = native.NativeOwners(report["owned_host"], report)
            workload(host, path, report)
        finally:
            native.finalize_host(host, path, report, identity)
        require(report.get("fixture_sessions_closed") and report.get("host_exit_confirmed")
                and report.get("native_exit_confirmed"), "Calculation fixture cleanup unconfirmed.")
        require(before == identity.binary_identity(exe), "The calculation build changed.")
        report["success"] = True
    finally:
        native.cleanup_fixtures(folder, report)
    require(report["success"], "Could not remove the calculation fixture.")


class CalculationTests(unittest.TestCase):
    def test_roundtrip_requires_formulas_and_updated_values(self):
        def readback(results):
            return [dict(values=CHANGED)] + [dict(formulas=formulas, values=values)
                                             for (_, _, formulas), values in zip(BLOCKS, results, strict=True)]
        host = Mock()
        host.call.side_effect = readback(UPDATED)
        verify(host, "test", CHANGED, UPDATED)
        host.call.side_effect = readback(BASELINE)
        with self.assertRaisesRegex(native.SmokeError, "unexpected results"):
            verify(host, "test", CHANGED, UPDATED)
        replies = readback(UPDATED)
        replies[-1]["formulas"] = [[""]]
        host.call.side_effect = replies
        with self.assertRaisesRegex(native.SmokeError, "lost a formula"):
            verify(host, "test", CHANGED, UPDATED)

    def test_balance_rejects_duplicate_and_incorrect_split(self):
        check_balance(INPUTS, BASELINE)
        with self.assertRaisesRegex(native.SmokeError, "double-count"):
            check_balance(INPUTS, [*BASELINE[:2], [[44, 8]], [[44]], [[8]]])
        with self.assertRaisesRegex(native.SmokeError, "pro rata"):
            check_balance(INPUTS, [BASELINE[0], [[24, 10, 10]], [[34, 10]], [[34]], [[10]]])


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--exe", "--mcp-exe", type=Path)
    parser.add_argument("--report", type=Path)
    parser.add_argument("--self-test", action="store_true")
    args = parser.parse_args()
    if args.self_test:
        suite = unittest.defaultTestLoader.loadTestsFromTestCase(CalculationTests)
        return 0 if unittest.TextTestRunner(verbosity=2).run(suite).wasSuccessful() else 1
    if not args.exe or not args.report:
        parser.error("--exe and --report are required for native verification.")
    evidence = {"success": False}
    with args.report.open("x", encoding="utf-8") as output:
        try:
            run(args.exe.resolve(strict=True), evidence)
        except Exception as error:
            evidence["error"] = str(error) if isinstance(error, native.SmokeError) else type(error).__name__
        finally:
            json.dump(evidence, output, indent=2, allow_nan=False)
    print(json.dumps({"success": evidence["success"], "error": evidence.get("error")}))
    return 0 if evidence["success"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
