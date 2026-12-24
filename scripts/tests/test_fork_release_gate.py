"""Exercise the release boundary without a network, publisher or Excel installation."""

import hashlib
import tempfile
from pathlib import Path
import unittest
from unittest.mock import Mock, patch

import fork_packaged_excel_smoke as native
import fork_release_gate as gate
import fork_release_performance as performance
from fork_packaged_excel_smoke import SmokeError


def sample():
    return dict(native_processes=[dict(role=role, exit_confirmed=True, exit_code=0) for role in ("worker", "excel")],
                native_ownership_failures=[], fixture_sessions_closed=True, native_exit_confirmed=True,
                host_exit_confirmed=True, host_cleanup=dict(exit_code=0, forced_termination=False, failures=[]))


class GateTests(unittest.TestCase):
    def test_constants_with_correct_results_are_not_stored_formulas(self):
        host = Mock()
        host.call.return_value = dict(rowCount=1, columnCount=10, values=[[21 + i for i in range(10)]],
                                      hasMore=False, formulas=[[""] * 10], success=True)
        with patch.object(performance, "PAGE", 1), patch.object(performance, "ROWS", 1):
            with self.assertRaisesRegex(SmokeError, "formula"):
                performance.grid(host, "test", "calculated")
            host.call.return_value["formulas"] = [[performance.FORMULA] * 10]
            performance.grid(host, "test", "calculated")
        self.assertEqual(host.call.call_args.args[1]["action"], "get-formulas")

    def test_observer_cleanup_does_not_hide_primary_failure(self):
        host = Mock(id_key="sessionId", next_id=4, report={})
        host.call.return_value = dict(controllerId="a" * 32, sessions=[{"sessionId": "test"}])
        with patch.object(native, "McpHost") as observer:
            observer.return_value.call.return_value = dict(controllerId="b" * 32, sessions=[{"sessionId": "test"}])
            observer.return_value.shutdown.side_effect = TimeoutError()
            with self.assertRaisesRegex(SmokeError, "isolate"):
                native.verify_interrupted_reply(host, "test")
        self.assertEqual(host.report["observer"]["cleanup_failure_types"], ["TimeoutError"])

    def test_keeps_the_workload_error_and_attempts_all_finalizers(self):
        host = Mock()
        case = {}
        host.process.poll.return_value = None
        host.shutdown.side_effect = TimeoutError()
        host.native.finish.side_effect = OSError()
        with patch.object(native, "cleanup_sessions", side_effect=ValueError()):
            with self.assertRaisesRegex(SmokeError, "workload"):
                try:
                    raise SmokeError("workload")
                finally:
                    native.finalize_host(host, None, case, None)
        self.assertFalse(case["passed"])
        self.assertEqual(case["cleanup_failure_types"], ["ValueError", "TimeoutError", "OSError"])

    def test_requires_an_observed_clean_exit_for_both_processes_and_host(self):
        gate.require_clean_exit(sample())
        for invalid in [None, False, 0xC0000005]:
            case = sample()
            case["native_processes"][1]["exit_code"] = invalid
            with self.assertRaises(SmokeError):
                gate.require_clean_exit(case)
        case = sample()
        case["native_processes"].pop()
        with self.assertRaises(SmokeError):
            gate.require_clean_exit(case)
        for override in [dict(forced_termination=True), dict(exit_code=1), dict(exit_code=None)]:
            case = sample()
            case["host_cleanup"].update(override)
            with self.assertRaises(SmokeError):
                gate.require_clean_exit(case)

    def test_rejects_duplicate_and_unexpected_archive_entries(self):
        archive = Mock()
        for names in [["server", "server"], ["server", "../extra"]]:
            archive.namelist.return_value = names
            with self.assertRaises(SmokeError):
                gate.check_entries(archive, ["server"])

    def test_inventory_detects_replacement_and_extra_files(self):
        with tempfile.TemporaryDirectory() as work:
            folder = Path(work)
            build = dict(packages=[dict(file="cli.zip"), dict(file="mcp.zip")], bundle=dict(file="desktop.mcpb"))
            checksums = []
            for name in ["cli.zip", "mcp.zip", "desktop.mcpb", gate.MANIFEST, "server.json"]:
                (folder / name).write_bytes(name.encode())
                checksums.append(hashlib.sha256(name.encode()).hexdigest() + "  " + name)
            (folder / "SHA256SUMS").write_text("\n".join(checksums), encoding="ascii")
            self.assertEqual(len(gate.inventory(folder, build)), 5)
            (folder / "cli.zip").write_bytes(b"other")
            with self.assertRaisesRegex(SmokeError, "checksums"):
                gate.inventory(folder, build)
            (folder / gate.RECEIPT).touch()
            with self.assertRaisesRegex(SmokeError, "six original"):
                gate.inventory(folder, build)

    def test_does_not_accept_a_reused_tag_as_a_baseline(self):
        with patch.object(gate, "command", return_value='{"tag_name":"v1.0.0","draft":false,"prerelease":false}'):
            with self.assertRaisesRegex(SmokeError, "older stable"):
                gate.previous(None, "1.0.0")

    def test_performance_requires_full_positive_timings_and_uses_absolute_slack(self):
        old = dict.fromkeys(gate.METRICS, 1.0)
        old["rectangle"] = 0.01
        gate.compare_timings(old, dict(old, read100k=1.5, rectangle=0.029))
        for bad in [dict(old, read100k=1.51), dict(old, rectangle=0.031), {},
                    dict(old, read100k=float("nan")), dict(old, batch=0)]:
            with self.assertRaises(SmokeError):
                gate.compare_timings(old, bad)

    def test_handle_growth_stops_a_release_even_when_timings_match(self):
        case = sample()
        case.update(operationsAfterWarmup=205, resources=[
            {name: dict(totalHandles=100, handles=100, privateBytes=100) for name in ("worker", "host", "excel")}
            for _ in range(6)])
        evidence = dict(success=True, disposable_fixtures_removed=True, sha256="test",
                        samples=[case] * 3, medianSeconds={})
        with patch.object(gate, "digest", return_value="test"):
            gate.performance(evidence, None)
            case["resources"][-1]["excel"]["totalHandles"] += 257
            with self.assertRaisesRegex(SmokeError, "totalHandles"):
                gate.performance(evidence, None)
