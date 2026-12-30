"""Exercise the release boundary without a network, publisher or Excel installation."""

import hashlib
import json
import subprocess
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
    def test_calculation_requires_both_states_and_verified_cleanup(self):
        case = dict(sample(), entry_point="mcp", sha256="test", success=True, baseline_passed=True,
                    changed_passed=True, selective_passed=True, roundtrip_passed=True, audit_hash_unchanged=True, disposable_fixtures_removed=True)
        gate.require_calculation(case, "test")
        for key in ("baseline_passed", "changed_passed", "selective_passed", "roundtrip_passed", "audit_hash_unchanged",
                    "disposable_fixtures_removed", "native_exit_confirmed", "sha256"):
            with self.subTest(key=key), self.assertRaises(SmokeError):
                gate.require_calculation(dict(case, **{key: False}), "test")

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
                gate.previous_release("1.0.0")

    def test_local_tag_must_match_github(self):
        release = '{"tag_name":"v1.0.0","draft":false,"prerelease":false}'
        with patch.object(gate, "command", side_effect=[release, "a" * 40, "b" * 40]):
            with self.assertRaisesRegex(SmokeError, "previous release tag"):
                gate.previous_release("1.1.0")

    def test_review_covers_actual_history_fragments_and_dependency_changes(self):
        with tempfile.TemporaryDirectory() as work:
            root = Path(work)

            def git(*args):
                return subprocess.check_output(["git", "-c", "user.name=Fixture", "-c",
                                                "user.email=fixture@example.invalid", *args],
                                               cwd=root, text=True).strip()

            git("init", "--quiet")
            git("commit", "--allow-empty", "-m", "Base")
            base = git("rev-parse", "HEAD")
            (root / ".changeset").mkdir()
            temporary = root / ".changeset/temporary.md"
            temporary.write_text("A transient note.")
            git("add", ".")
            git("commit", "-m", "Temporary note")
            first = git("rev-parse", "HEAD")
            temporary.unlink()
            (root / ".changeset/edit.md").write_text("Preview cell changes.")
            (root / "global.json").write_text("{}")
            git("add", ".")
            git("commit", "-m", "Two changes")
            head = git("rev-parse", "HEAD")
            review = gate.notes.inventory(root, base, head, "v1.0.0", "1.1.0")
            self.assertEqual({first, head, ".changeset/edit.md", ".changeset/temporary.md", "global.json"},
                             {item["key"] for item in review["items"]})
            self.assertTrue(any("A transient note." in item["description"] for item in review["items"]))
            path = root / "review.json"
            for item in review["items"]:
                if item["key"] == "global.json":
                    item["omit"] = "Build metadata only"
                else:
                    item["note"] = "Preview edits before writing."
            path.write_text(json.dumps(review))
            data, proof = gate.notes.render(review, path, gate.URL)
            self.assertEqual(1, data.count(b"Preview edits before writing."))
            self.assertNotIn(b"Build metadata", data)
            self.assertEqual(hashlib.sha256(data).hexdigest(), proof["notesSHA256"])
            self.assertEqual(1, proof["omittedItems"])
            self.assertIn(b"v1.0.0...v1.1.0", data)
            with self.assertRaisesRegex(ValueError, "descended"):
                gate.notes.inventory(root, head, base, "v1.0.0", "1.1.0")
            items = review["items"]
            for invalid in [dict(review, items=items[:-1]), dict(review, items=items + items[:1]),
                            dict(review, sourceCommit=base), dict(review, version="1.2.0"),
                            dict(review, items=[dict(item, note="", omit="Internal") for item in items])]:
                path.write_text(json.dumps(invalid))
                with self.assertRaises(ValueError):
                    gate.notes.render(review, path, gate.URL)

    def test_incomplete_review_stops_before_excel(self):
        with tempfile.TemporaryDirectory() as work:
            root = Path(work)
            review_path = root / "review.json"
            evidence = root / "evidence"
            args = ["gate", "--packages", work + "/packages"]
            (root / "packages").mkdir()
            item = dict(key="commit", description="Edit", note="", omit="")
            review = dict(version="1.1.0", previousTag="v1.0.0", previousCommit="base", items=[item])
            build = dict(sourceCommit="head", sourceTree="tree", sdkVersion="sdk", runtimeIdentifier="win-x64")
            with (patch.object(gate, "read", return_value=build),
                  patch.object(gate, "check_source", return_value="1.1.0"),
                  patch.object(gate, "inventory", return_value={gate.MANIFEST: "hash"}),
                  patch.object(gate, "previous_release", return_value=({"tag_name": "v1.0.0", "id": 1}, "base")),
                  patch.object(gate.notes, "inventory", return_value=review),
                  patch.object(gate, "candidate") as candidate):
                with patch("sys.argv", args + ["--prepare-review", str(review_path)]):
                    gate.main()
                for note, omit in [("", ""), ("TODO", ""), ("One", "Two"), ("One\nTwo", "")]:
                    item.update(note=note, omit=omit)
                    review_path.write_text(json.dumps(review))
                    with patch("sys.argv", args + ["--review", str(review_path), "--evidence", str(evidence)]):
                        with self.assertRaisesRegex(ValueError, "commit"):
                            gate.main()
                candidate.assert_not_called()
                self.assertFalse(evidence.exists())
                item.update(note="Report cancelled saves.", omit="")
                review_path.write_text(json.dumps(review))
                with (patch.object(gate, "previous", return_value=("v1.0.0", "baseline")),
                      patch.object(gate, "verify", return_value=dict(releaseGate=dict(passed=True))),
                      patch("sys.argv", args + ["--review", str(review_path), "--evidence", str(evidence)])):
                    gate.main()
                receipt = json.loads((root / "packages" / gate.RECEIPT).read_bytes())
                self.assertEqual(gate.digest(evidence / "release-notes.md"),
                                 receipt["releaseGate"]["changelog"]["notesSHA256"])

    def test_isolated_navigation_requires_ownership_before_frame_and_packaged_tests(self):
        with tempfile.TemporaryDirectory() as work:
            identity = dict(processId=123, startedAtUtcFileTime="456")
            ready = dict(privateDesktopVerified=True, excelIdentityVerified=True)
            result = dict(scenario="navigation", excel=identity, workerReadiness=ready, inputDesktopUnchanged=True,
                          passed=True, workerExitCode=0, excelExitCode=0, primaryFailure=None, cleanupFailures=[],
                          worker=dict(nativeObservationPassed=True, primaryFailure=None, cleanupFailures=[]))
            for index, override in enumerate([
                dict(workerReadiness=dict(ready, privateDesktopVerified=False)),
                dict(workerReadiness=dict(ready, excelIdentityVerified=False)),
                dict(excel=dict(identity, startedAtUtcFileTime="457")), dict(excel=dict(identity, processId=124)),
                dict(inputDesktopUnchanged=False), dict(excelExitCode=False), dict(workerExitCode=1),
                dict(worker=dict(result["worker"], cleanupFailures=["quit_excel"])), dict(workerReadiness={}),
                dict(cleanupFailures=["cleanup"]), dict(passed=False), {},
            ]):
                with self.subTest(override=override), patch.object(gate.subprocess, "run") as run:
                    evidence = Path(work) / str(index)
                    evidence.mkdir()
                    directory = evidence / "navigation"

                    def simulate(args, **kwargs):
                        self.assertTrue(kwargs["check"])
                        if "navigation" in args:
                            directory.mkdir()
                            (directory / "identity.json").write_text(json.dumps(identity))
                            (directory / "result.json").write_text(json.dumps(dict(result, **override)))

                    run.side_effect = simulate
                    if override:
                        with patch.object(gate, "navigation_excel"), self.assertRaises(SmokeError):
                            gate.verify({}, {}, None, None, evidence)
                        self.assertEqual(run.call_count, 1)
                    else:
                        gate.isolated_navigation(evidence, Path("EXCEL.EXE"))
                        self.assertEqual(run.call_count, 2)
                        self.assertIn(gate.SCRIPTS / "native/verify_navigation_frame.py", run.call_args.args[0])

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
