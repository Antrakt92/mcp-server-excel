"""Exercise the actual protocol finalizer under simultaneous primary/cleanup failures."""
import io
from contextlib import redirect_stdout
import json
import os
import queue
import subprocess
import sys
import tempfile
from pathlib import Path
import unittest
from types import SimpleNamespace
from unittest.mock import patch

import fork_protocol_smoke as protocol
from fork_protocol_smoke import cleanup, process_metrics


class FailedProcess:
    pid = 123
    returncode = None

    def __init__(self):
        self.stdin, self.stdout, self.stderr = io.StringIO(), io.StringIO(), io.StringIO()
        self.waited = False

    def poll(self):
        return None

    def kill(self):
        raise PermissionError("private process details")

    def wait(self, timeout):
        self.waited = True
        raise subprocess.TimeoutExpired("private command", timeout)


class ReaderDeadlineTests(unittest.TestCase):
    def response_after(self, delay, **options):
        payload = {"success": False, "exists": False, "message": "missing fixture"}
        reader = protocol.Reader(io.StringIO(json.dumps({
            "jsonrpc": "2.0", "id": 4, "result": payload}) + "\n"), protocol=True)
        reader.thread.join(timeout=1)
        self.assertFalse(reader.thread.is_alive())
        now = [0.0]
        take = reader.items.get

        def delayed_get(timeout):
            now[0] += timeout
            if now[0] < delay:
                raise queue.Empty
            return take(timeout=0)

        with patch.object(protocol.time, "monotonic", side_effect=lambda: now[0]), \
                patch.object(reader.items, "get", side_effect=delayed_get):
            try:
                return reader.response(4, **options), now[0]
            except TimeoutError:
                self.assertLessEqual(now[0], options.get("timeout_seconds", 8) + 0.02)
                raise

    def test_terminal_eof_is_not_a_timeout_or_a_session_result(self):
        for text in ("", '{"jsonrpc":"2.0","id":9,"result":{}}\n'):
            with self.subTest(text=text):
                reader = protocol.Reader(io.StringIO(text), protocol=True)
                reader.thread.join(timeout=1)
                with self.assertRaises(EOFError):
                    reader.response(4, timeout_seconds=0.25)

    def test_boolean_id_cannot_confirm_a_numeric_request(self):
        reader = protocol.Reader(io.StringIO('{"jsonrpc":"2.0","id":true,"result":{}}\n'), protocol=True)
        reader.thread.join(timeout=1)
        with self.assertRaises(EOFError):
            reader.response(1, timeout_seconds=0.25)

    def test_final_reply_before_eof_is_delivered_once(self):
        reader = protocol.Reader(io.StringIO('{"jsonrpc":"2.0","id":4,"result":{"ok":true}}\n'), protocol=True)
        reader.thread.join(timeout=1)
        self.assertEqual({"ok": True}, reader.response(4))
        with self.assertRaises(EOFError):
            reader.response(5, timeout_seconds=0.25)

    def test_malformed_stdout_is_distinct_from_clean_eof(self):
        reader = protocol.Reader(io.StringIO('{"jsonrpc":"2.0","id":1,"result":{}}\ninvalid\n'), protocol=True)
        reader.thread.join(timeout=1)
        with self.assertRaisesRegex(RuntimeError, "Protocol reader failed"):
            reader.response(1)

    def test_stderr_only_records_known_shutdown_reason(self):
        for reason, expected in (("stdin_eof", "stdin_eof"), ("private", None)):
            stream = io.StringIO(f"private\nExcelMCP stdio stopped: reason={reason} exit=0\n")
            reader = protocol.Reader(stream)
            reader.thread.join(timeout=1)
            self.assertEqual(expected, reader.stop_reason)
            self.assertTrue(reader.items.empty())

    def test_default_deadline_still_rejects_nine_second_response(self):
        with self.assertRaises(TimeoutError):
            self.response_after(9)

    def test_explicit_worker_budget_accepts_delayed_response_without_changing_payload(self):
        result, elapsed = self.response_after(9, timeout_seconds=30)
        self.assertEqual({"success": False, "exists": False, "message": "missing fixture"}, result)
        self.assertGreaterEqual(elapsed, 9)
        self.assertLess(elapsed, 9.2)

    def test_explicit_worker_budget_remains_bounded_without_response(self):
        with self.assertRaises(TimeoutError):
            self.response_after(float("inf"), timeout_seconds=30)

    def test_tool_forwards_budget_and_preserves_error_parity(self):
        structured = {"success": False, "exists": False}
        reader = SimpleNamespace(response=lambda request_id, **options: {
            "content": [{"type": "text", "text": json.dumps(structured)}],
            "structuredContent": structured, "isError": True})
        with patch.object(protocol, "send") as send, \
                patch.object(reader, "response", wraps=reader.response) as response:
            self.assertEqual(structured, protocol.tool(None, reader, 4,
                {"action": "test"}, expected_error=True, timeout_seconds=30))
        response.assert_called_once_with(4, timeout_seconds=30)
        send.assert_called_once_with(None, 4, "tools/call", {
            "name": "file_read", "arguments": {"action": "test"}})

    def test_only_missing_file_call_uses_worker_budget(self):
        process = SimpleNamespace(stdin=io.StringIO(), wait=lambda timeout: 0)
        out, err = object(), object()
        with patch.object(protocol, "start", return_value=(process, out, err)), \
                patch.object(protocol, "initialize", return_value=33), \
                patch.object(protocol, "tool", side_effect=[
                    {"success": True, "sessions": [], "count": 0}, {"success": False, "exists": False},
                    {"success": True, "sessions": [], "count": 0}]) as tool, \
                patch.object(protocol, "process_metrics", return_value={}), \
                patch.object(protocol, "cleanup_case"):
            self.assertTrue(protocol.protocol_case(None, 0)["passed"])
        self.assertEqual({}, tool.call_args_list[0].kwargs)
        self.assertEqual({"expected_error": True, "timeout_seconds": 30}, tool.call_args_list[1].kwargs)
        self.assertEqual("test", tool.call_args_list[1].args[3]["action"])
        self.assertEqual({}, tool.call_args_list[2].kwargs)
        self.assertEqual((process, out, 5, {"action": "list"}), tool.call_args_list[2].args)

    def test_idle_checks_the_same_controller_without_replaying_work(self):
        first = {"success": True, "count": 0, "sessions": [],
                 "controllerId": "295dcc2d-2700-43c6-bc66-54d52fdff050"}
        negative = {"success": False, "exists": False}
        for last in (first, dict(first, controllerId="7d4b8db9-6dca-41d1-ae8a-6c0b27e521f8"),
                     dict(first, count=1), dict(first, success=False), EOFError()):
            with self.subTest(last=last):
                process = SimpleNamespace(stdin=io.StringIO(), wait=lambda timeout: 0, poll=lambda: None)
                out, err = object(), object()
                now = [0.0]
                calls = []
                receipt = {}

                def advance(delay):
                    now[0] += delay

                def respond(host, reader, request_id, args, **kwargs):
                    self.assertIs(host, process)
                    self.assertIs(reader, out)
                    calls.append((now[0], args["action"]))
                    if request_id == 5 and isinstance(last, EOFError):
                        raise last
                    return {3: first, 4: negative, 5: last}[request_id]

                with patch.object(protocol, "start", return_value=(process, out, err)), \
                        patch.object(protocol, "initialize", return_value=33), \
                        patch.object(protocol, "tool", side_effect=respond), \
                        patch.object(protocol, "process_metrics", return_value={}), \
                        patch.object(protocol.time, "monotonic", side_effect=lambda: now[0]), \
                        patch.object(protocol.time, "sleep", side_effect=advance), \
                        patch.object(protocol, "cleanup"):
                    if last is first:
                        protocol.protocol_case(None, 4800, receipt)
                        self.assertTrue(receipt["postIdleList"])
                    else:
                        with self.assertRaises(EOFError if isinstance(last, EOFError) else RuntimeError):
                            protocol.protocol_case(None, 4800, receipt)
                        self.assertEqual("post-idle-list", receipt["phase"])
                        self.assertFalse(receipt["passed"])
                self.assertEqual([(0, "list"), (0, "test"), (4800, "list")], calls)


class CleanupTests(unittest.TestCase):
    @unittest.skipUnless(os.name == "nt", "Windows process counters")
    def test_resource_counters_use_the_owned_child_handle(self):
        process = subprocess.Popen([sys.executable, "-c", "import sys; sys.stdin.read()"],
                                   stdin=subprocess.PIPE, creationflags=subprocess.CREATE_NO_WINDOW)
        try:
            counters = process_metrics(process)
            self.assertGreater(counters["handles"], 0)
            self.assertGreater(counters["privateBytes"], 0)
            self.assertGreater(counters["workingSetBytes"], 0)
        finally:
            process.stdin.close()
            try:
                process.wait(timeout=3)
            finally:
                if process.poll() is None:
                    process.kill()
                    process.wait(timeout=3)

    def test_real_finalizer_keeps_primary_and_structured_cleanup(self):
        process, receipt = FailedProcess(), None
        primary = ValueError("original operation")
        observed = None
        try:
            try:
                raise primary
            finally:
                receipt = cleanup(process, [])
        except ValueError as error:
            observed = error
        self.assertIs(observed, primary)
        self.assertIsInstance(receipt, dict)
        self.assertTrue(process.waited)
        self.assertFalse(receipt["passed"])
        self.assertFalse(receipt["exit_confirmed"])
        self.assertEqual(["PermissionError", "TimeoutExpired"],
                         [item["exception_type"] for item in receipt["failures"]])
        self.assertNotIn("private", json.dumps(receipt))
        self.assertTrue(all(stream.closed for stream in (process.stdin, process.stdout, process.stderr)))

    def test_failed_protocol_case_keeps_sanitized_primary_and_cleanup_in_report(self):
        process = FailedProcess()
        primary = ValueError("private operation details")
        receipt = {"case": "initialize-list-negative-parity-eof", "passed": False}
        thread = SimpleNamespace(join=lambda timeout: None, is_alive=lambda: False)
        out = SimpleNamespace(thread=thread, failure=None, stream=process.stdout)
        err = SimpleNamespace(thread=thread, failure=None, stream=process.stderr)
        with patch.object(protocol, "start", return_value=(process, out, err)), \
                patch.object(protocol, "initialize", return_value=33), \
                patch.object(protocol, "tool", side_effect=primary):
            with self.assertRaises(ValueError) as caught:
                protocol.protocol_case(None, 0, receipt=receipt)
        self.assertIs(primary, caught.exception)
        self.assertFalse(receipt["passed"])
        self.assertEqual("ValueError", receipt["error"]["exception_type"])
        self.assertEqual(123, receipt["cleanup"]["owned_process_id"])
        self.assertEqual(["PermissionError", "TimeoutExpired"],
                         [entry["exception_type"] for entry in receipt["cleanup"]["failures"]])
        self.assertNotIn("private", json.dumps(receipt))

    def test_main_emits_failed_case_with_actual_cleanup_receipt(self):
        process = FailedProcess()
        primary = ValueError("private operation details")
        thread = SimpleNamespace(join=lambda timeout: None, is_alive=lambda: False)
        out = SimpleNamespace(thread=thread, failure=None, stream=process.stdout)
        err = SimpleNamespace(thread=thread, failure=None, stream=process.stderr)
        with tempfile.TemporaryDirectory(prefix="excelmcp-receipt-unit-") as folder:
            exe, report_path = Path(folder) / "synthetic.exe", Path(folder) / "report.json"
            exe.write_bytes(b"synthetic nonexecutable fixture")
            with patch.object(protocol, "os", SimpleNamespace(name="nt")), \
                    patch.object(protocol.sys, "argv", ["smoke", "--exe", str(exe), "--report", str(report_path)]), \
                    patch.object(protocol, "start", return_value=(process, out, err)), \
                    patch.object(protocol, "initialize", return_value=33), \
                    patch.object(protocol, "tool", side_effect=primary), redirect_stdout(io.StringIO()):
                with self.assertRaises(ValueError) as caught:
                    protocol.main()
            self.assertIs(primary, caught.exception)
            report = json.loads(report_path.read_text(encoding="utf-8"))
        self.assertFalse(report["allPassed"])
        self.assertEqual("ValueError", report["error"]["exception_type"])
        self.assertEqual(1, len(report["cases"]))
        case = report["cases"][0]
        self.assertFalse(case["passed"])
        self.assertEqual(123, case["cleanup"]["owned_process_id"])
        self.assertEqual(["PermissionError", "TimeoutExpired"], [entry["exception_type"] for entry in case["cleanup"]["failures"]])
        self.assertNotIn("private", json.dumps(report))

    def test_without_primary_reports_both_cleanup_failures(self):
        with self.assertRaises(ExceptionGroup) as caught:
            cleanup(FailedProcess(), [])
        self.assertEqual([PermissionError, subprocess.TimeoutExpired],
                         [type(error) for error in caught.exception.exceptions])


if __name__ == "__main__":
    unittest.main()
