"""Measure synthetic work against one portable MCP. No global process enumeration."""

import argparse
import json
from pathlib import Path
import statistics
import tempfile
import time

import fork_cli_batch_benchmark as identity
import fork_packaged_excel_smoke as native
from fork_packaged_excel_smoke import require
import fork_protocol_smoke as protocol


ROWS, COLS, PAGE = 10_000, 10, 1_000
BLOCK = 20
ROUNDS = 5
FORMULA = "=ROW()*10+COLUMN()"


def measure(action):
    start = time.perf_counter()
    result = action()
    return result, time.perf_counter() - start


def numbers(row, size, start=1):
    return [[r * 10 + c for c in range(start, start + COLS)] for r in range(row, row + size)]


def check_page(page, expected):
    require(page.get("rowCount") == PAGE and page.get("columnCount") == COLS and
            page.get("hasMore") is False and not page.get("cellErrors") and page.get("values") == expected,
            "The 100k-cell measurement returned incorrect data.")


def grid(host, sid, operation):
    seconds = 0
    common = dict(workbook_session_id=sid, sheet_name="Sheet1")
    # Each formula response carries both grids under the same 4 MiB read budget.
    size = min(PAGE, 500) if operation == "calculated" else PAGE
    require(ROWS % size == 0, "Incomplete benchmark rectangle.")
    for first in range(1, ROWS + 1, size):
        last = first + size - 1
        data = operation in ("write", "read")
        args = dict(common, range_address=f"A{first}:J{last}" if data else f"K{first}:T{last}")
        if operation == "calculated":
            result = host.call("range_read", dict(args, action="get-formulas"))
            require(result.get("success") is True and not result.get("cellErrors")
                    and result.get("formulas") == [[FORMULA] * COLS] * size
                    and result.get("values") == numbers(first, size, 11),
                    "A saved formula or calculated value differs after reopening.")
            continue
        if operation == "read":
            args.update(action="get-values-page", page_rows=PAGE, page_columns=COLS)
            result, elapsed = measure(lambda: host.call("range_read", args))
            check_page(result, numbers(first, size))
        else:
            if data:
                args.update(action="set-values", values=numbers(first, size))
            else:
                args.update(action="set-formulas", formulas=[[FORMULA] * COLS] * PAGE)
            _, elapsed = measure(lambda: host.call("range", args))
        seconds += elapsed
    return seconds


def snapshot(host, sid):
    result = host.call("file_read", dict(action="process-diagnostics", workbook_session_id=sid))
    process, resources = result["excelProcess"], result["resources"]
    key = ("excel", process["processId"], int(process["startedAtUtcFileTime"]))
    require(process["status"] == "confirmed" and key in host.native.handles and
            resources["status"] == "observed", "The measured Excel identity is unconfirmed.")
    workers = [handle for (role, *_), (handle, _) in host.native.handles.items()
               if role == "worker" and not handle.wait(0)]
    require(len(workers) == 1, "The measured worker is ambiguous.")
    return {"excel": {name: resources[name] for name in ("totalHandles", "gdiObjects", "userObjects", "privateBytes")},
            "worker": protocol.handle_metrics(workers[0].handle),
            "host": protocol.process_metrics(host.process)}


def small_reads(host, sid, batched):
    addresses = [f"A{i}" for i in range(1, BLOCK + 1)]
    if batched:
        requests = [dict(command="range.get-values", args=dict(sheetName="Sheet1", rangeAddress=a))
                    for a in addresses]
        reply, elapsed = measure(lambda: host.call("batch", dict(action="run", workbook_session_id=sid,
                                                                commands=requests, stop_on_error=True)))
        results = reply["results"]
        require(reply["executedCount"] == BLOCK == len(results) and reply["stoppedEarly"] is False,
                "Incomplete MCP batch.")
    else:
        results, elapsed = measure(lambda: [
            host.call("range_read", dict(action="get-values", workbook_session_id=sid,
                                         sheet_name="Sheet1", range_address=a)) for a in addresses])
    for i, result in enumerate(results, 1):
        require(result.get("success") is True and result["values"] == [[10 * i + 1]],
                "The single and batched reads must return the same cells in order.")
    return elapsed


def rectangle(host, sid):
    result, elapsed = measure(lambda: host.call("range_read", dict(
        action="get-values", workbook_session_id=sid, sheet_name="Sheet1", range_address=f"A1:A{BLOCK}")))
    require(result["values"] == [[10 * i + 1] for i in range(1, BLOCK + 1)],
            "The rectangular read must return the same cells as the individual reads.")
    return elapsed


def workload(host, path, case):
    def open_session(action):
        result, elapsed = measure(lambda: host.call("file", dict(action=action, file_path=str(path))))
        host.native.capture(required=True)
        return result[host.id_key], elapsed

    sid, case["createSeconds"] = open_session("create")
    times = case["seconds"] = {}
    times["write100k"] = grid(host, sid, "write")
    times["read100k"] = grid(host, sid, "read")
    times["formula100k"] = grid(host, sid, "formula")
    _, times["save"] = measure(lambda: host.call("file", dict(action="save", workbook_session_id=sid)))
    host.close(sid)
    saved = identity.file_identity(path)
    case["workbookBytes"] = saved["bytes"]
    sid, times["open200k"] = open_session("open")
    # Verify both halves after persistence. Only Excel and transport time is measured above.
    grid(host, sid, "read")
    grid(host, sid, "calculated")
    for batched in (False, True):
        small_reads(host, sid, batched)
    rectangle(host, sid)
    samples = case["resources"] = [snapshot(host, sid)]
    blocks = case["blocks"] = {"single": [], "batch": [], "rectangle": []}
    for i in range(ROUNDS):
        for batched in (bool(i % 2), not bool(i % 2)):
            blocks["batch" if batched else "single"].append(small_reads(host, sid, batched))
        blocks["rectangle"].append(rectangle(host, sid))
        samples.append(snapshot(host, sid))
    for name in blocks:
        times[name] = statistics.median(blocks[name])
    host.close(sid)
    require(identity.file_identity(path) == saved, "Readback modified the synthetic workbook.")
    case["operationsAfterWarmup"] = (BLOCK * 2 + 1) * ROUNDS


def run(exe, report):
    before = identity.binary_identity(exe)
    report.update(success=False, sha256=identity.file_identity(exe)["sha256"], samples=[])
    folder = Path(tempfile.mkdtemp(prefix="excelmcp-packaged-native-"))
    try:
        for index in range(3):
            case = {}
            report["samples"].append(case)
            path = folder / f"sample{index}.xlsx"
            host = native.McpHost(exe, protocol, case)
            host.native = None
            try:
                host.start()
                case["owned_host"] = identity.owned_process_identity(host.process)
                host.native = native.NativeOwners(case["owned_host"], case)
                workload(host, path, case)
            finally:
                native.finalize_host(host, path, case, identity)
            require(case.get("fixture_sessions_closed") and case.get("host_exit_confirmed")
                    and case.get("native_exit_confirmed"), "Performance fixture cleanup unconfirmed.")
            case.pop("calls")
        require(before == identity.binary_identity(exe), "The measured build changed.")
        report["medianSeconds"] = {name: statistics.median(sample["seconds"][name] for sample in report["samples"])
                                   for name in report["samples"][0]["seconds"]}
        report["success"] = True
    finally:
        native.cleanup_fixtures(folder, report)
    require(report["success"], "Could not remove the performance fixtures.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--exe", required=True, type=Path)
    parser.add_argument("--report", required=True, type=Path)
    args = parser.parse_args()
    evidence = {}
    with args.report.open("x", encoding="utf-8") as output:
        try:
            run(args.exe.resolve(strict=True), evidence)
        finally:
            json.dump(evidence, output, indent=2, allow_nan=False)
    print(json.dumps(evidence["medianSeconds"]))
