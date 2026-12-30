"""Verify the fork's clean Windows packages before publishing a stable release."""

import argparse
from datetime import datetime, timezone
import hashlib
import importlib.util
import json
from pathlib import Path
import re
import subprocess
import sys
import tempfile
import zipfile

import fork_release_notes as notes
from fork_packaged_excel_smoke import require

ROOT = Path(__file__).resolve().parents[2]
SCRIPTS = ROOT / "scripts" / "tests"
REPO = "Antrakt92/mcp-server-excel"
URL = "https://github.com/" + REPO
MCP = "Sbroenne.ExcelMcp.McpServer.exe"
CLI = "excelcli.exe"
RECEIPT = "VERIFICATION-RESULTS.json"
MANIFEST = "RELEASE-MANIFEST.json"
METRICS = {"write100k", "read100k", "formula100k", "open200k", "save", "single", "batch", "rectangle"}


def read(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def digest(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def command(*args):
    return subprocess.check_output(args, cwd=ROOT, text=True, encoding="utf-8").strip()


def check_source(manifest):
    version = manifest["version"]
    require(re.fullmatch(r"(?:0|[1-9][0-9]*)(?:\.(?:0|[1-9][0-9]*)){2}", version)
            and manifest["repository"] == URL and manifest["sourceDirty"] is False
            and manifest["runtimeIdentifier"] == "win-x64" and manifest["selfContained"] is True
            and manifest["singleFile"] is True and manifest["telemetryConnectionStringEmbedded"] is False
            and manifest["sourceCommit"] == command("git", "rev-parse", "HEAD")
            and manifest["sourceTree"] == command("git", "rev-parse", "HEAD^{tree}")
            and not command("git", "status", "--porcelain", "--untracked-files=all"),
            "Build from the exact clean tagged candidate and keep that checkout unchanged.")
    return version


def inventory(folder, manifest):
    expected = {p["file"] for p in [*manifest["packages"], manifest["bundle"]]} | {MANIFEST, "server.json"}
    entries = list(folder.iterdir())
    require(len(expected) == 5 and len(entries) == 6 and
            {path.name for path in entries} == expected | {"SHA256SUMS"} and
            all(path.is_file() and not path.is_symlink() for path in entries),
            "Use the six original portable builder outputs in a fresh directory.")
    hashes = {name: digest(folder / name) for name in sorted(expected)}
    require(sorted((folder / "SHA256SUMS").read_text(encoding="ascii").splitlines()) ==
            sorted(f"{sha}  {name}" for name, sha in hashes.items()), "Build checksums differ.")
    return hashes


def check_entries(archive, expected):
    require(sorted(archive.namelist()) == sorted(expected), "Archive contains unexpected or duplicate entries.")


def unpack_package(path, exe, target):
    with zipfile.ZipFile(path) as archive:
        check_entries(archive, [exe, "LICENSE", "FORK-NOTICE.md", "README.txt"])
        require(archive.testzip() is None, "Damaged portable ZIP.")
        # Materialize only a known executable under a new private directory.
        target.mkdir()
        (target / exe).write_bytes(archive.read(exe))
        return target / exe


def candidate(folder, build, hashes, scratch):
    version = build["version"]
    prefix = "ExcelMcp-Antrakt-"
    suffix = f"-{version}-win-x64"
    packages = {}
    require(len(build["packages"]) == 2, "Expected exactly two ZIPs.")
    for name, exe in (("MCP", MCP), ("CLI", CLI)):
        filename = prefix + name + suffix + ".zip"
        (pkg,) = [p for p in build["packages"] if p["file"] == filename]
        require(pkg["sha256"] == hashes[filename] and pkg["bytes"] == (folder / filename).stat().st_size
                and pkg["executable"] == exe, "Package metadata mismatch.")
        path = unpack_package(folder / filename, exe, scratch / name)
        require(digest(path) == pkg["executableSHA256"], "Packaged executable mismatch.")
        packages[name.lower()] = path

    bundle = build["bundle"]
    filename = prefix + "MCPB" + suffix + ".mcpb"
    entry = "server/" + MCP
    require(bundle["file"] == filename and bundle["sha256"] == hashes[filename]
            and bundle["bytes"] == (folder / filename).stat().st_size and bundle["executable"] == entry
            and bundle["registryManifestFile"] == "server.json"
            and bundle["registryManifestSHA256"] == hashes["server.json"], "MCPB metadata mismatch.")
    with zipfile.ZipFile(folder / filename) as archive:
        check_entries(archive, [entry, "manifest.json", "LICENSE", "FORK-NOTICE.md", "icon-512.png"])
        spec = json.loads(archive.read("manifest.json"))
        require(archive.testzip() is None and spec["version"] == version
                and spec["server"]["entry_point"] == entry
                and spec["server"]["mcp_config"]["command"] == "${__dirname}/" + entry
                and hashlib.sha256(archive.read(entry)).hexdigest() == bundle["executableSHA256"] == digest(packages["mcp"]),
                "MCPB does not launch the verified MCP executable.")
    server = read(folder / "server.json")
    (pkg,) = server["packages"]
    require(server["name"] == "io.github." + REPO and server["version"] == version
            and server["repository"]["url"] == URL and "remotes" not in server
            and pkg["identifier"] == f"{URL}/releases/download/v{version}/{filename}"
            and pkg["registryType"] == "mcpb" and pkg["transport"]["type"] == "stdio"
            and pkg["fileSha256"] == hashes[filename], "Registry metadata mismatch.")
    return packages


def previous_release(version):
    release = json.loads(command("gh", "api", f"repos/{REPO}/releases/latest"))
    tag = release["tag_name"]
    require(not release["draft"] and not release["prerelease"] and re.fullmatch(r"v\d+\.\d+\.\d+", tag)
            and tuple(map(int, tag[1:].split("."))) < tuple(map(int, version.split("."))),
            "Expected an older stable release on the fork.")
    base = command("gh", "api", f"repos/{REPO}/commits/refs/tags/{tag}", "--jq", ".sha")
    require(re.fullmatch("[0-9a-f]{40}", base) and command("git", "rev-parse", tag + "^{commit}") == base,
            "Fetch the previous release tag and verify its commit before continuing.")
    return release, base


def previous(scratch, release):
    tag = release["tag_name"]
    filename = f"ExcelMcp-Antrakt-MCP-{tag[1:]}-win-x64.zip"
    (asset,) = [item for item in release["assets"] if item["name"] == filename]
    command("gh", "release", "download", tag, "--repo", REPO, "--pattern", filename, "--dir", scratch)
    archive = scratch / filename
    require("sha256:" + digest(archive) == asset["digest"], "Previous release digest mismatch.")
    return tag, unpack_package(archive, MCP, scratch / "baseline")


def require_clean_exit(case):
    require(all(case.get(name) is True for name in (
        "fixture_sessions_closed", "native_exit_confirmed", "host_exit_confirmed")),
        "Incomplete host or workbook cleanup.")
    host = case["host_cleanup"]
    code = host.get("owned_child_exit_code") if case.get("entry_point") == "cli" else host.get("exit_code")
    require(type(code) is int and code == 0 and not host.get("forced_termination") and not host["failures"],
            "Missing or abnormal host exit.")
    processes = case["native_processes"]
    require({p["role"] for p in processes} == {"worker", "excel"} and not case["native_ownership_failures"]
            and all(p["exit_confirmed"] is True and type(p["exit_code"]) is int and p["exit_code"] == 0
                    for p in processes), "Missing or abnormal native exit.")


def require_calculation(case, expected_hash):
    require(case.get("entry_point") == "mcp" and case.get("sha256") == expected_hash
            and all(case.get(key) is True for key in ("success", "baseline_passed", "changed_passed", "selective_passed",
                    "roundtrip_passed", "audit_hash_unchanged", "disposable_fixtures_removed")),
            "Incomplete calculation evidence.")
    require_clean_exit(case)


def compare_timings(baseline, candidate):
    require(set(baseline) == set(candidate) == METRICS, "An expected timing is missing.")
    for key in METRICS:
        old, new = baseline[key], candidate[key]
        require(0 < old < float("inf") and 0 < new < float("inf"), "Invalid sample time.")
        slack = 0.02 if key == "rectangle" else 0.1
        require(new <= max(old * 1.5, old + slack), f"Timing regression in {key}: {old:.3f}s to {new:.3f}s.")


def performance(evidence, exe):
    require(evidence["success"] is True and evidence["disposable_fixtures_removed"] is True and
            evidence["sha256"] == digest(exe) and len(evidence["samples"]) == 3, "Incomplete benchmark.")
    for sample in evidence["samples"]:
        require_clean_exit(sample)
        snapshots = sample["resources"]
        require(sample["operationsAfterWarmup"] == 205 and len(snapshots) == 6, "Missing resource samples.")
        for role in ("excel", "worker", "host"):
            first, final = snapshots[0][role], snapshots[-1][role]
            for metric, ceiling in (("totalHandles" if role == "excel" else "handles", 256),
                                    ("privateBytes", 128 * 1024 * 1024)):
                require(0 < final[metric] <= first[metric] + ceiling and first[metric] > 0,
                        f"Unexpected {role} {metric} growth or unavailable counter.")
    return evidence["medianSeconds"]


def navigation_excel(excel):
    require(sys.platform == "win32" and importlib.util.find_spec("win32gui") is not None,
            "Use the Windows test Python environment with pywin32 for isolated Excel navigation.")
    if excel is None:
        import winreg
        key = r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe"
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, key) as handle:
            excel = Path(winreg.QueryValueEx(handle, None)[0])
    require(excel.is_absolute() and excel.is_file() and excel.resolve().name.casefold() == "excel.exe",
            "Supply --excel with the absolute path to the installed EXCEL.EXE.")
    return excel.resolve(strict=True)


def isolated_navigation(evidence, excel):
    directory = evidence / "navigation"
    native = SCRIPTS / "native"
    print("Running isolated Excel navigation", flush=True)
    with (evidence / "navigation.log").open("x", encoding="utf-8") as log:
        subprocess.run([sys.executable, "-B", native / "isolated_excel_ui.py", "--excel", excel,
                        "--scenario", "navigation", "--directory", directory],
                       cwd=ROOT, check=True, stdout=log, stderr=subprocess.STDOUT)
        result = read(directory / "result.json")
        identity = read(directory / "identity.json")
        ready = result.get("workerReadiness", {})
        worker = result["worker"]
        require(result["scenario"] == "navigation" and result["passed"] is True
                and ready.get("privateDesktopVerified") is True and ready.get("excelIdentityVerified") is True
                and result["inputDesktopUnchanged"] is True and identity == result["excel"]
                and type(identity["processId"]) is int and identity["processId"] > 0
                and isinstance(identity["startedAtUtcFileTime"], str)
                and re.fullmatch(r"[1-9][0-9]*", identity["startedAtUtcFileTime"])
                and worker["nativeObservationPassed"] is True
                and all(part["primaryFailure"] is None and part["cleanupFailures"] == [] for part in (result, worker))
                and all(type(result[key]) is int and result[key] == 0 for key in ("workerExitCode", "excelExitCode")),
                "Incomplete isolated navigation, process identity or exit evidence.")
        subprocess.run([sys.executable, "-B", native / "verify_navigation_frame.py", "--directory", directory],
                       cwd=ROOT, check=True, stdout=log, stderr=subprocess.STDOUT)


def verify(packages, build, baseline, previous_tag, evidence, excel=None):
    isolated_navigation(evidence, navigation_excel(excel))

    def run(script, name, *args):
        path = evidence / (name + ".json")
        print(f"Running {name}", flush=True)
        with (evidence / (name + ".log")).open("x", encoding="utf-8") as log:
            subprocess.run([sys.executable, "-B", SCRIPTS / script, *args, "--report", path],
                           cwd=ROOT, check=True, stdout=log, stderr=subprocess.STDOUT)
        return read(path)

    mcp = packages["mcp"]
    protocol = run("fork_protocol_smoke.py", "protocol", "--exe", mcp, "--idle-seconds", "15")
    require(protocol["sha256"] == digest(mcp) and protocol["allPassed"] is True
            and protocol["controllerContinuity"] == "verified" and len(protocol["cases"]) == 3
            and all(case["passed"] and case["cleanup"]["exit_confirmed"] and not case["cleanup"]["forced_termination"]
                    for case in protocol["cases"]), "Incomplete protocol or controller evidence.")
    require_calculation(run("fork_calculation_smoke.py", "calculation", "--exe", mcp), digest(mcp))
    smoke = run("fork_packaged_excel_smoke.py", "native", "--mcp-exe", mcp, "--cli-exe", packages["cli"])
    require(smoke["success"] and smoke["binary_hashes_unchanged"] and smoke["disposable_fixtures_removed"]
            and sorted(case["entry_point"] for case in smoke["cases"]) == ["cli", "mcp"], "Incomplete native smoke.")
    checked = []
    for case in smoke["cases"]:
        role = case["entry_point"]
        require_clean_exit(case)
        require(all(case.get(key) is True for key in (
            "passed", "roundtrip_passed", "guarded_vba_and_typed_invoke", "form_button_shortcut_passed",
            "chart_controls_passed", "audit_hash_unchanged")), f"Incomplete {role} acceptance.")
        if role == "mcp":
            require(case.get("application_map_passed") is True and case.get("lost_reply_and_controller_isolation") is True
                    and case["tool_count"] == protocol["cases"][0]["toolCount"], "MCP continuity not proven.")
        (pkg,) = [p for p in build["packages"] if p["executable"] == packages[role].name]
        (binary,) = smoke["provenance"]["binaries"][role]
        require(binary["sha256"] == digest(packages[role]) == pkg["executableSHA256"], "Executable changed.")
        checked.append(dict(pkg, entryPoint=role, workbookRoundTrip=True, fixtureSessionsClosed=True,
                            nativeExitConfirmed=True, hostExitConfirmed=True, formButtonShortcut=True))
    old = performance(run("fork_release_performance.py", "baseline", "--exe", baseline), baseline)
    new = performance(run("fork_release_performance.py", "candidate", "--exe", mcp), mcp)
    compare_timings(old, new)
    return dict(packages=checked, bundle=build["bundle"],
                packagedProtocol=dict(allPassed=True, sha256=protocol["sha256"],
                                      cases=[dict(case=c["case"], passed=True, exitConfirmed=True)
                                             for c in protocol["cases"]]),
                packagedDesktopExcel=dict(success=True, fixturesRemoved=True, cases=checked),
                releaseGate=dict(passed=True, controllerIsolation=True, duplicateRejected=True, isolatedNavigation=True,
                                 calculationRoundtrip=True, applicationMap=True,
                                 previousTag=previous_tag, previousMcpSHA256=digest(baseline),
                                 samplesPerVersion=3, previousMedianSeconds=old, candidateMedianSeconds=new))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--packages", required=True, type=Path)
    mode = parser.add_mutually_exclusive_group(required=True)
    mode.add_argument("--prepare-review", type=Path, help="Create a private changelog checklist and exit")
    mode.add_argument("--review", type=Path, help="Completed changelog checklist")
    parser.add_argument("--evidence", type=Path)
    parser.add_argument("--excel", type=Path, help="Installed EXCEL.EXE for private desktop checks (default: HKLM App Paths)")
    args = parser.parse_args()
    if bool(args.review) != bool(args.evidence):
        parser.error("--review and --evidence must be used together")
    folder = args.packages.resolve(strict=True)
    for path in (args.prepare_review, args.review, args.evidence):
        if path and (path.resolve().is_relative_to(folder) or path.resolve().is_relative_to(ROOT)):
            parser.error("Keep review and evidence outside the checkout and package directory")
    build = read(folder / MANIFEST)
    version = check_source(build)
    hashes = inventory(folder, build)
    release, base = previous_release(version)
    review = notes.inventory(ROOT, base, build["sourceCommit"], release["tag_name"], version)
    if args.prepare_review:
        with args.prepare_review.open("x", encoding="utf-8") as stream:
            json.dump(review, stream, indent=2, ensure_ascii=False)
        print("Review created. Acceptance has not run.")
        return
    body, coverage = notes.render(review, args.review, URL)
    evidence = args.evidence.resolve()
    evidence.mkdir(parents=True, exist_ok=False)
    public_notes = evidence / "release-notes.md"
    public_notes.write_bytes(body)
    with tempfile.TemporaryDirectory(prefix="excelmcp-acceptance-") as work:
        packages = candidate(folder, build, hashes, Path(work))
        previous_tag, baseline = previous(Path(work), release)
        results = verify(packages, build, baseline, previous_tag, evidence, args.excel)
    check_source(build)
    latest, latest_base = previous_release(version)
    require((latest["id"], latest["tag_name"], latest_base) == (release["id"], previous_tag, base),
            "Previous release changed during acceptance.")
    require(public_notes.read_bytes() == body and notes.render(review, args.review, URL) == (body, coverage),
            "Release notes changed during acceptance.")
    results["releaseGate"]["changelog"] = coverage
    require(inventory(folder, build) == hashes, "Release assets changed during acceptance.")
    proof = dict(schemaVersion=1, version=version, sourceCommit=build["sourceCommit"], sourceTree=build["sourceTree"],
                 sourceDirty=False, sdkVersion=build["sdkVersion"], runtimeIdentifier=build["runtimeIdentifier"],
                 verifiedAtUtc=datetime.now(timezone.utc).isoformat(), buildManifestSHA256=hashes[MANIFEST],
                 limitations=["Unsigned Windows x64 packages.", "Synthetic local workload. Timings depend on the machine.",
                              "The lost-reply test discards a response at the client. It does not reconnect third-party clients."],
                 **results)
    with (folder / RECEIPT).open("x", encoding="utf-8") as stream:
        json.dump(proof, stream, indent=2, allow_nan=False)
        stream.write("\n")
    hashes[RECEIPT] = digest(folder / RECEIPT)
    (folder / "SHA256SUMS").write_text("".join(f"{sha}  {name}\n" for name, sha in sorted(hashes.items())),
                                       encoding="ascii", newline="\n")
    print(f"Verified fork {version} against {previous_tag}. No publication performed.")


if __name__ == "__main__":
    main()
