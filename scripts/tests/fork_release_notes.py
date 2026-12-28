"""Build the portable fork's public change list from a private review of the tagged range."""

import hashlib
import json
from pathlib import Path
import re
import subprocess


PINS = {"global.json", "Directory.Packages.props", "package.json", "package-lock.json",
        "packages.lock.json", "pyproject.toml", "uv.lock", "requirements.txt"}


def inventory(root, base, head, tag, version):
    def git(*args):
        return subprocess.check_output(["git", *args], cwd=root).decode("utf-8").rstrip("\n")

    if git("rev-parse", "--is-shallow-repository") != "false":
        raise ValueError("Fetch full history before reviewing a release.")
    if base == head or git("merge-base", base, head) != base:
        raise ValueError("Expected new commits descended from the previous release.")
    span = f"{base}..{head}"
    items = []

    def add(key, description):
        items.append(dict(key=key, description=description, note="", omit=""))

    # Include merges. Conflict resolutions can introduce changes absent from either parent.
    for line in git("log", "--no-show-signature", "--no-notes", "--no-color", "--reverse",
                    "--format=%H %s", span).split("\n"):
        commit, _, subject = line.partition(" ")
        add(commit, subject)
    # A fragment can be added and consumed between releases, leaving no net diff.
    history = ("log", "--full-history", "--diff-merges=first-parent", "--no-renames",
               "--no-show-signature", "--no-notes", "--no-color", "--no-ext-diff")
    for name in sorted(set(git(*history, "--format=", "--name-only", "-z", span).split("\0"))):
        if name.startswith(".changeset/") and name.endswith(".md") and name != ".changeset/README.md":
            add(name, git(*history, "--format=%H", "-p", span, "--", ":(literal)" + name))
        elif Path(name).name in PINS:
            add(name, "Check the before and after pins and which packages use them.")
    return dict(previousTag=tag, previousCommit=base, sourceCommit=head, version=version, items=items)


def unique(pairs):
    obj = {}
    for key, value in pairs:
        if key in obj:
            raise ValueError("Duplicate JSON field in release review.")
        obj[key] = value
    return obj


def render(expected, path, url):
    review = json.loads(path.read_bytes(), object_pairs_hook=unique)
    if not isinstance(review, dict) or not isinstance(review.get("items"), list):
        raise ValueError("Expected a release review with an items array.")
    expected_items = {item["key"]: item["description"] for item in expected["items"]}
    if {**review, "items": []} != {**expected, "items": []}:
        raise ValueError("Release review belongs to a different version or source range.")
    notes = []
    skipped = 0
    for item in review["items"]:
        if not isinstance(item, dict) or set(item) != {"key", "description", "note", "omit"} or not all(
                isinstance(value, str) for value in item.values()):
            raise ValueError("Unexpected release review fields.")
        key = item["key"]
        if expected_items.pop(key, None) != item["description"]:
            raise ValueError(f"Unknown, duplicate or changed review item: {key}")
        note, omit = item["note"].strip(), item["omit"].strip()
        if bool(note) == bool(omit) or (note or omit).casefold() in {"todo", "tbd", "n/a", "skip", "-"}:
            raise ValueError(f"Provide a public note or an explicit reason for omission: {key}")
        if omit:
            skipped += 1
        elif len(note.splitlines()) != 1 or "<!--" in note:
            raise ValueError(f"Use one visible Markdown bullet per note: {key}")
        elif note not in notes:
            notes.append(note)
    if expected_items:
        raise ValueError("Unreviewed release items: " + ", ".join(expected_items))
    if not notes:
        raise ValueError("Release has no public changes.")
    tag = expected["previousTag"]
    version = expected["version"]
    title = f"## Changes in {version} since {tag}"
    compare = f"[Compare the source]({url}/compare/{tag}...v{version})"
    body = title + "\n\n" + "".join(f"- {note}\n" for note in notes) + "\n" + compare + "\n"
    data = body.encode("utf-8")
    return data, dict(previousCommit=expected["previousCommit"], reviewedItems=len(review["items"]),
                      omittedItems=skipped, publicBullets=len(notes), notesSHA256=hashlib.sha256(data).hexdigest())
