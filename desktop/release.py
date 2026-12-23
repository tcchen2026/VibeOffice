#!/usr/bin/env python3
"""Publish one complete desktop release from a new GitHub draft."""
# Derived from r86 script/release.py (Apache License 2.0).
import hashlib
import json
import os
from pathlib import Path
import subprocess


ROOT = Path(__file__).resolve().parents[1]
PACKAGES = {
    "VibeOffice-Windows-x64.zip": "WINDOWS_SHA256",
    "VibeOffice-Linux-x86_64.AppImage": "LINUX_X64_SHA256",
    "VibeOffice-Linux-arm64.AppImage": "LINUX_ARM64_SHA256",
    "VibeOffice-macOS.dmg": "DMG_SHA256",
}


def downloads(folder):
    if {path.name for path in folder.iterdir()} != PACKAGES.keys():
        raise ValueError("Expected exactly the four desktop downloads")
    expected = {}
    for name, key in PACKAGES.items():
        path = folder / name
        if path.is_symlink() or not path.is_file() or not path.stat().st_size:
            raise ValueError(f"Invalid release package: {name}")
        with path.open("rb") as src:
            digest = hashlib.file_digest(src, "sha256").hexdigest()
        if digest != os.environ[key]:
            raise ValueError(f"Package changed after the build: {name}")
        expected[name] = (path.stat().st_size, "sha256:" + digest)
    return expected


def check_draft(draft, tag, commit, pre, expected):
    if (not draft["draft"] or draft["tag_name"] != tag or draft["target_commitish"] != commit
            or draft["prerelease"] != pre):
        raise ValueError("The release no longer matches the requested draft")
    assets = draft["assets"]
    uploaded = {a["name"]: (a["size"], a.get("digest")) for a in assets if a["state"] == "uploaded"}
    if len(assets) != len(expected) or uploaded != expected:
        raise ValueError("The uploaded assets differ from the verified build. Inspect the draft.")


def gh(*args, body=None):
    return subprocess.check_output(
        ["gh", *args], cwd=ROOT, text=True, input=json.dumps(body) if body is not None else None
    ).strip()


def main():
    mode = os.environ["MODE"]
    if mode not in ("release", "prerelease"):
        raise ValueError("Only release and prerelease can publish")
    pre = mode == "prerelease"
    commit = os.environ["GITHUB_SHA"]
    head = subprocess.check_output(["git", "rev-parse", "HEAD"], cwd=ROOT, text=True).strip()
    if head != commit:
        raise ValueError("The checkout does not match the release commit")
    tag = subprocess.check_output(["tools/current-tree-version.sh"], cwd=ROOT, text=True).strip()
    folder = ROOT / "tmp/release"
    expected = downloads(folder)
    repo = "repos/" + os.environ["GH_REPO"]
    # A draft can exist without a tag, and a tag without a release.
    refs = gh("api", f"{repo}/git/matching-refs/tags/{tag}", "--jq", ".[].ref")
    releases = gh("api", f"{repo}/releases?per_page=100", "--paginate", "--jq", ".[].tag_name")
    if "refs/tags/" + tag in refs.splitlines() or tag in releases.splitlines():
        raise ValueError(f"Tag or release {tag} already exists. Inspect it before retrying.")

    draft = json.loads(gh("api", f"{repo}/releases", "--method", "POST", "--input", "-", body={
        "tag_name": tag, "target_commitish": commit, "name": "VibeOffice " + tag,
        "draft": True, "prerelease": pre, "body": (ROOT / "desktop/release-notes.md").read_text(),
    }))
    endpoint = f"{repo}/releases/{draft['id']}"
    gh("release", "upload", tag, *(str(folder / name) for name in expected))
    check_draft(json.loads(gh("api", endpoint)), tag, commit, pre, expected)
    print(gh("api", endpoint, "--method", "PATCH", "--input", "-", "--jq", ".html_url",
             body={"draft": False, "make_latest": "false" if pre else "true"}))


if __name__ == "__main__":
    main()
