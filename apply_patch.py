#!/usr/bin/env python3
"""Apply (or revert) the word-mcp-live 1.6.22 fixes to an installed package.

Usage:
    python apply_patch.py              apply to the word_document_server package in this Python environment
    python apply_patch.py --check      only report what would happen
    python apply_patch.py --revert     restore the original files
    python apply_patch.py --target DIR use another word_document_server directory

Only two files are replaced. Each original is checked against the SHA-256 of
the file shipped in word-mcp-live 1.6.22, so the script refuses to touch any
other version. The originals are kept in <package>/.word-mcp-live-fixes-backup/.
Standard library only.
"""
import argparse
import hashlib
import json
import shutil
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
BACKUP_DIR = ".word-mcp-live-fixes-backup"


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def find_package(target: str | None) -> Path:
    if target:
        return Path(target).resolve()
    import importlib.util

    spec = importlib.util.find_spec("word_document_server")
    if spec is None or not spec.submodule_search_locations:
        sys.exit("word_document_server is not installed in this Python environment. "
                 "Install it with: pip install word-mcp-live==1.6.22 (or pass --target).")
    return Path(list(spec.submodule_search_locations)[0]).resolve()


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--target", help="path to the word_document_server directory")
    parser.add_argument("--check", action="store_true", help="report only, change nothing")
    parser.add_argument("--revert", action="store_true", help="restore the original files")
    args = parser.parse_args()

    hashes = json.loads((HERE / "patches" / "hashes.json").read_text())
    original, patched = hashes["original_sha256"], hashes["patched_sha256"]
    package = find_package(args.target)
    backup = package / BACKUP_DIR
    print(f"package: {package}")

    if args.revert:
        if not backup.is_dir():
            sys.exit("No backup found, nothing to revert.")
        for rel in original:
            saved = backup / rel
            if args.check:
                print(f"would restore {rel}")
            else:
                shutil.copy2(saved, package / rel)
                print(f"restored {rel}")
        if not args.check:
            shutil.rmtree(backup)
        return 0

    states = {}
    for rel in original:
        current = package / rel
        if not current.is_file():
            sys.exit(f"{rel} not found in {package}: this is not word-mcp-live 1.6.22.")
        digest = sha256(current)
        if digest == patched[rel]:
            states[rel] = "already patched"
        elif digest == original[rel]:
            states[rel] = "original"
        else:
            sys.exit(f"{rel} does not match word-mcp-live 1.6.22 (unknown version or already modified). "
                     "Nothing was changed. Install word-mcp-live==1.6.22 first.")

    for rel, state in states.items():
        print(f"{rel}: {state}")
    if args.check:
        return 0

    for rel, state in states.items():
        if state != "original":
            continue
        saved = backup / rel
        saved.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(package / rel, saved)
        shutil.copy2(HERE / "patched" / rel, package / rel)
        for cache in (package / rel).parent.glob("__pycache__"):
            shutil.rmtree(cache, ignore_errors=True)
        print(f"patched {rel}")
    print("Done. Restart your MCP client so it loads the new code.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
