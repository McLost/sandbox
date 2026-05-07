#!/usr/bin/env python3
from __future__ import annotations

import argparse
import os
import subprocess
from pathlib import Path
from datetime import datetime
from typing import List

ENV = os.environ.copy()
for k in ("GIT_DIR", "GIT_WORK_TREE", "GIT_INDEX_FILE"):
    ENV.pop(k, None)


def run(cmd: List[str], cwd: Path, check: bool = True) -> subprocess.CompletedProcess:
    print(f"$ {' '.join(cmd)} (cwd={cwd})")
    return subprocess.run(cmd, cwd=str(cwd), check=check, capture_output=True, text=True, env=ENV)


def remote_exists(cwd: Path, name: str = "origin") -> bool:
    try:
        r = run(["git", "remote"], cwd)
        return name in (r.stdout.split())
    except Exception:
        return False


def current_branch(cwd: Path) -> str:
    try:
        r = run(["git", "rev-parse", "--abbrev-ref", "HEAD"], cwd)
        b = r.stdout.strip()
        return b if b and b != "HEAD" else "main"
    except Exception:
        return "main"


def create_and_push_tag(cwd: Path, prefix: str) -> None:
    ts = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    tag = f"{prefix}{ts}"
    try:
        run(["git", "tag", tag], cwd)
        if remote_exists(cwd, "origin"):
            run(["git", "push", "origin", tag], cwd)
            print(f"Tag '{tag}' created and pushed.")
        else:
            print(f"Tag '{tag}' created locally (no 'origin' remote).")
    except subprocess.CalledProcessError as e:
        print((e.stderr or e.stdout or "").strip())


def main() -> int:
    parser = argparse.ArgumentParser(description="Backup project to GitHub (stage, commit, push, optional tag)")
    parser.add_argument("--remote", default="origin", help="Remote name (default: origin)")
    parser.add_argument("--branch", default=None, help="Branch to push (default: current branch or 'main')")
    parser.add_argument("--message", default=None, help="Commit message (default: 'Auto backup: <timestamp>')")
    parser.add_argument("--no-allow-empty", action="store_true", help="Do not use --allow-empty commits")
    parser.add_argument("--tag", action="store_true", help="Also create and push a timestamped tag")
    parser.add_argument("--tag-prefix", default="backup-", help="Tag prefix (default: 'backup-')")
    args = parser.parse_args()

    # Project root is parent of tools/ directory
    project_root = Path(__file__).resolve().parents[1]
    print(f"Project root: {project_root}")
    if not (project_root / ".git").exists():
        print("ERROR: .git not found at project root. Initialize with 'git init' and add remote 'origin'.")
        return 2

    # Determine branch
    branch = args.branch or current_branch(project_root)
    print(f"Using branch: {branch}")

    # Commit message
    if args.message:
        commit_message = args.message
    else:
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        commit_message = f"Auto backup: {timestamp}"
    print(f"Commit message: {commit_message}")

    # Stage
    try:
        stage = run(["git", "add", "-A"], project_root)
        if stage.stdout:
            print(stage.stdout)
        if stage.stderr:
            print(stage.stderr)
    except subprocess.CalledProcessError as e:
        print(e.stderr or e.stdout)
        print("ERROR: git add failed.")
        return 4

    # Commit
    commit_cmd = ["git", "commit", "-m", commit_message]
    if not args.no_allow_empty:
        commit_cmd.insert(2, "--allow-empty")
    try:
        cm = run(commit_cmd, project_root)
        print(cm.stdout)
        if cm.stderr:
            print(cm.stderr)
    except subprocess.CalledProcessError as e:
        msg = (e.stderr or e.stdout or "").strip()
        if "nothing to commit" in msg.lower():
            print("No changes to commit; proceeding to push…")
        else:
            print(msg)
            print("Proceeding to push anyway…")

    # Push
    try:
        print(f"Pushing to {args.remote}/{branch}…")
        p = run(["git", "push", args.remote, branch], project_root)
        print(p.stdout)
        if p.stderr:
            print(p.stderr)
    except subprocess.CalledProcessError as e:
        msg = (e.stderr or e.stdout or "").strip()
        print(msg)
        print("Retrying with upstream set (-u)…")
        p2 = run(["git", "push", "-u", args.remote, branch], project_root)
        print(p2.stdout)
        if p2.stderr:
            print(p2.stderr)

    # Tag if requested
    if args.tag:
        create_and_push_tag(project_root, args.tag_prefix)

    print("Backup complete.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
