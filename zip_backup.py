import os
import zipfile
from datetime import datetime
import subprocess
import argparse

ROOT = os.path.dirname(os.path.abspath(__file__))

EXCLUDE_DIRS = {'.git', '.venv', 'venv', 'ENV', 'env', '__pycache__', 'build', 'dist', '.idea', '.vscode', 'backup', 'backups'}
EXCLUDE_EXTS = {'.pyc', '.pyo', '.pyd', '.so'}

def get_short_hash():
    try:
        r = subprocess.run(["git", "rev-parse", "--short", "HEAD"], capture_output=True, text=True, check=True, cwd=ROOT)
        return r.stdout.strip()
    except Exception:
        return "nohash"

def should_exclude(rel_path: str) -> bool:
    parts = rel_path.split(os.sep)
    for p in parts:
        if p in EXCLUDE_DIRS:
            return True
    _, ext = os.path.splitext(rel_path)
    if ext.lower() in EXCLUDE_EXTS:
        return True
    return False

def make_zip(outdir: str, prefix: str = "backup") -> str:
    os.makedirs(outdir, exist_ok=True)
    ts = datetime.now().strftime('%Y-%m-%d_%H-%M-%S')
    sha = get_short_hash()
    proj = os.path.basename(ROOT)
    zip_name = f"{prefix}_{proj}_{ts}_{sha}.zip"
    zip_path = os.path.join(outdir, zip_name)

    with zipfile.ZipFile(zip_path, 'w', compression=zipfile.ZIP_DEFLATED) as zf:
        for folder, dirs, files in os.walk(ROOT):
            rel_folder = os.path.relpath(folder, ROOT)
            if rel_folder == '.':
                rel_folder = ''
            # Prune excluded dirs in-place to speed up walk
            dirs[:] = [d for d in dirs if os.path.join(rel_folder, d).split(os.sep)[-1] not in EXCLUDE_DIRS]
            for fname in files:
                rel_file = os.path.join(rel_folder, fname) if rel_folder else fname
                if should_exclude(rel_file):
                    continue
                abs_file = os.path.join(ROOT, rel_file)
                zf.write(abs_file, arcname=rel_file)
    return zip_path

def main():
    parser = argparse.ArgumentParser(description="Create a timestamped zip snapshot of the project.")
    parser.add_argument('--outdir', default=os.path.join(ROOT, 'backup'), help="Output directory for zip files (default: ./backup)")
    parser.add_argument('--prefix', default='backup', help="Filename prefix (default: 'backup')")
    args = parser.parse_args()

    path = make_zip(args.outdir, args.prefix)
    print(f"Created backup archive: {path}")

if __name__ == '__main__':
    main()
