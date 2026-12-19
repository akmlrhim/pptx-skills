"""Install the pptx skill and OpenCode command into a project."""

import argparse
from pathlib import Path
from shutil import copy2
import subprocess
import sys


SOURCE = Path(__file__).resolve().parent


def install(root, force=False):
    if not root.is_dir():
        raise SystemExit(f"Choose an existing project directory: {root}")
    skill = SOURCE / "skills/pptx"
    if not (skill / "SKILL.md").is_file():
        raise SystemExit("Missing skills/pptx/SKILL.md. Download the complete repository.")
    destination = root / ".agents/skills/pptx"
    files = {SOURCE / "commands/pptx.md": root / ".opencode/commands/pptx.md"}
    for source in skill.rglob("*"):
        if source.is_file() and "__pycache__" not in source.parts and source.suffix != ".pyc":
            files[source] = destination / source.relative_to(skill)

    # Check the entire installation before changing any local files.
    for source, target in files.items():
        if target.resolve() != target:
            raise SystemExit(f"Unsafe installation path: {target}")
        if not force and target.exists() and target.read_bytes() != source.read_bytes():
            raise SystemExit(f"Local file differs: {target}. Back it up before running with --force.")
    for source, target in files.items():
        target.parent.mkdir(parents=True, exist_ok=True)
        copy2(source, target)
    return destination


def setup(root, skill):
    env = root / ".agents/venvs/pptx"
    if env.resolve() != env or (env.exists() and not (env / "pyvenv.cfg").is_file()):
        raise SystemExit(f"Cannot use this path for the pptx environment: {env}")
    if not env.exists():
        subprocess.run([sys.executable, "-I", "-m", "venv", env], check=True)
        if not (env / ".gitignore").exists():
            (env / ".gitignore").write_text("*\n", encoding="utf-8")
    python = env / ("Scripts/python.exe" if sys.platform == "win32" else "bin/python")
    subprocess.run([python, "-I", "-m", "pip", "install", "-r", skill / "requirements.txt"], check=True)
    subprocess.run([python, "-B", skill / "scripts/build.py", skill / "examples/waterline.json", "--check"], check=True)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--target", type=Path, default=Path.cwd(), help="Project directory (default: working directory)")
    parser.add_argument("--setup", action="store_true", help="Install isolated dependencies and validate the sample deck")
    parser.add_argument("--force", action="store_true", help="Replace modified local copies of bundled files")
    args = parser.parse_args()
    if sys.version_info < (3, 10):
        parser.exit(1, "The pptx skill requires Python 3.10 or later.\n")
    root = args.target.expanduser().resolve()
    try:
        installed = install(root, args.force)
    except OSError as exc:
        parser.exit(1, f"Installation failed: {exc}\n")
    if args.setup:
        try:
            setup(root, installed)
        except (OSError, subprocess.CalledProcessError) as exc:
            parser.exit(1, f"Files copied to {root}, but setup failed. Fix the error and rerun the installer with --setup.\n{exc}\n")
    print(f"Installed the pptx skill and /pptx command in {root}")
