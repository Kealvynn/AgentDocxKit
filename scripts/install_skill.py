"""Install the tracked Skill from a Git checkout alongside the matching CLI."""

import subprocess
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from uuid import uuid4

ROOT = Path(__file__).resolve().parents[1]
NAME = "agentdocxkit"


def install(parent: Path) -> Path | None:
    source = ROOT / "skills" / NAME
    files = subprocess.check_output(["git", "ls-files", "-z", "--", "."], cwd=source).decode("utf8").split("\0")
    if "SKILL.md" not in files:
        raise ValueError("Missing tracked SKILL.md")
    parent.mkdir(parents=True, exist_ok=True)
    target = parent / NAME
    if target.is_symlink() or target.is_junction() or (target.exists() and not target.is_dir()):
        raise ValueError(f"Unsafe Skill destination: {target}")
    backup = None
    with TemporaryDirectory(dir=parent.parent) as folder:
        stage = Path(folder) / NAME
        for name in filter(None, files):
            path = source / name
            if path.is_symlink() or not path.resolve().is_relative_to(source.resolve()):
                raise ValueError(f"Unsafe Skill source: {path}")
            output = stage / name
            output.parent.mkdir(parents=True, exist_ok=True)
            output.write_bytes(path.read_bytes())
        if target.exists():
            backup = parent.parent / "skill-backups" / f"{NAME}-{uuid4().hex}"
            backup.parent.mkdir(exist_ok=True)
            target.rename(backup)
            print("Backup:", backup)
        try:
            stage.rename(target)
        except BaseException:
            if backup:
                backup.rename(target)
            raise
    return backup


def main():
    version = run_path(str(ROOT / "src" / NAME / "__init__.py"))["__version__"]
    cli = subprocess.check_output([NAME, "--version"], text=True).strip()
    if cli != f"{NAME} {version}":
        raise SystemExit(f"Expected {NAME} {version}, found {cli}")
    install(Path.home() / ".agents" / "skills")
    print("Installed Skill for", cli)


if __name__ == "__main__":
    main()
