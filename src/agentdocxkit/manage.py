"""Standalone Windows deployment helper. Run with Python outside the managed tool."""

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tomllib
from dataclasses import dataclass
from hashlib import sha256
from pathlib import Path, PureWindowsPath
from tempfile import TemporaryDirectory
from uuid import uuid4
from zipfile import ZIP_DEFLATED, ZIP_STORED, BadZipFile, ZipFile
from zlib import error as ZlibError

NAME = "agentdocxkit"


def run(*args: str | Path) -> str:
    command, *rest = args
    if command in ("uv", "gh"):
        binary = shutil.which(str(command))
        if not binary:
            raise ValueError(f"Missing tool: {command}")
        command = Path(binary).resolve()
        print(f"Using {command}", file=sys.stderr)
    return subprocess.check_output([command, *rest], encoding="utf8").strip()


def safe(path: Path) -> None:
    if path.is_symlink() or path.is_junction():
        raise ValueError(f"Linked path: {path}")


def digest(root: Path) -> str:
    safe(root)
    if root.is_file():
        return sha256(root.read_bytes()).hexdigest()
    if not root.is_dir():
        raise ValueError(f"Missing: {root}")
    result = sha256()
    for item in sorted(root.rglob("*"), key=lambda f: f.as_posix()):
        safe(item)
        if item.is_file() and not (item.suffix == ".pyc" and item.parent.name == "__pycache__"):
            result.update((item.relative_to(root).as_posix() + digest(item)).encode())
    return result.hexdigest()


def unpack(wheel: Path, target: Path) -> str:
    match = re.fullmatch(r"agentdocxkit-(\d+\.\d+\.\d+)-py3-none-any\.whl", wheel.name)
    if not match:
        raise ValueError(wheel.name)
    prefix = "agentdocxkit/_skill/"
    files: set[str] = set()
    directories: set[str] = set()
    with ZipFile(wheel) as archive:
        entries = archive.infolist()
        if len(entries) > 4096 or sum(i.file_size for i in entries) > 128 * 1024**2:
            raise ValueError("Wheel exceeds deployment limits")
        for info in entries:
            name = info.filename.removesuffix("/")
            parts = name.split("/")
            key = name.casefold()
            parents = {p.as_posix().casefold() for p in PureWindowsPath(name).parents}
            if (
                info.orig_filename != info.filename
                or info.flag_bits & 0x61
                or info.compress_type not in (ZIP_STORED, ZIP_DEFLATED)
                or info.external_attr >> 28 not in (0, 4 if info.is_dir() else 8)
                or info.file_size > 32 * 1024**2
                or re.search(r'[\\:<>"|?*\x00-\x1f]', name)
                or any(not part or part.endswith((" ", ".")) or PureWindowsPath(part).is_reserved() for part in parts)
                or key in files
                or parents & files
                or (not info.is_dir() and key in directories)
            ):
                raise ValueError(f"Invalid wheel entry: {name}")
            directories.update(parents)
            (directories if info.is_dir() else files).add(key)
        for info in entries:
            if info.is_dir():
                continue
            if info.filename.startswith(prefix):
                path = target / info.filename.removeprefix(prefix)
            elif info.filename == "agentdocxkit/manage.py":
                path = target.parent / "manage.py"
            else:
                continue
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(archive.read(info))
    version = match[1]
    if f"AgentDocxKit {version}+" not in (target / "SKILL.md").read_text("utf8"):
        raise ValueError("Skill version mismatch")
    return version


def download(version: str, folder: Path) -> Path:
    if not re.fullmatch(r"\d+\.\d+\.\d+", version):
        raise ValueError(version)
    repo = "Kealvynn/AgentDocxKit"
    release = json.loads(run("gh", "api", f"repos/{repo}/releases/tags/v{version}"))
    if release["draft"] or release["prerelease"] or release["tag_name"] != "v" + version:
        raise ValueError(version)
    wheel = folder / f"agentdocxkit-{version}-py3-none-any.whl"
    (asset,) = [a for a in release["assets"] if a["name"] == wheel.name]
    run("gh", "release", "download", "v" + version, "--repo", repo, "--pattern", wheel.name, "--dir", folder)
    if asset["digest"] != "sha256:" + digest(wheel):
        raise ValueError("Release digest mismatch")
    return wheel


def write(path: Path, data: dict) -> None:
    temp = path.with_suffix(".tmp")
    safe(temp)
    temp.write_text(json.dumps(data), encoding="utf8")
    temp.replace(path)


@dataclass(frozen=True)
class Installation:
    wheel: Path
    skill: Path
    version: str


class Deployment:
    def __init__(self, home: Path):
        self.root = home / NAME
        self.state = self.root / "state.json"
        self.paths = [
            Path(run("uv", "tool", "dir")) / NAME,
            Path(run("uv", "tool", "dir", "--bin")) / (NAME + ".exe"),
            home / "skills" / NAME,
        ]
        for p in [home, self.root, self.state, *self.paths]:
            safe(p.parent)
            safe(p)
        self.data = json.loads(self.state.read_text("utf8")) if self.state.exists() else {}
        if self.data and self.data["paths"] != list(map(str, self.paths)):
            raise ValueError("uv paths changed")

    def current(self) -> dict:
        env, exe, skill = self.paths
        if not any(p.exists() for p in self.paths):
            return {}
        receipt = tomllib.loads((env / "uv-receipt.toml").read_text("utf8"))["tool"]
        (entry,) = receipt["entrypoints"]
        if (
            Path(entry["install-path"]) != exe
            or receipt["requirements"][0].get("editable")
            or digest(exe) != digest(env / "Scripts" / exe.name)
        ):
            raise ValueError("Unknown CLI installation")
        version = run(exe, "--version").removeprefix(NAME + " ")
        return {"version": version, "hashes": [digest(p) for p in self.paths]}

    def backup(self, key: str) -> list[Path]:
        if not re.fullmatch("[a-f0-9]{32}", key):
            raise ValueError(key)
        return [((p.parent if i != 2 else self.root) / f".adk-{key}-{i}") for i, p in enumerate(self.paths)]

    def recover(self) -> None:
        tx = self.data["pending"]
        for i, (p, b) in reversed(list(enumerate(zip(self.paths, self.backup(tx["key"]), strict=True)))):
            safe(b)
            if tx["old"] and not b.exists():
                continue
            if p.exists():
                safe(p)
                if tx["restore"]:
                    p.rename(self.backup(tx["restore"])[i])
                else:
                    if p.is_dir():
                        shutil.rmtree(p)
                    else:
                        p.unlink()
            if b.exists():
                b.rename(p)
        if self.current() != tx["old"]:
            raise ValueError("Recovery verification failed")
        self.data.pop("pending")
        write(self.state, self.data)

    def apply(self, old: dict, source: str, stage: Path) -> None:
        skill = stage / "skill"
        if source.endswith(".whl"):
            local = Path(source).resolve(strict=True)
            wheel = stage / local.name
            shutil.copyfile(local, wheel)
        else:
            wheel = download(source, stage)
        version = unpack(wheel, skill)
        if old.get("version") == version:
            if self.data.get("wheel") == digest(wheel):
                return
            raise ValueError("Same version with different content")
        run("uv", "venv", "--python", sys.executable, stage / "probe")
        python = stage / "probe/Scripts/python.exe"
        run("uv", "pip", "install", "--python", python, wheel)
        if run(python, "-I", "-m", NAME, "--version") != f"{NAME} {version}":
            raise ValueError(version)
        saved = self.root / digest(wheel)
        safe(saved)
        saved.mkdir(exist_ok=True)
        target = saved / wheel.name
        safe(target)
        wheel.replace(target)

        helper = self.root / "manage.py"
        if helper.exists() and not self.data and helper.read_bytes() != Path(__file__).read_bytes():
            raise ValueError(f"Unmanaged file: {helper}")
        if Path(__file__).resolve() != helper.resolve():
            safe(helper)
            copy = stage / "manage.py"
            shutil.copyfile(__file__, copy)
            copy.replace(helper)
        self.switch(old, Installation(target, skill, version))

    def switch(self, old: dict, install: Installation | None = None) -> None:
        """Commit a preflighted installation or restore the previous snapshot."""
        previous = self.data.get("previous") or {}
        old_wheel = self.data.get("wheel")
        restore = ""
        if install is None:
            if not previous:
                raise ValueError("No previous installation")
            restore = previous["key"]
            if [digest(p) for p in self.backup(restore)] != previous["info"]["hashes"]:
                raise ValueError("Backup changed")
        if self.current() != old:
            raise ValueError("Installation changed during preflight")
        key = uuid4().hex
        self.data.update(paths=list(map(str, self.paths)), pending=dict(key=key, old=old, restore=restore))
        write(self.state, self.data)
        try:
            if old:
                for p, b in zip(self.paths, self.backup(key), strict=True):
                    p.rename(b)
            if install:
                run("uv", "tool", "install", "--python", sys.executable, install.wheel)
                shutil.copytree(install.skill, self.paths[2])
                new = self.current()
                if new["version"] != install.version or new["hashes"][2] != digest(install.skill):
                    raise ValueError("Install mismatch")
            else:
                for b, p in zip(self.backup(restore), self.paths, strict=True):
                    b.rename(p)
                new = self.current()
                if new != previous["info"]:
                    raise ValueError("Rollback mismatch")
            run(self.paths[1], "check", self.paths[2] / "assets/starter/report.toml")
            result = dict(
                paths=self.data["paths"],
                current=new,
                wheel=digest(install.wheel) if install else previous["wheel"],
                previous=dict(key=key, info=old, wheel=old_wheel) if old else None,
            )
            write(self.state, result)
        except BaseException:
            self.recover()
            raise
        self.data = result
        if previous and install:
            # Never discard a snapshot changed outside this manager.
            if [digest(p) for p in self.backup(previous["key"])] != previous["info"]["hashes"]:
                print("Previous snapshot changed; retaining its files", file=sys.stderr)
                return
            for b in self.backup(previous["key"]):
                safe(b)
                if b.is_dir():
                    shutil.rmtree(b)
                else:
                    b.unlink()
            expired = previous.get("wheel")
            if expired and expired not in (result["wheel"], old_wheel) and re.fullmatch("[0-9a-f]{64}", expired):
                cache = self.root / expired
                safe(cache)
                for item in cache.glob("*.whl"):
                    if digest(item) == expired:
                        item.unlink()
        print("Installed", new["version"])


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="agentdocxkit manage")
    choices = parser.add_subparsers(dest="action", required=True)
    choices.add_parser("status")
    choices.add_parser("rollback")
    choices.add_parser("recover")
    apply = choices.add_parser("apply")
    apply.add_argument("source", help="trusted wheel path or GitHub version")
    args = parser.parse_args(argv)
    try:
        if sys.platform != "win32":
            raise ValueError("Windows required")
        import msvcrt

        home = Path(os.getenv("AGENTDOCXKIT_HOME", str(Path.home() / ".agents")))
        if not home.is_absolute() or ".." in home.parts:
            raise ValueError("AGENTDOCXKIT_HOME must be an absolute path")
        root = home / NAME
        safe(home)
        safe(root)
        if args.action == "status":
            app = Deployment(home)
            print(
                "Targets:",
                *app.paths,
                "PATH:",
                shutil.which(NAME),
                "Previous:",
                (app.data.get("previous") or {}).get("info", {}).get("version"),
            )
            if "pending" in app.data:
                raise ValueError("Pending recovery")
            if app.paths[1].exists() and not app.paths[2].exists():
                raise ValueError("CLI only")
            actual = app.current()
            print(actual.get("version", "Absent"), "managed" if "current" in app.data else "unmanaged")
            if actual and Path(shutil.which(NAME) or "") != app.paths[1]:
                print("Warning: PATH does not select the managed CLI")
            if actual != app.data.get("current", {}):
                raise ValueError("Unmanaged installation or file drift")
            return 0
        root.mkdir(parents=True, exist_ok=True)
        safe(root / "lock")
        with (root / "lock").open("a+b") as lock:
            lock.seek(0)
            msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
            app = Deployment(home)
            if Path(sys.executable).is_relative_to(app.paths[0]):
                raise ValueError(
                    "Use external Python: python ~/.agents/agentdocxkit/manage.py apply <wheel> or rollback"
                )
            if "pending" in app.data:
                app.recover()
            if args.action == "recover":
                return 0
            old = app.current()
            if old != app.data.get("current", {}):
                raise ValueError("Unmanaged installation or file drift")
            if args.action == "apply":
                with TemporaryDirectory(dir=root) as temp:
                    app.apply(old, args.source, Path(temp))
            else:
                app.switch(old)
        return 0
    except (BadZipFile, ZlibError, OSError, ValueError, KeyError, subprocess.CalledProcessError) as e:
        print(e, file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
