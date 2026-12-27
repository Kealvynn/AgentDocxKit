"""Standalone Windows deployment helper. Run with Python outside the managed tool."""

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tomllib
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
from uuid import uuid4
from zipfile import BadZipFile, ZipFile

NAME = "agentdocxkit"
LEGACY = "d01385c860beb8afec16ae73025c4f57984442807d20b1ca383340d536ab0332"


def run(*args: str | Path) -> str:
    return subprocess.check_output(args, encoding="utf8").strip()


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
    seen = set()
    with ZipFile(wheel) as archive:
        for info in archive.infolist():
            name = info.filename
            if (
                name.casefold() in seen
                or any(part in ("", ".", "..") or part.endswith((" ", ".")) for part in name.split("/"))
                or "\\" in name
                or ":" in name
                or info.external_attr >> 28 == 10
            ):
                raise ValueError(name)
            seen.add(name.casefold())
            if name.startswith(prefix):
                path = target / name.removeprefix(prefix)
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

    def switch(self, old: dict, wheel: Path | None, skill: Path, version: str) -> None:
        previous = self.data.get("previous") or {}
        restore = ""
        if not wheel:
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
            if wheel:
                run("uv", "tool", "install", "--python", sys.executable, wheel)
                shutil.copytree(skill, self.paths[2])
            else:
                for b, p in zip(self.backup(restore), self.paths, strict=True):
                    b.rename(p)
            new = self.current()
            if wheel:
                if new["version"] != version or new["hashes"][2] != digest(skill):
                    raise ValueError("Install mismatch")
            elif new != previous["info"]:
                raise ValueError("Rollback mismatch")
            run(self.paths[1], "check", self.paths[2] / "assets/starter/report.toml")
            result = dict(
                paths=self.data["paths"],
                current=new,
                wheel=digest(wheel) if wheel else previous.get("wheel"),
                previous=dict(key=key, info=old, wheel=self.data.get("wheel")) if old else None,
            )
            write(self.state, result)
        except BaseException:
            self.recover()
            raise
        if previous and not restore:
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
            if (
                expired
                and expired not in (result["wheel"], self.data.get("wheel"))
                and re.fullmatch("[0-9a-f]{64}", expired)
            ):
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

        home = Path(os.getenv("AGENTDOCXKIT_HOME", str(Path.home() / ".agents"))).absolute()
        root = home / NAME
        safe(home)
        safe(root)
        status = args.action == "status"
        if status:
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
        with (root / "lock").open("a+b") as lock, TemporaryDirectory(dir=root) as temp:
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
                if (
                    app.data.get("current")
                    or not old
                    or old["version"] != "0.10.0"
                    or old["hashes"][2]
                    not in (LEGACY, "7efc86a0b0554d809724ae68b9eb666e7abe9850583cda7bd07fcb6560b9c3f2")
                ):
                    raise ValueError("Unmanaged installation or file drift")
            stage = Path(temp)
            skill = stage / "skill"
            wheel = None
            version = ""
            if args.action == "apply":
                if args.source.endswith(".whl"):
                    source = Path(args.source).resolve(strict=True)
                    wheel = stage / source.name
                    shutil.copyfile(source, wheel)
                else:
                    wheel = download(args.source, stage)
                version = unpack(wheel, skill)
                if old.get("version") == version:
                    if app.data.get("wheel") == digest(wheel):
                        return 0
                    raise ValueError("Same version with different content")
                run("uv", "venv", "--python", sys.executable, stage / "probe")
                python = stage / "probe/Scripts/python.exe"
                run("uv", "pip", "install", "--python", python, wheel)
                if run(python, "-I", "-m", NAME, "--version") != f"{NAME} {version}":
                    raise ValueError(version)
                saved = root / digest(wheel)
                safe(saved)
                saved.mkdir(exist_ok=True)
                target = saved / wheel.name
                safe(target)
                wheel.replace(target)
                wheel = target
            helper = root / "manage.py"
            if helper.exists() and not app.data and helper.read_bytes() != Path(__file__).read_bytes():
                raise ValueError(f"Unmanaged file: {helper}")
            if Path(__file__).resolve() != helper.resolve():
                safe(helper)
                copy = stage / "manage.py"
                shutil.copyfile(__file__, copy)
                copy.replace(helper)
            app.switch(old, wheel, skill, version)
        return 0
    except (BadZipFile, OSError, ValueError, KeyError, subprocess.CalledProcessError) as e:
        print(e, file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
