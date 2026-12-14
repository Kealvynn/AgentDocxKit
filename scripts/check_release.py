"""Run via uv run --locked python scripts/check_release.py [--require-word]."""

import argparse
import json
import os
import subprocess
import sys
import tarfile
from email.parser import BytesParser
from importlib.metadata import version
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.parse import unquote, urlsplit
from zipfile import ZipFile

from markdown_it import MarkdownIt

ROOT = Path(__file__).resolve().parents[1]
SKILL = Path("skills/agentdocxkit")


def run(*args, cwd=ROOT, capture=False):
    print("+", *(str(arg).splitlines()[0] for arg in args), flush=True)
    return subprocess.run(args, cwd=cwd, check=True, stdout=subprocess.PIPE if capture else None).stdout


def check_metadata(metadata, license_text):
    fields = BytesParser().parsebytes(metadata)
    expected = {
        "Name": "agentdocxkit",
        "License-Expression": "MIT",
        "License-File": "LICENSE",
        "Author": "Kealvynn",
        "Project-URL": "Repository, https://github.com/Kealvynn/AgentDocxKit",
    }
    for key, value in expected.items():
        if value not in fields.get_all(key, []):
            raise ValueError(f"Unexpected {key}: {fields.get_all(key)}")
    if license_text.decode().splitlines() != (ROOT / "LICENSE").read_text(encoding="utf8").splitlines():
        raise ValueError("Packaged LICENSE differs from repository")


def check_skill(skill):
    text = (skill / "SKILL.md").read_text(encoding="utf8")
    if "name: agentdocxkit" not in text.split("---", 2)[1].splitlines():
        raise ValueError("Skill name must match agentdocxkit")
    parser = MarkdownIt().enable("table")
    for page in skill.rglob("*.md"):
        for block in parser.parse(page.read_text(encoding="utf8")):
            for token in block.children or ():
                if token.type not in ("link_open", "image"):
                    continue
                link = urlsplit(token.attrs.get("href") or token.attrs.get("src", ""))
                if link.scheme in {"https", "http"}:
                    continue
                target = (page.parent / unquote(link.path)).resolve() if link.path else page.resolve()
                if link.scheme or link.netloc or not target.is_relative_to(skill.resolve()) or not target.exists():
                    raise ValueError(f"{page}: missing or non-portable Skill link: {link.geturl()}")


def check_sample(cli, source, *, sequences, refs, toc, profile=None):
    output = source.parent / "sample.docx"
    flags = ("--profile", profile) if profile else ()
    for args in (("check", source), ("build", source, "-o", output), ("audit", output, "--source", source)):
        result = json.loads(run(cli, *args, *flags, "--format", "json", cwd=source.parent, capture=True))
        if result["status"] != "ok":
            raise RuntimeError(result)
    evidence = result["evidence"]
    if evidence["structure_status"] != "passed" or evidence["sequences"] != sequences:
        raise RuntimeError(result)
    if evidence["fields"].get("REF", 0) != refs or evidence["fields"].get("TOC", 0) != toc:
        raise RuntimeError(result)


def check_package(folder):
    run("uv", "build", "--no-build-isolation", "--python", sys.executable, "--out-dir", folder)
    (wheel,) = folder.glob("*.whl")
    (sdist,) = folder.glob("*.tar.gz")
    print("Artifacts:", wheel.name, sdist.name)
    with ZipFile(wheel) as archive:
        (metadata,) = (name for name in archive.namelist() if name.endswith(".dist-info/METADATA"))
        check_metadata(archive.read(metadata), archive.read(metadata.removesuffix("METADATA") + "licenses/LICENSE"))
    with tarfile.open(sdist) as archive:
        prefix = sdist.name.removesuffix(".tar.gz")
        check_metadata(
            archive.extractfile(f"{prefix}/PKG-INFO").read(), archive.extractfile(f"{prefix}/LICENSE").read()
        )
        skill = folder / prefix / SKILL
        for member in archive.getmembers():
            name = Path(member.name).relative_to(prefix)
            if name.is_relative_to(SKILL):
                archive.extract(member, folder, filter="data")
    check_skill(skill)
    env = folder / "clean"
    run("uv", "venv", "--python", sys.executable, env)
    python = env / ("Scripts/python.exe" if os.name == "nt" else "bin/python")
    requirements = folder / "runtime.txt"
    run("uv", "export", "--locked", "--no-dev", "--no-emit-project", "--output-file", requirements, capture=True)
    run("uv", "pip", "install", "--python", python, "--require-hashes", "-r", requirements)
    run("uv", "pip", "install", "--python", python, "--no-deps", wheel)
    run("uv", "pip", "check", "--python", python)
    run(
        python,
        "-I",
        "-c",
        """
import sys, agentdocxkit
from pathlib import Path
root = Path(agentdocxkit.__file__).resolve().parent
if not root.is_relative_to(Path(sys.prefix).resolve()):
    raise RuntimeError(root)
for name in ('word_layout.ps1', 'layouts/default.toml'):
    if not (root / name).read_text(encoding='utf8').strip():
        raise RuntimeError(name)
""",
        cwd=folder,
    )
    cli = python.with_name("agentdocxkit.exe" if os.name == "nt" else "agentdocxkit")
    expected = f"agentdocxkit {version('agentdocxkit')}"
    for command in ((cli,), (python, "-I", "-m", "agentdocxkit")):
        if run(*command, "--version", cwd=folder, capture=True).decode().strip() != expected:
            raise RuntimeError(f"Expected {expected} from {command}")
    assets = skill / "assets"
    check_sample(cli, assets / "starter/report.toml", sequences={}, refs=0, toc=0)
    single = assets / "single-report"
    sequences = {"Equation": 1, "Figure": 1, "Table": 1, "Listing": 1, "Reference": 1}
    check_sample(cli, single / "report.md", profile=single / "layout.toml", sequences=sequences, refs=8, toc=0)
    check_sample(cli, assets / "course-report/report.toml", sequences={**sequences, "Equation": 2}, refs=7, toc=1)
    return python


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--require-word", action="store_true")
    args = parser.parse_args()
    os.environ.pop("PYTHONPATH", None)
    run("uv", "lock", "--check")
    run("ruff", "check", ".")
    run("ruff", "format", "--check", ".")
    run(sys.executable, "-m", "mypy")
    coverage = (sys.executable, "-m", "coverage")
    run(*coverage, "erase")
    run(*coverage, "run", "-m", "unittest", "discover", "-s", "tests")
    run(*coverage, "report")
    with TemporaryDirectory() as directory:
        totals = json.loads(run(*coverage, "json", "-o", "-", capture=True))["totals"]
        print(f"Branches: {totals['covered_branches']}/{totals['num_branches']}")
        python = check_package(Path(directory))
        print("Base checks: passed", flush=True)
        if args.require_word:
            os.environ["AGENTDOCXKIT_TEST_PYTHON"] = str(python)
            run(
                "powershell.exe",
                "-NoProfile",
                "-NonInteractive",
                "-Command",
                (ROOT / "tests/integration/word_job.ps1").read_text(encoding="utf8"),
            )
            print("Word: passed")
        else:
            print("Word: skipped (base checks only)")


if __name__ == "__main__":
    main()
