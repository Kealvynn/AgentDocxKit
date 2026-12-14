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
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
SKILL = ROOT / "skills/agentdocxkit"
SAMPLE = SKILL / "assets/course-report/report.toml"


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
    output = folder / "sample.docx"
    cli = python.with_name("agentdocxkit.exe" if os.name == "nt" else "agentdocxkit")
    expected = f"agentdocxkit {version('agentdocxkit')}"
    for command in ((cli,), (python, "-I", "-m", "agentdocxkit")):
        if run(*command, "--version", cwd=folder, capture=True).decode().strip() != expected:
            raise RuntimeError(f"Expected {expected} from {command}")
    for args in (("check", SAMPLE), ("build", SAMPLE, "-o", output), ("audit", output, "--source", SAMPLE)):
        result = json.loads(run(cli, *args, "--format", "json", cwd=folder, capture=True))
        if result["status"] != "ok":
            raise RuntimeError(result)
    evidence = result["evidence"]
    expected = {"Equation": 2, "Figure": 1, "Table": 1, "Listing": 1, "Reference": 1}
    if evidence["structure_status"] != "passed" or evidence["sequences"] != expected:
        raise RuntimeError(result)
    if evidence["fields"].get("REF") != 7 or evidence["fields"].get("TOC") != 1:
        raise RuntimeError(result)
    return python


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--require-word", action="store_true")
    args = parser.parse_args()
    os.environ.pop("PYTHONPATH", None)
    if "name: agentdocxkit" not in (SKILL / "SKILL.md").read_text(encoding="utf8").split("---", 2)[1].splitlines():
        raise ValueError("Skill name must match agentdocxkit")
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
