"""Run via uv run --locked python scripts/check_release.py [--require-word]."""

import argparse
import ast
import json
import os
import re
import shutil
import subprocess
import sys
import tarfile
import tomllib
from collections import Counter
from dataclasses import dataclass
from email.parser import BytesParser
from functools import cache
from hashlib import sha256
from importlib.metadata import version
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from urllib.parse import unquote, urlsplit
from zipfile import ZipFile

from markdown_it import MarkdownIt
from packaging.requirements import Requirement
from packaging.specifiers import SpecifierSet

ROOT = Path(__file__).resolve().parents[1]
SKILL = Path("skills/agentdocxkit")
CONFIG = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf8"))
PROJECT = CONFIG["project"]
SOURCE_VERSION = run_path(str(ROOT / CONFIG["tool"]["hatch"]["version"]["path"]))["__version__"]


def run(*args, cwd=ROOT, capture=False):
    print("+", *(str(arg).splitlines()[0] for arg in args), flush=True)
    return subprocess.run(args, cwd=cwd, check=True, stdout=subprocess.PIPE if capture else None).stdout


def check_metadata(metadata, license_text):
    fields = BytesParser().parsebytes(metadata)
    expected = {
        "Name": PROJECT["name"],
        "Version": SOURCE_VERSION,
        "License-Expression": "MIT",
        "License-File": "LICENSE",
        "Author": "Kealvynn",
        "Project-URL": "Repository, https://github.com/Kealvynn/AgentDocxKit",
    }
    for key, value in expected.items():
        if fields.get_all(key, []) != [value]:
            raise ValueError(f"Unexpected {key}: {fields.get_all(key)}")
    python = fields.get_all("Requires-Python", [])
    if len(python) != 1 or SpecifierSet(python[0]) != SpecifierSet(PROJECT["requires-python"]):
        raise ValueError(f"Unexpected Requires-Python: {python}")
    requirements = fields.get_all("Requires-Dist", [])
    if Counter(map(Requirement, requirements)) != Counter(map(Requirement, PROJECT["dependencies"])):
        raise ValueError(f"Unexpected Requires-Dist: {requirements}")
    if license_text.decode().splitlines() != (ROOT / "LICENSE").read_text(encoding="utf8").splitlines():
        raise ValueError("Packaged LICENSE differs from repository")


def heading_ids(blocks):
    used = set()
    for index, block in enumerate(blocks):
        if block.type != "heading_open":
            continue
        text = "".join(t.content for t in blocks[index + 1].children if t.type in {"text", "code_inline", "image"})
        base = re.sub(r"[^\w -]", "", text.lower()).replace(" ", "-")
        slug = base
        suffix = 0
        while slug in used:
            suffix += 1
            slug = f"{base}-{suffix}"
        used.add(slug)
    return used


def check_links(root, pages):
    root = root.resolve()
    parser = MarkdownIt().enable("table")

    @cache
    def blocks(page):
        return parser.parse(page.read_text(encoding="utf8"))

    @cache
    def anchors(page):
        return heading_ids(blocks(page))

    for page in pages:
        for block in blocks(page.resolve()):
            for token in (block, *(block.children or ())):
                if token.type in {"html_block", "html_inline"} and re.search(
                    r"\b(?:href|src)\s*=", token.content, re.I
                ):
                    raise ValueError(f"{page}: use Markdown for links and images")
                if token.type not in ("link_open", "image"):
                    continue
                link = urlsplit(token.attrs.get("href") or token.attrs.get("src", ""))
                if link.scheme in {"https", "http"}:
                    continue
                target = (page.parent / unquote(link.path)).resolve() if link.path else page.resolve()
                if link.scheme or link.netloc or not target.is_relative_to(root) or not target.exists():
                    raise ValueError(f"{page}: missing or non-portable link: {link.geturl()}")
                if link.fragment and (target.suffix.lower() != ".md" or unquote(link.fragment) not in anchors(target)):
                    raise ValueError(f"{page}: missing heading: {link.geturl()}")


def diagnostic_codes():
    """Public codes are uppercase literals with underscores, including Word issues."""
    source = ROOT / "src/agentdocxkit"
    codes = {
        node.value
        for path in source.rglob("*.py")
        for node in ast.walk(ast.parse(path.read_text(encoding="utf8")))
        if isinstance(node, ast.Constant)
        and isinstance(node.value, str)
        and re.fullmatch(r"[A-Z][A-Z0-9]*(?:_[A-Z0-9]+)+", node.value)
    }
    codes.difference_update({"AGENTDOCXKIT_WORD_LAYOUT", "AGENTDOCXKIT_HOME"})  # COM bridge environment variable
    script = (source / "word/desktop.ps1").read_text(encoding="utf8")
    return codes | set(re.findall(r"""['"](WORD_[A-Z0-9_]+)['"]""", script))


def check_diagnostics(text):
    table = text.split("## 常见诊断\n", 1)[-1].split("\n## ", 1)[0]
    names = Counter()
    for row in table.splitlines():
        if row.startswith("| \x60"):
            _, cell, meaning, _ = row.split("|")
            if not meaning.strip():
                raise ValueError(f"Missing diagnostic meaning: {cell}")
            names.update(re.findall(r"\x60([A-Z0-9_]+)\x60", cell))
    expected = diagnostic_codes()
    missing = sorted(expected - names.keys())
    stale = sorted(names.keys() - expected)
    duplicates = sorted(k for k, n in names.items() if n > 1)
    if missing or stale or duplicates:
        raise ValueError(f"Diagnostic drift: {missing=}, {stale=}, {duplicates=}")


def check_skill(skill):
    text = (skill / "SKILL.md").read_text(encoding="utf8")
    if "name: agentdocxkit" not in text.split("---", 2)[1].splitlines():
        raise ValueError("Skill name must match agentdocxkit")
    check_links(skill, skill.rglob("*.md"))
    if f"AgentDocxKit {SOURCE_VERSION}+" not in text:
        raise ValueError(f"Skill must declare CLI minimum AgentDocxKit {SOURCE_VERSION}+")
    check_diagnostics((skill / "references/troubleshooting.md").read_text(encoding="utf8"))


def check_sdk(sdk, documents):
    if sdk is None:
        print("Open XML SDK: skipped (no --openxml-sdk)")
        return
    if os.name != "nt" or not sdk.is_file():
        raise ValueError("--openxml-sdk requires Windows and a local DocumentFormat.OpenXml.dll")
    script = (ROOT / "tests/integration/validate_openxml.ps1").read_text(encoding="utf8")
    request = json.dumps({"sdk": str(sdk.resolve()), "documents": list(map(str, documents))})
    result = subprocess.run(
        [
            "powershell.exe",
            "-NoProfile",
            "-NonInteractive",
            "-Command",
            "$request=$env:ADK_SDK_REQUEST | ConvertFrom-Json\n& {\n"
            + script
            + "\n} -Sdk $request.sdk -Documents $request.documents",
        ],
        env={**os.environ, "ADK_SDK_REQUEST": request},
        check=False,
    )
    if result.returncode:
        raise SystemExit(f"Open XML SDK validation failed (exit {result.returncode}): {sdk}")
    print("Open XML SDK: passed (Office 2013)")


def check_word(python, folder, sample):
    script = (ROOT / "tests/integration/word_job.ps1").read_text(encoding="utf8")
    cmd = ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", script]
    env = {**os.environ, "AGENTDOCXKIT_TEST_PYTHON": str(python), "ADK_XREF_SAMPLE": str(sample)}
    # Run the real wrapper against a deliberately failing test entry point.
    stub = folder / "tests/integration/word_roundtrip.py"
    stub.parent.mkdir(parents=True)
    stub.write_text("import sys\nprint('expected-test-failure',flush=True)\nsys.exit(1)\n", encoding="utf8")
    failed = subprocess.run(cmd, cwd=folder, env=env, capture_output=True)
    if (
        not failed.returncode
        or b"expected-test-failure" not in failed.stdout
        or b"Word integration failed" not in failed.stderr
    ):
        raise RuntimeError(f"Word job failed exit-code probe: {failed.stderr!r}")
    print("Word failure propagation: passed", flush=True)
    result = subprocess.run(cmd, cwd=ROOT, env=env, check=False)
    if result.returncode:
        raise SystemExit(f"Desktop Word checks failed (exit {result.returncode})")
    print("Word: passed")


def check_sample(cli, source, *, sequences, refs, toc, profile=None):
    output = source.with_suffix(".sample.docx")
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
    if source.name == "external.toml" and evidence["source_comparison"].get("cover_blocks_checked") != 3:
        raise RuntimeError(result)
    return output


def provenance(formal=False):
    def git(*args):
        return run("git", *args, capture=True).decode().strip()

    commit = git("rev-parse", "HEAD")
    dirty = bool(git("status", "--porcelain", "--untracked-files=normal"))
    tags = git("tag", "--points-at", "HEAD").splitlines()
    if formal and (dirty or f"v{SOURCE_VERSION}" not in tags):
        raise SystemExit(f"Formal release requires clean HEAD tagged v{SOURCE_VERSION}")
    return {
        "version": SOURCE_VERSION,
        "commit": commit,
        "object_format": git("rev-parse", "--show-object-format"),
        "dirty": dirty,
        "tags": tags,
        "lock_sha256": sha256((ROOT / "uv.lock").read_bytes()).hexdigest(),
        "backend": CONFIG["build-system"]["build-backend"],
        "hatchling": version("hatchling"),
        "build_isolation": False,
    }


def check_sdist_skill(archive, prefix, expected):
    """Check raw archive names before extraction can hide duplicate or case-only changes."""
    members = {}
    for member in archive.getmembers():
        if not member.name.startswith(prefix + "/"):
            raise ValueError(f"Unexpected sdist path: {member.name}")
        name = member.name.removeprefix(prefix + "/")
        if member.isdir() or not name.startswith(SKILL.as_posix() + "/"):
            continue
        if name in members:
            raise ValueError(f"Duplicate Skill file: {name}")
        if name not in expected or not member.isfile():
            raise ValueError(f"Unexpected Skill entry: {name}")
        if archive.extractfile(member).read() != expected[name]:
            raise ValueError(f"Skill content mismatch: {name}")
        members[name] = member
    missing = expected.keys() - members.keys()
    if missing:
        raise ValueError(f"Missing Skill files: {sorted(missing)}")
    return members.values()


@dataclass(frozen=True)
class Candidate:
    python: Path
    sample: Path
    artifacts: tuple[Path, Path]
    digests: dict[str, str]


def check_migration(folder, wheel, legacy):
    """Exercise the actual 0.10.0 pair without touching the user's tool directory."""
    folder.mkdir()
    home = folder / "home"
    env = {
        **os.environ,
        "UV_TOOL_DIR": str(folder / "tools"),
        "UV_TOOL_BIN_DIR": str(folder / "bin"),
        "AGENTDOCXKIT_HOME": str(home),
    }
    cli = folder / "bin/agentdocxkit.exe"

    def invoke(*args, offline=False, fail=False):
        settings = dict(env, UV_OFFLINE="1", UV_CACHE_DIR=str(folder / "empty")) if offline else env
        result = subprocess.run(args, cwd=folder, env=settings, capture_output=True)
        if bool(result.returncode) != fail:
            raise RuntimeError((args, result.stdout, result.stderr))
        return result.stdout.strip()

    old = legacy / "agentdocxkit-0.10.0-py3-none-any.whl"
    source = legacy / "agentdocxkit-0.10.0.tar.gz"
    if (
        sha256(old.read_bytes()).hexdigest() != "db99bcbd63eca106cd75ae3bb12e26ecd3b420964e1a2c422750465c916be56e"
        or sha256(source.read_bytes()).hexdigest() != "6fcaba5bb372d4a5a2144422a5ea96181f9e26f54d48d022ab4790894fc61347"
    ):
        raise ValueError("Unexpected migration fixture")
    with tarfile.open(source) as archive:
        archive.extractall(folder, filter="data")
    shutil.copytree(folder / "agentdocxkit-0.10.0" / SKILL, home / SKILL)
    invoke("uv", "tool", "install", "--python", sys.executable, old)
    manager = (sys.executable, "-I", ROOT / "src/agentdocxkit/manage.py")
    invoke(*manager, "apply", wheel)
    manager = (sys.executable, "-I", home / "agentdocxkit/manage.py")
    import msvcrt

    with (home / "agentdocxkit/lock").open("a+b") as lock:
        lock.seek(0)
        msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
        invoke(*manager, "rollback", fail=True)
    custom = home / SKILL / "custom.md"
    custom.write_text("keep")
    invoke(*manager, "rollback", fail=True)
    if custom.read_text() != "keep":
        raise ValueError("Lost local edit")
    custom.unlink()
    invoke(*manager, "rollback", offline=True)
    if invoke(cli, "--version", offline=True) != b"agentdocxkit 0.10.0":
        raise ValueError("Rollback failed")
    invoke(cli, "build", home / SKILL / "assets/starter/report.toml", "-o", folder / "old.docx", offline=True)
    invoke(*manager, "apply", wheel)
    invoke(*manager, "status")
    invoke(cli, "build", home / SKILL / "assets/starter/report.toml", "-o", folder / "new.docx")
    print("Migration, drift protection, offline rollback and re-upgrade passed")


def check_package(folder, sdk=None, legacy=None) -> Candidate:
    run("uv", "build", "--no-build-isolation", "--python", sys.executable, "--out-dir", folder)
    (wheel,) = folder.glob("*.whl")
    (sdist,) = folder.glob("*.tar.gz")
    digests = {p.name: sha256(p.read_bytes()).hexdigest() for p in (wheel, sdist)}
    print("Artifacts SHA-256:", json.dumps(digests))
    with ZipFile(wheel) as archive:
        (metadata,) = (name for name in archive.namelist() if name.endswith(".dist-info/METADATA"))
        check_metadata(archive.read(metadata), archive.read(metadata.removesuffix("METADATA") + "licenses/LICENSE"))
    with tarfile.open(sdist) as archive:
        prefix = sdist.name.removesuffix(".tar.gz")
        check_metadata(
            archive.extractfile(f"{prefix}/PKG-INFO").read(), archive.extractfile(f"{prefix}/LICENSE").read()
        )
        skill = folder / prefix / SKILL
        tracked = run("git", "ls-files", "-z", "--", SKILL, capture=True).decode("utf8")
        expected = {name: (ROOT / name).read_bytes() for name in tracked.split("\0") if name}
        for member in check_sdist_skill(archive, prefix, expected):
            archive.extract(member, folder, filter="data")
        print(f"Skill files verified: {len(expected)}")
    expected_files = expected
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
for name in ('word/desktop.ps1', 'layouts/default.toml'):
    if not (root / name).read_text(encoding='utf8').strip():
        raise RuntimeError(name)
""",
        cwd=folder,
    )
    cli = python.with_name("agentdocxkit.exe" if os.name == "nt" else "agentdocxkit")
    expected = f"agentdocxkit {SOURCE_VERSION}"
    for command in ((cli,), (python, "-I", "-m", "agentdocxkit")):
        if run(*command, "--version", cwd=folder, capture=True).decode().strip() != expected:
            raise RuntimeError(f"Expected {expected} from {command}")
    from agentdocxkit.manage import unpack

    installed = folder / "deployed"
    unpack(wheel, installed)
    direct = folder / "direct"
    run("uv", "build", "--wheel", "--no-build-isolation", "--python", sys.executable, "--out-dir", direct)
    unpack(direct / wheel.name, direct / "skill")
    if os.name == "nt":
        env_vars = {
            **os.environ,
            "UV_TOOL_DIR": str(folder / "tools"),
            "UV_TOOL_BIN_DIR": str(folder / "bin"),
            "AGENTDOCXKIT_HOME": str(folder / "home"),
        }
        helper = env / "Lib/site-packages/agentdocxkit/manage.py"
        for action in (["apply", wheel], ["apply", wheel], ["status"]):
            subprocess.run([python, "-I", helper, *action], cwd=folder, env=env_vars, check=True)
    locations = [direct / "skill", installed]
    if os.name == "nt":
        locations.append(folder / "home" / SKILL)
    for location in locations:
        files = {
            (SKILL / f.relative_to(location)).as_posix(): f.read_bytes() for f in location.rglob("*") if f.is_file()
        }
        if files != expected_files:
            raise ValueError("Wheel Skill differs from tracked files")
        check_skill(location)
    assets = locations[-1] / "assets"
    single = assets / "single-report"
    sequences = {"公式": 1, "图": 1, "表": 1, "代码": 1}
    drafts = [
        check_sample(cli, assets / "starter/report.toml", sequences={}, refs=0, toc=0),
        check_sample(cli, single / "report.md", profile=single / "layout.toml", sequences=sequences, refs=8, toc=0),
    ]
    for name in ("report.toml", "external.toml"):
        drafts.append(
            check_sample(cli, assets / "course-report" / name, sequences={**sequences, "公式": 2}, refs=7, toc=1)
        )
    if legacy:
        check_migration(folder / "migration test", wheel, legacy)
    check_sdk(sdk, drafts)
    return Candidate(python, drafts[1], (wheel, sdist), digests)


UNIT_TESTS = ("-m", "unittest", "discover", "-s", "tests")


def check_source():
    run("uv", "lock", "--check")
    run("ruff", "check", ".")
    run("ruff", "format", "--check", ".")
    run(sys.executable, "-m", "mypy")
    check_links(ROOT, [ROOT / "README.md", ROOT / "TODO.md", *(ROOT / "docs").rglob("*.md")])
    check_skill(ROOT / SKILL)
    print(f"Coverage {version('coverage')}: parent unit-test process, package branches only")
    coverage = (sys.executable, "-m", "coverage")
    run(*coverage, "erase")
    run(*coverage, "run", *UNIT_TESTS)
    run(*coverage, "report")
    totals = json.loads(run(*coverage, "json", "-o", "-", capture=True))["totals"]
    print(f"Branches: {totals['covered_branches']}/{totals['num_branches']}")


def retain_verified(candidate: Candidate, destination: Path) -> None:
    """Publish the pair together. A pre-existing version must match in full."""

    def verify(artifact: Path):
        if (
            artifact.is_symlink()
            or not artifact.is_file()
            or sha256(artifact.read_bytes()).hexdigest() != candidate.digests.get(artifact.name)
        ):
            raise SystemExit(f"Conflicting release artifact: {artifact}")

    for artifact in candidate.artifacts:
        verify(artifact)
    if destination.is_symlink() or destination.is_junction():
        raise SystemExit(f"Expected a local release directory: {destination}")
    if destination.exists():
        if not destination.is_dir() or {p.name for p in destination.iterdir()} != candidate.digests.keys():
            raise SystemExit(f"Unexpected release directory contents: {destination}")
        for artifact in candidate.artifacts:
            verify(destination / artifact.name)
    else:
        destination.parent.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(dir=destination.parent) as temp:
            staged = Path(temp) / "verified"
            staged.mkdir()
            for artifact in candidate.artifacts:
                verify(shutil.copyfile(artifact, staged / artifact.name))
            staged.rename(destination)
    for artifact in candidate.artifacts:
        print("Verified artifact:", destination / artifact.name)


def main(argv=None):
    parser = argparse.ArgumentParser()
    parser.add_argument("--quick", action="store_true", help="Run unit tests only, without packaging or desktop Word")
    parser.add_argument("--require-word", action="store_true", help="Also check the installed wheel in desktop Word")
    parser.add_argument(
        "--openxml-sdk",
        type=Path,
        metavar="DLL",
        help="Validate all four generated samples against Office 2013 using Open XML SDK 2.x",
    )
    parser.add_argument("--release", action="store_true", help="Require clean tagged HEAD and desktop Word")
    parser.add_argument("--legacy", type=Path, help="Directory with both official 0.10.0 assets for migration testing")
    args = parser.parse_args(argv)
    if args.quick and (args.legacy or args.require_word or args.release or args.openxml_sdk):
        parser.error("--quick cannot be combined with package or release checks")
    os.environ.pop("PYTHONPATH", None)
    if args.quick:
        run(sys.executable, *UNIT_TESTS)
        return
    identity = provenance(args.release)
    print("Build provenance:", json.dumps(identity), flush=True)
    check_source()
    with TemporaryDirectory() as directory:
        folder = Path(directory)
        legacy = args.legacy or (ROOT / "dist/v0.10.0" if args.release else None)
        candidate = check_package(folder, args.openxml_sdk, legacy.resolve() if legacy else None)
        print("Base checks: passed", flush=True)
        if args.require_word or args.release:
            check_word(candidate.python, folder, candidate.sample)
        else:
            print("Word: skipped (base checks only)")
        if args.release:
            if provenance(True) != identity:
                raise SystemExit("Release inputs changed during checks")
            retain_verified(candidate, ROOT / "dist" / f"v{SOURCE_VERSION}")


if __name__ == "__main__":
    main()
