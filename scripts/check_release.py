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
    if args[0] == "uv":
        binary = shutil.which("uv")
        if not binary:
            raise ValueError("Missing uv")
        args = (Path(binary).resolve(), *args[1:])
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
    _, heading, rest = text.partition("## Common diagnostics\n")
    if not heading:
        raise ValueError("Missing Common diagnostics section")
    table = rest.partition("\n## ")[0]
    names = Counter()
    for row in table.splitlines():
        if row.startswith("| \x60"):
            cells = row.split("|")
            if len(cells) != 4 or cells[-1].strip():
                raise ValueError(f"Malformed diagnostic row: {row}")
            _, cell, meaning, _ = cells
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
    front, end, _ = text.removeprefix("---\n").partition("\n---\n")
    if not text.startswith("---\n") or not end:
        raise ValueError("Missing or malformed SKILL.md front matter")
    if "name: agentdocxkit" not in front.splitlines():
        raise ValueError("Skill name must match agentdocxkit")
    check_links(skill, skill.rglob("*.md"))
    if f"AgentDocxKit {SOURCE_VERSION}+" not in text:
        raise ValueError(f"Skill must declare CLI minimum AgentDocxKit {SOURCE_VERSION}+")
    check_diagnostics((skill / "references/troubleshooting.md").read_text(encoding="utf8"))


def system_shell():
    from agentdocxkit.word.desktop import _powershell

    shell = _powershell()
    if not shell:
        raise ValueError("System Windows PowerShell is unavailable")
    return shell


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
            system_shell(),
            "-NoProfile",
            "-NonInteractive",
            "-Command",
            "$request=$env:ADK_SDK_REQUEST | ConvertFrom-Json\n& {\n"
            + script
            + "\n} -Sdk $request.sdk -Documents $request.documents",
        ],
        env={**os.environ, "ADK_SDK_REQUEST": request},
        timeout=120,
        check=False,
    )
    if result.returncode:
        raise SystemExit(f"Open XML SDK validation failed (exit {result.returncode}): {sdk}")
    print("Open XML SDK: passed (Office 2013)")


def check_word(python, folder, sample):
    script = (ROOT / "tests/integration/word_job.ps1").read_text(encoding="utf8")
    cmd = [system_shell(), "-NoProfile", "-NonInteractive", "-Command", script]
    env = {**os.environ, "AGENTDOCXKIT_TEST_PYTHON": str(python), "ADK_XREF_SAMPLE": str(sample)}
    # Run the real wrapper against a deliberately failing test entry point.
    stub = folder / "tests/integration/word_roundtrip.py"
    stub.parent.mkdir(parents=True)
    stub.write_text("import sys\nprint('expected-test-failure',flush=True)\nsys.exit(1)\n", encoding="utf8")
    failed = subprocess.run(cmd, cwd=folder, env=env, capture_output=True, timeout=90)
    if (
        not failed.returncode
        or b"expected-test-failure" not in failed.stdout
        or b"Word integration failed" not in failed.stderr
    ):
        raise RuntimeError(f"Word job failed exit-code probe: {failed.stderr!r}")
    print("Word failure propagation: passed", flush=True)
    result = subprocess.run(cmd, cwd=ROOT, env=env, check=False, timeout=1200)
    if result.returncode:
        raise SystemExit(f"Desktop Word checks failed (exit {result.returncode})")
    print("Word: passed")


def check_sample(cli, source, output, *, sequences, refs, toc, profile=None, cover_blocks=None):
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
    if cover_blocks is not None and evidence["source_comparison"].get("cover_blocks_checked") != cover_blocks:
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
    members = set()
    files = set()
    directories = set()
    for member in archive.getmembers():
        if not member.name.startswith(prefix + "/"):
            raise ValueError(f"Unexpected sdist path: {member.name}")
        name = member.name.removeprefix(prefix + "/")
        key = name.casefold()
        parents = {p.as_posix() for p in Path(key).parents}
        if (
            not name
            or "\\" in name
            or ":" in name
            or any(not x or x.endswith((" ", ".")) for x in name.split("/"))
            or key in files
            or parents & files
            or (key in directories and not member.isdir())
            or not (member.isfile() or member.isdir())
            or (key in ("skills", SKILL.as_posix()) and not member.isdir())
            or (key.startswith(SKILL.as_posix() + "/") and not name.startswith(SKILL.as_posix() + "/"))
        ):
            raise ValueError(f"Conflicting sdist path: {name}")
        directories.update(parents)
        (directories if member.isdir() else files).add(key)
        if member.isdir() or not name.startswith(SKILL.as_posix() + "/"):
            continue
        if name in members:
            raise ValueError(f"Duplicate Skill file: {name}")
        if name not in expected or not member.isfile():
            raise ValueError(f"Unexpected Skill entry: {name}")
        if archive.extractfile(member).read() != expected[name]:
            raise ValueError(f"Skill content mismatch: {name}")
        members.add(name)
    missing = expected.keys() - members
    if missing:
        raise ValueError(f"Missing Skill files: {sorted(missing)}")


@dataclass(frozen=True)
class Candidate:
    python: Path
    sample: Path
    artifacts: tuple[Path, Path]
    digests: dict[str, str]


def build(folder, *, project=ROOT, wheel_only=False):
    flags = ("--wheel",) if wheel_only else ()
    run("uv", "build", *flags, "--no-build-isolation", "--python", sys.executable, "--out-dir", folder, cwd=project)
    (wheel,) = folder.glob("*.whl")
    return wheel


def check_deployment(folder, python, package, wheel, sdist):
    """Test three managed versions built from the same sources, without external fixtures."""
    import msvcrt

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

    with tarfile.open(sdist) as archive:
        # Recompute dynamic metadata instead of inheriting the sdist's version.
        for member in archive:
            if not member.name.endswith("/PKG-INFO"):
                archive.extract(member, folder, filter="data")
    project = folder / sdist.name.removesuffix(".tar.gz")
    versions = (project / "src/agentdocxkit/__init__.py", project / SKILL / "SKILL.md")
    for path in versions:
        path.write_text(path.read_text("utf8").replace(SOURCE_VERSION, "0.0.0"), "utf8")
    helper = project / "src/agentdocxkit/manage.py"
    helper.write_bytes(helper.read_bytes() + b"\n# rollback fixture\n")
    fixture = build(folder, project=project, wheel_only=True)
    invoke(python, "-I", package / "manage.py", "apply", fixture)
    manager = (python, "-I", home / "agentdocxkit/manage.py")
    if manager[-1].read_bytes() != helper.read_bytes():
        raise ValueError("Initial helper mismatch")
    invoke(*manager, "apply", wheel)
    if manager[-1].read_bytes() != (package / "manage.py").read_bytes():
        raise ValueError("Upgrade helper mismatch")
    invoke(*manager, "apply", wheel)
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
    if manager[-1].read_bytes() != helper.read_bytes():
        raise ValueError("Rollback helper mismatch")
    stale = json.loads((manager[-1].parent / "state.json").read_text("utf8"))["previous"]["key"]
    if invoke(cli, "--version", offline=True) != b"agentdocxkit 0.0.0":
        raise ValueError("Rollback failed")
    invoke(cli, "build", home / SKILL / "assets/starter/report.toml", "-o", folder / "old.docx", offline=True)
    for path in versions:
        path.write_text(path.read_text("utf8").replace("0.0.0", "0.0.1"), "utf8")
    helper.write_bytes(helper.read_bytes() + b"# intermediate upgrade\n")
    intermediate = build(folder / "intermediate", project=project, wheel_only=True)
    invoke(*manager, "apply", intermediate)
    invoke(*manager, "apply", wheel)
    invoke(*manager, "status")
    if any(manager[-1].parent.rglob(fixture.name)):
        raise ValueError("Expired wheel retained")
    if any(folder.rglob(f".adk-{stale}-*")):
        raise ValueError("Stale deployment snapshot")
    invoke(cli, "build", home / SKILL / "assets/starter/report.toml", "-o", folder / "new.docx")
    print("Managed upgrade, drift protection, offline rollback and re-upgrade passed")
    return home / SKILL


def check_archives(folder, wheel, sdist):
    from agentdocxkit.manage import unpack

    tracked = run("git", "ls-files", "-z", "--", SKILL, capture=True).decode("utf8")
    expected = {name: (ROOT / name).read_bytes() for name in tracked.split("\0") if name}
    with ZipFile(wheel) as archive:
        (metadata,) = (name for name in archive.namelist() if name.endswith(".dist-info/METADATA"))
        check_metadata(archive.read(metadata), archive.read(metadata.removesuffix("METADATA") + "licenses/LICENSE"))
    with tarfile.open(sdist) as archive:
        prefix = sdist.name.removesuffix(".tar.gz")
        check_metadata(
            archive.extractfile(f"{prefix}/PKG-INFO").read(), archive.extractfile(f"{prefix}/LICENSE").read()
        )
        check_sdist_skill(archive, prefix, expected)

    # Check Markdown in isolation once. All other copies must match byte for byte.
    direct = build(folder / "direct", wheel_only=True)
    for artifact in (wheel, direct):
        skill = artifact.parent / "skill"
        unpack(artifact, skill)
        check_skill_files(skill, expected)
    check_skill(folder / "skill")
    print(f"Skill files verified: {len(expected)}")
    return expected


def check_skill_files(skill, expected):
    actual = {(SKILL / f.relative_to(skill)).as_posix(): f.read_bytes() for f in skill.rglob("*") if f.is_file()}
    if actual != expected:
        changed = sorted(name for name in expected.keys() | actual.keys() if expected.get(name) != actual.get(name))
        raise ValueError(f"Skill differs from tracked files in {skill}: {changed}")


def install_wheel(folder, wheel):
    env = folder / "clean"
    run("uv", "venv", "--python", sys.executable, env)
    python = env / ("Scripts/python.exe" if os.name == "nt" else "bin/python")
    requirements = folder / "runtime.txt"
    run("uv", "export", "--locked", "--no-dev", "--no-emit-project", "--output-file", requirements, capture=True)
    run("uv", "pip", "install", "--python", python, "--require-hashes", "-r", requirements)
    run("uv", "pip", "install", "--python", python, "--no-deps", wheel)
    run("uv", "pip", "check", "--python", python)
    probe = "import json, agentdocxkit; print(json.dumps(agentdocxkit.__file__))"
    package = Path(json.loads(run(python, "-I", "-c", probe, cwd=folder, capture=True))).resolve().parent
    if not package.is_relative_to(env.resolve()):
        raise RuntimeError(package)
    for name in ("word/desktop.ps1", "layouts/default.toml"):
        if not (package / name).read_text(encoding="utf8").strip():
            raise RuntimeError(name)
    cli = python.with_name("agentdocxkit.exe" if os.name == "nt" else "agentdocxkit")
    expected_version = f"agentdocxkit {SOURCE_VERSION}"
    for command in ((cli,), (python, "-I", "-m", "agentdocxkit")):
        if run(*command, "--version", cwd=folder, capture=True).decode().strip() != expected_version:
            raise RuntimeError(f"Expected {expected_version} from {command}")
    return python, cli, package


def check_samples(cli, assets, folder, sdk):
    single = assets / "single-report"
    sequences = {"公式": 1, "图": 1, "表": 1, "代码": 1}
    sample = folder / "single.docx"
    drafts = [
        check_sample(cli, assets / "starter/report.toml", folder / "starter.docx", sequences={}, refs=0, toc=0),
        check_sample(
            cli, single / "report.md", sample, profile=single / "layout.toml", sequences=sequences, refs=8, toc=0
        ),
    ]
    for name, blocks in (("report", None), ("external", 3)):
        drafts.append(
            check_sample(
                cli,
                assets / "course-report" / f"{name}.toml",
                folder / f"{name}.docx",
                sequences={**sequences, "公式": 2},
                refs=7,
                toc=1,
                cover_blocks=blocks,
            )
        )
    check_sdk(sdk, drafts)
    return sample


def check_package(folder, sdk=None) -> Candidate:
    wheel = build(folder)
    (sdist,) = folder.glob("*.tar.gz")
    digests = {p.name: sha256(p.read_bytes()).hexdigest() for p in (wheel, sdist)}
    print("Artifacts SHA-256:", json.dumps(digests))
    expected = check_archives(folder, wheel, sdist)
    python, cli, package = install_wheel(folder, wheel)
    skill = package / "_skill"
    check_skill_files(skill, expected)
    if os.name == "nt":
        skill = check_deployment(folder / "deployment test", python, package, wheel, sdist)
        check_skill_files(skill, expected)
    sample = check_samples(cli, skill / "assets", folder, sdk)
    return Candidate(python, sample, (wheel, sdist), digests)


UNIT_TESTS = ("-m", "unittest", "discover", "-s", "tests")


def check_source():
    run("uv", "lock", "--check")
    run("ruff", "check", ".")
    run("ruff", "format", "--check", ".")
    run(sys.executable, "-m", "mypy")
    check_links(ROOT, [ROOT / "README.md", ROOT / "TODO.md", *(ROOT / "docs").rglob("*.md")])
    print(f"Coverage {version('coverage')}: parent unit-test process, package branches only")
    coverage = (sys.executable, "-m", "coverage")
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
    args = parser.parse_args(argv)
    if args.quick and (args.require_word or args.release or args.openxml_sdk):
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
        candidate = check_package(folder, args.openxml_sdk)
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
