"""Regression tests for pre-release checks, independent of a published wheel."""

from contextlib import redirect_stdout
from hashlib import sha256
from io import BytesIO, StringIO
from pathlib import Path
from tarfile import TarFile, TarInfo
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch
from urllib.parse import quote

from agentdocxkit import manage
from scripts import check_release as release


class ReleaseChecks(TestCase):
    def test_release_requires_word_and_unchanged_inputs(self):
        candidate = release.Candidate(Path("python"), Path("sample"), (Path("wheel"), Path("source")), {})
        for mode in ("ok", "changed", "failed"):
            with (
                self.subTest(mode=mode),
                patch.object(release.os, "environ", dict(release.os.environ)),
                patch.object(release, "provenance", side_effect=[{}, {"dirty": True} if mode == "changed" else {}]),
                patch.object(release, "check_source"),
                patch.object(release, "check_package", return_value=candidate) as package,
                patch.object(
                    release, "check_word", side_effect=RuntimeError("Word failed") if mode == "failed" else None
                ) as word,
                patch.object(release, "retain_verified") as retain,
                redirect_stdout(StringIO()),
            ):
                if mode == "ok":
                    release.main(["--release"])
                    retain.assert_called_once_with(candidate, release.ROOT / "dist" / f"v{release.SOURCE_VERSION}")
                else:
                    with self.assertRaises(RuntimeError if mode == "failed" else SystemExit):
                        release.main(["--release"])
                    retain.assert_not_called()
                package.assert_called_once()
                word.assert_called_once_with(candidate.python, package.call_args.args[0], candidate.sample)

    def test_conflicts_and_corruption_cannot_publish_half_a_release(self):
        with TemporaryDirectory() as directory, redirect_stdout(StringIO()):
            root = Path(directory)
            wheel, sdist = root / "tool.whl", root / "tool.tar.gz"
            wheel.write_bytes(b"wheel")
            sdist.write_bytes(b"source")
            pair = (wheel, sdist)
            candidate = release.Candidate(
                root / "python", root / "sample", pair, {p.name: sha256(p.read_bytes()).hexdigest() for p in pair}
            )
            existing = root / "existing"
            existing.mkdir()
            (existing / sdist.name).write_bytes(b"other")
            with self.assertRaises(SystemExit):
                release.retain_verified(candidate, existing)
            self.assertFalse((existing / wheel.name).exists())
            self.assertEqual((existing / sdist.name).read_bytes(), b"other")
            new = root / "new"
            sdist.write_bytes(b"modified")
            with self.assertRaises(SystemExit):
                release.retain_verified(candidate, new)
            self.assertFalse(new.exists())
            sdist.write_bytes(b"source")
            release.retain_verified(candidate, new)
            release.retain_verified(candidate, new)
            self.assertEqual({p.name: p.read_bytes() for p in new.iterdir()}, {p.name: p.read_bytes() for p in pair})
            extra = new / "unverified.whl"
            extra.write_bytes(b"unverified")
            with self.assertRaises(SystemExit):
                release.retain_verified(candidate, new)
            self.assertEqual(extra.read_bytes(), b"unverified")
            extra.unlink()
            wheel.write_bytes(b"changed after checks")
            with self.assertRaises(SystemExit):
                release.retain_verified(candidate, new)
            self.assertEqual((new / wheel.name).read_bytes(), b"wheel")

    def test_diagnostic_drift(self):
        text = (release.ROOT / release.SKILL / "references/troubleshooting.md").read_text(encoding="utf8")
        release.check_diagnostics(text)
        for before, after in [
            ("WORD_TABLE_SPLIT", "WORD_OLD"),
            ("IMAGE_READ_FAILED", "IMAGE_INVALID"),
            ("MATH_INVALID", ""),
        ]:
            with self.subTest(before=before), self.assertRaisesRegex(ValueError, before):
                release.check_diagnostics(text.replace(before, after))

    def test_skill_version_mismatch(self):
        with patch.object(release, "SOURCE_VERSION", "99.0.0"), self.assertRaisesRegex(ValueError, "CLI minimum"):
            release.check_skill(release.ROOT / release.SKILL)

    def test_interrupted_install(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            with patch.object(manage, "run", side_effect=[str(root / "tools"), str(root / "bin")]):
                app = manage.Deployment(root)
            app.root.mkdir()
            for p in app.paths:
                p.parent.mkdir(exist_ok=True)
                p.write_bytes(b"original")
            old = {"version": "old"}
            with (
                patch.object(app, "current", return_value=old),
                patch.object(manage, "run", side_effect=PermissionError),
                self.assertRaises(PermissionError),
            ):
                app.switch(old, root / "wheel", root, "new")
            self.assertTrue(all(p.read_bytes() == b"original" for p in app.paths))
            self.assertNotIn("pending", app.data)

    def test_recover_after_second_interruption(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)

            def reopen():
                with patch.object(manage, "run", side_effect=[str(root / "tools"), str(root / "bin")]):
                    return manage.Deployment(root)

            app = reopen()
            app.root.mkdir()
            old = {"version": "old"}
            key = "a" * 32
            for p, b in zip(app.paths, app.backup(key), strict=True):
                p.parent.mkdir(exist_ok=True)
                b.write_bytes(b"before")
                p.write_bytes(b"partial")
            manage.write(app.state, dict(paths=list(map(str, app.paths)), pending=dict(key=key, old=old, restore="")))
            with patch.object(Path, "rename", side_effect=PermissionError), self.assertRaises(PermissionError):
                reopen().recover()
            with patch.object(manage.Deployment, "current", return_value=old):
                reopen().recover()
            self.assertNotIn("pending", reopen().data)
            self.assertTrue(all(p.read_bytes() == b"before" for p in app.paths))

    def test_wheel_paths(self):
        from zipfile import ZipFile

        with TemporaryDirectory() as folder:
            wheel = Path(folder) / "agentdocxkit-1.0.0-py3-none-any.whl"
            for name in ("../bad", "A.md", "/absolute", "file:stream"):
                with ZipFile(wheel, "w") as z:
                    z.writestr("agentdocxkit/_skill/a.md", "")
                    z.writestr("agentdocxkit/_skill/" + name, "")
                with self.assertRaisesRegex(ValueError, "agentdocxkit/_skill/"):
                    manage.unpack(wheel, Path(folder) / "skill")

    def test_reject_unverified_download(self):
        with TemporaryDirectory() as folder:
            wheel = Path(folder) / "agentdocxkit-1.0.0-py3-none-any.whl"
            wheel.write_bytes(b"corrupt")
            import json

            release_info = dict(
                draft=False, prerelease=False, tag_name="v1.0.0", assets=[dict(name=wheel.name, digest="wrong")]
            )
            with (
                patch.object(manage, "run", side_effect=[json.dumps(release_info), ""]),
                self.assertRaisesRegex(ValueError, "digest"),
            ):
                manage.download("1.0.0", Path(folder))

    def test_sdist_skill(self):
        name = "skills/agentdocxkit/unused.md"
        good = (name, b"example")
        expected = {name: b"example"}
        extra = ("skills/agentdocxkit/temp.md", b"draft")
        for entries, failure in [
            ([good], None),
            ([], "unused.md"),
            ([good, extra], "temp.md"),
            ([(name, b"changed")], "unused.md"),
            ([good, good], "unused.md"),
        ]:
            with self.subTest(entries=entries), TemporaryDirectory() as folder:
                path = Path(folder) / "sample.tar"
                with TarFile(path, "w") as archive:
                    for filename, data in entries:
                        member = TarInfo("sample/" + filename)
                        member.size = len(data)
                        archive.addfile(member, BytesIO(data))
                with TarFile(path) as archive:
                    if failure:
                        with self.assertRaisesRegex(ValueError, failure):
                            release.check_sdist_skill(archive, "sample", expected)
                    else:
                        release.check_sdist_skill(archive, "sample", expected)

    def test_release_identity(self):
        tag = f"v{release.SOURCE_VERSION}".encode()
        for status, tags in [(b"M README.md", tag), (b"", b"v0")]:
            with patch.object(release, "run", side_effect=[b"abc", status, tags]), self.assertRaises(SystemExit):
                release.provenance(True)
        for formal, status in [(True, b""), (False, b"?? note")]:
            with patch.object(release, "run", side_effect=[b"abc", status, tag, b"sha256"]):
                record = release.provenance(formal)
                self.assertEqual(record["dirty"], bool(status))
                self.assertEqual(record["object_format"], "sha256")
                self.assertEqual(len(record["lock_sha256"]), 64)

    def test_metadata(self):
        license_text = (release.ROOT / "LICENSE").read_bytes()
        requirements = release.PROJECT["dependencies"]
        headers = [
            "Name: agentdocxkit",
            f"Version: {release.SOURCE_VERSION}",
            "Author: Kealvynn",
            "Project-URL: Repository, https://github.com/Kealvynn/AgentDocxKit",
            "License-File: LICENSE",
            "License-Expression: MIT",
            f"Requires-Python: {release.PROJECT['requires-python']}",
        ]

        def verify(fields, deps):
            raw = "\n".join([*fields, *(f"Requires-Dist: {d}" for d in deps)]) + "\n\n"
            release.check_metadata(raw.encode(), license_text)

        verify(headers, reversed(requirements))
        for field in ("Name", "Version", "Requires-Python", "License-Expression", "Author"):
            kept = [line for line in headers if not line.startswith(field + ":")]
            for changed in (kept, [*kept, field + ": 99"], [*headers, field + ": 99"]):
                with self.subTest(headers=changed), self.assertRaises(ValueError):
                    verify(changed, requirements)
        for deps in ([], requirements[1:], [*requirements, "extra"], requirements * 2, ["lxml==99", *requirements[1:]]):
            with self.subTest(deps=deps), self.assertRaisesRegex(ValueError, "Requires-Dist"):
                verify(headers, deps)
        with patch.dict(release.PROJECT, dependencies=["Some_Pkg>=1,<2; python_version >= '3.12'"]):
            verify(headers, ['some-pkg<2,>=1; python_version>="3.12"'])
            with self.assertRaisesRegex(ValueError, "Requires-Dist"):
                verify(headers, ['some-pkg<2,>=1; python_version>="3.13"'])

    def test_document_links(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            page = root / "README.md"
            target = root / "说明 文档.md"
            target.write_text("# 中文 标题\n\n## 中文 标题\n\n## 另一个 **Test**", encoding="utf8")
            page.write_text(
                "# Local\n\n[self](#local) [top](说明%20文档.md#中文-标题) "
                f"[next]({quote(target.name)}#{quote('中文-标题-1')}) "
                "[bold](说明%20文档.md#另一个-test)\n\n`[bad](#missing)`",
                encoding="utf8",
            )
            release.check_links(root, [page])
            for bad in (
                "[bad](#other)",
                "[bad](说明%20文档.md#中文-标题-2)",
                "![bad](gone.png)",
                '<a href="missing.md">bad</a>',
                '<img src="missing.png">',
            ):
                page.write_text(bad, encoding="utf8")
                with self.subTest(bad=bad), self.assertRaises(ValueError):
                    release.check_links(root, [page])

    def test_skill_cannot_depend_on_repository_files(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            (root / "README.md").write_text("# Repo", encoding="utf8")
            skill = root / "skill"
            skill.mkdir()
            page = skill / "SKILL.md"
            page.write_text("---\nname: agentdocxkit\n---\n[repo](../README.md#repo)", encoding="utf8")
            release.check_links(root, [page])
            with self.assertRaisesRegex(ValueError, "non-portable"):
                release.check_skill(skill)

    def test_sdk_optional_but_explicit_failure_is_fatal(self):
        with redirect_stdout(StringIO()) as output:
            release.check_sdk(None, [])
        self.assertIn("skipped", output.getvalue())
        with self.assertRaises(ValueError):
            release.check_sdk(release.ROOT / "missing-sdk.dll", [])
