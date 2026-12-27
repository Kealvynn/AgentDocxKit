"""Offline installation, recovery and wheel integrity checks."""

import json
import os
from contextlib import redirect_stderr, redirect_stdout
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch
from zipfile import ZipFile

from agentdocxkit import manage


class DeploymentTests(TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(TemporaryDirectory()))

    def reopen(self):
        with patch.object(manage, "run", side_effect=[str(self.root / "tools"), str(self.root / "bin")]):
            return manage.Deployment(self.root)

    def test_invalid_state_and_home(self):
        app = self.reopen()
        app.root.mkdir()
        paths = list(map(str, app.paths))
        for data in (
            [],
            {},
            dict(paths=paths, pending=[]),
            dict(paths=paths, current={}),
            dict(paths=paths, previous="x"),
        ):
            app.state.write_text(json.dumps(data))
            with self.assertRaises(ValueError):
                self.reopen()
        for value in ("", "relative"):
            with (
                patch.dict(os.environ, AGENTDOCXKIT_HOME=value),
                patch.object(manage, "Deployment") as deployment,
                redirect_stderr(StringIO()),
            ):
                self.assertEqual(manage.main(["status"]), 1)
                deployment.assert_not_called()

    def install(self, app, version, fail=False):
        env, exe, _, _ = app.paths
        stage = self.root / version
        stage.mkdir()
        skill = stage / "skill"
        skill.mkdir()
        (skill / "SKILL.md").write_text(version)
        helper = stage / "manage.py"
        helper.write_text(version)
        wheel = stage / "fixture.whl"
        wheel.write_text(version)

        def simulate(command, *args):
            if command == "uv":
                site = env / "Lib/site-packages"
                (site / "agentdocxkit").mkdir(parents=True)
                (site / "agentdocxkit/manage.py").write_bytes(helper.read_bytes())
                meta = site / f"agentdocxkit-{version}.dist-info"
                meta.mkdir()
                (meta / "METADATA").write_text(f"Version: {version}\n")
                exe.parent.mkdir(exist_ok=True)
                exe.write_text(version)
                (env / "Scripts").mkdir()
                (env / "Scripts" / exe.name).write_text(version)
                (env / "uv-receipt.toml").write_text(
                    f"""[tool]
requirements=[{{name="agentdocxkit"}}]
entrypoints=[{{install-path="{exe.as_posix()}"}}]
""",
                    encoding="utf8",
                )
            elif fail:
                raise ValueError("failed probe")
            return f"agentdocxkit {version}"

        with patch.object(manage, "run", side_effect=simulate), redirect_stdout(StringIO()):
            app.switch(app.current(), manage.Installation(wheel, skill, version))

    def test_first_failure_drift_and_partial_cleanup(self):
        app = self.reopen()
        app.root.mkdir()
        with self.assertRaisesRegex(ValueError, "failed probe"):
            self.install(app, "0.1.0", True)
        self.assertFalse(any(p.exists() for p in app.paths))
        self.install(self.reopen(), "1.0.0")
        self.install(self.reopen(), "2.0.0")
        app = self.reopen()
        stale = app.backup(app.data["previous"]["key"])
        remove = manage.shutil.rmtree

        def locked(path, *args, **kwargs):
            if path == stale[2]:
                raise PermissionError("busy")
            remove(path, *args, **kwargs)

        with patch.object(manage.shutil, "rmtree", side_effect=locked), redirect_stderr(StringIO()) as warnings:
            self.install(app, "3.0.0")
        self.assertIn(str(stale[2]), warnings.getvalue())
        self.assertFalse(stale[0].exists())
        self.assertTrue(stale[2].exists())
        self.assertEqual(self.reopen().current()["version"], "3.0.0")
        self.install(self.reopen(), "4.0.0")
        app = self.reopen()
        with patch.object(manage, "run") as launch:
            for path in (
                app.paths[3],
                app.paths[2] / "SKILL.md",
                app.paths[0] / "Lib/site-packages/agentdocxkit/manage.py",
            ):
                before = path.read_bytes()
                path.write_bytes(b"edited")
                with self.assertRaisesRegex(ValueError, "changed"):
                    app.switch(app.data["current"])
                path.write_bytes(before)
            (app.paths[0] / "uv-receipt.toml").write_text("[tool]\nrequirements=[]\nentrypoints=[]")
            with self.assertRaisesRegex(ValueError, "Unknown CLI"):
                app.current()
            launch.assert_not_called()

    def test_upgrade_with_verified_stale_helper(self):
        app = self.reopen()
        app.root.mkdir()
        self.install(app, "0.11.0")
        self.install(app, "0.12.0")
        data = app.data
        data["paths"].pop()
        data["current"]["hashes"].pop()
        data["previous"]["info"]["hashes"].pop()
        app.backup(data["previous"]["key"])[3].unlink()
        manage.write(app.state, data)
        app.paths[3].write_bytes(b"unknown")
        with self.assertRaisesRegex(ValueError, "Unmanaged helper"):
            self.reopen()
        app.paths[3].write_bytes(b"0.11.0")
        migrated = self.reopen()
        self.assertEqual(migrated.current(), migrated.data["current"])

    def test_archive_metadata(self):
        wheel = self.root / "agentdocxkit-1.0.0-py3-none-any.whl"
        with ZipFile(wheel, "w") as z:
            z.mkdir("agentdocxkit/_skill/")
            z.writestr("agentdocxkit/_skill/SKILL.md", "AgentDocxKit 1.0.0+")
        self.assertEqual(manage.unpack(wheel, self.root / "skill"), "1.0.0")
        original = wheel.read_bytes()
        for offset, value in ((8, 1), (10, 99)):
            data = bytearray(original)
            data[data.index(b"PK\x01\x02") + offset] = value
            wheel.write_bytes(data)
            with self.assertRaisesRegex(ValueError, "Invalid wheel entry"):
                manage.unpack(wheel, self.root / "bad")
            self.assertFalse((self.root / "bad").exists())

    def test_interrupted_install(self):
        app = self.reopen()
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
            app.switch(old, manage.Installation(self.root / "wheel", self.root, "new"))
        self.assertTrue(all(p.read_bytes() == b"original" for p in app.paths))
        self.assertNotIn("pending", app.data)

    def test_recover_after_second_interruption(self):
        app = self.reopen()
        app.root.mkdir()
        old = {"version": "1.0.0", "hashes": ["a" * 64] * 4}
        key = "a" * 32
        for p, b in zip(app.paths, app.backup(key), strict=True):
            p.parent.mkdir(exist_ok=True)
            b.write_bytes(b"before")
            p.write_bytes(b"partial")
        manage.write(
            app.state,
            dict(
                paths=list(map(str, app.paths)), current=old, wheel="b" * 64, pending=dict(key=key, old=old, restore="")
            ),
        )
        with patch.object(Path, "rename", side_effect=PermissionError), self.assertRaises(PermissionError):
            self.reopen().recover()
        with patch.object(manage.Deployment, "current", return_value=old):
            self.reopen().recover()
        self.assertNotIn("pending", self.reopen().data)
        self.assertTrue(all(p.read_bytes() == b"before" for p in app.paths))

    def test_apply_requires_identical_bytes_for_same_version(self):
        app = self.reopen()
        wheel = self.root / "agentdocxkit-1.0.0-py3-none-any.whl"
        with ZipFile(wheel, "w") as archive:
            archive.writestr("agentdocxkit/_skill/SKILL.md", "AgentDocxKit 1.0.0+")
        app.data["wheel"] = manage.digest(wheel)
        stage = self.root / "stage"
        stage.mkdir()
        with patch.object(app, "switch") as switch:
            app.apply({"version": "1.0.0"}, str(wheel), stage)
            with ZipFile(wheel, "a") as archive:
                archive.writestr("agentdocxkit/__init__.py", "changed")
            with self.assertRaisesRegex(ValueError, "Same version"):
                app.apply({"version": "1.0.0"}, str(wheel), stage)
            switch.assert_not_called()

    def test_wheel_paths(self):
        wheel = self.root / "agentdocxkit-1.0.0-py3-none-any.whl"
        for name in ("../bad", "A.md", "/absolute", "file:stream", "con.txt", "a.md/child"):
            with ZipFile(wheel, "w") as z:
                z.writestr("agentdocxkit/_skill/a.md", "")
                z.writestr("agentdocxkit/_skill/" + name, "")
            with self.assertRaisesRegex(ValueError, "agentdocxkit/_skill/"):
                manage.unpack(wheel, self.root / "skill")

    def test_reject_unverified_download(self):
        wheel = self.root / "agentdocxkit-1.0.0-py3-none-any.whl"
        wheel.write_bytes(b"corrupt")

        release_info = dict(
            draft=False, prerelease=False, tag_name="v1.0.0", assets=[dict(name=wheel.name, digest="wrong")]
        )
        with (
            patch.object(manage, "run", side_effect=[json.dumps(release_info), ""]),
            self.assertRaisesRegex(ValueError, "digest"),
        ):
            manage.download("1.0.0", self.root)
