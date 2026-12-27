"""Offline installation, recovery and wheel integrity checks."""

import json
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
        old = {"version": "old"}
        key = "a" * 32
        for p, b in zip(app.paths, app.backup(key), strict=True):
            p.parent.mkdir(exist_ok=True)
            b.write_bytes(b"before")
            p.write_bytes(b"partial")
        manage.write(app.state, dict(paths=list(map(str, app.paths)), pending=dict(key=key, old=old, restore="")))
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
