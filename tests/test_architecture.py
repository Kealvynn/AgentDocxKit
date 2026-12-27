"""Keep document rules, the writer and independent verification decoupled."""

import ast
from graphlib import TopologicalSorter
from importlib.util import resolve_name
from pathlib import Path
from unittest import TestCase

ROOT = Path(__file__).resolve().parents[1] / "src" / "agentdocxkit"


def imports(path):
    package = ".".join(path.relative_to(ROOT.parent).parts[:-1])
    for node in ast.walk(ast.parse(path.read_text(encoding="utf8"))):
        if isinstance(node, ast.Import):
            yield from (item.name for item in node.names)
        elif isinstance(node, ast.ImportFrom):
            base = resolve_name("." * node.level + (node.module or ""), package)
            yield base
            yield from (base + "." + item.name for item in node.names)


class ArchitectureTests(TestCase):
    def test_dependency_direction(self):
        modules = {
            ".".join(f.relative_to(ROOT.parent).with_suffix("").parts).removesuffix(".__init__"): set(imports(f))
            for f in ROOT.rglob("*.py")
        }
        graph = {name: deps & modules.keys() for name, deps in modules.items()}
        reachable = {}
        for name in TopologicalSorter(graph).static_order():
            reachable[name] = graph[name].union(*(reachable[dep] for dep in graph[name]))
            if name.startswith(("agentdocxkit.inspection.", "agentdocxkit.rendering.")):
                for dep in reachable[name]:
                    self.assertFalse(dep.startswith("agentdocxkit.source."), (name, dep))
                    self.assertNotIn(dep, {"agentdocxkit.preparation.document", "agentdocxkit.preparation.validation"})
            if name.startswith("agentdocxkit.domain."):
                for dep in modules[name]:
                    self.assertNotIn(dep.split(".")[0], {"docx", "lxml", "PIL", "subprocess"}, name)
                for dep in reachable[name]:
                    self.assertTrue(
                        dep.startswith("agentdocxkit.domain.") or dep == "agentdocxkit.diagnostics", (name, dep)
                    )
            if name.startswith(("agentdocxkit.inspection.", "agentdocxkit.rendering.", "agentdocxkit.preparation.")):
                forbidden = {
                    "agentdocxkit.cli",
                    "agentdocxkit.word.desktop",
                    "agentdocxkit.pipeline",
                    "agentdocxkit.audit",
                }
                self.assertFalse(forbidden & reachable[name], name)
                for side in ("rendering", "inspection"):
                    prefix = f"agentdocxkit.{side}."
                    if not name.startswith(prefix):
                        self.assertFalse(any(d.startswith(prefix) for d in reachable[name]), name)
