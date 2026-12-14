"""Measure the source CLI on synthetic reports, one fresh process per sample."""

import argparse
import os
import statistics
import subprocess
import sys
import tempfile
import time
from pathlib import Path

from PIL import Image


def report(size: int, images: int) -> str:
    blocks = ['+++\ntitle="性能基准"\nsubtitle="合成语料"\n+++\n\n# 性能基准报告']
    for i in range(1, size + 1):
        target = "ref:r1" if i == 1 else f"tab:t{i - 1}"
        blocks.extend(
            [
                f"## 第 {i} 节",
                f"第 {i} 段正文，参见 [@{target}]。 行内公式 $a_{i}+b_{i}$，用于测量渲染开销。",
                "\n".join(f"- 列表项 {i}-{label}" for label in "甲乙丙"),
                "| 指标 | 数值 | 备注 |\n| --- | --- | --- |\n| 样本 1 | 1 | 合成数据 |\n| 样本 2 | 2 | 合成数据 |",
                f'{{: id="tab:t{i}", caption="数据表 {i}" }}',
            ]
        )
        if i <= images:
            blocks.extend([f"![示意图 {i}](tiny.png)", f'{{: id="fig:f{i}", caption="示意图 {i}" }}'])
        blocks.extend([f"$$\ny_{{{i}}} = a_{{{i}}} x + b_{{{i}}}\n$$", f'{{: id="eq:e{i}" }}'])
    blocks.append("::: references\n- {#ref:r1} 合成文献一。\n- {#ref:r2} 合成文献二。\n:::\n")
    return "\n\n".join(blocks)


def peak_mib() -> float:
    if sys.platform == "win32":
        import ctypes
        from ctypes import wintypes

        class Counters(ctypes.Structure):
            _fields_ = [
                ("cb", wintypes.DWORD),
                ("faults", wintypes.DWORD),
                ("peak", ctypes.c_size_t),
                ("rest", ctypes.c_size_t * 7),
            ]

        counters = Counters()
        handle = wintypes.HANDLE(-1)
        if not ctypes.windll.psapi.GetProcessMemoryInfo(handle, ctypes.byref(counters), ctypes.sizeof(counters)):
            raise ctypes.WinError()
        return counters.peak / 2**20

    import resource

    return resource.getrusage(resource.RUSAGE_SELF).ru_maxrss / (2**20 if sys.platform == "darwin" else 1024)


def measure(root: Path, args: list[str]) -> tuple[float, float]:
    env = dict(os.environ, PYTHONPATH=str(Path(__file__).resolve().parents[1] / "src"))
    start = time.perf_counter()
    result = subprocess.run(
        [sys.executable, str(Path(__file__).resolve()), "--worker", *args], cwd=root, env=env, capture_output=True
    )
    elapsed = time.perf_counter() - start
    if result.returncode:
        sys.stderr.buffer.write(result.stdout + result.stderr)
        result.check_returncode()
    return elapsed, float(result.stdout.splitlines()[-1])


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--sizes", nargs="+", type=int, default=[10, 100, 500])
    parser.add_argument("--repeat", type=int, default=3)
    opts = parser.parse_args()
    if min(opts.sizes) < 10 or opts.repeat < 1:
        parser.error("sizes must be >= 10 and repeat >= 1")
    print("sections,images,command,median_seconds,max_peak_mib")
    with tempfile.TemporaryDirectory() as directory:
        root = Path(directory)
        Image.new("RGB", (100, 100), "blue").save(root / "tiny.png")
        for size in opts.sizes:
            for images in sorted({10, size}):
                (root / "report.md").write_text(report(size, images), encoding="utf-8")
                for command in [
                    ["check", "report.md"],
                    ["build", "report.md", "-o", "report.docx", "--force"],
                    ["audit", "report.docx", "--source", "report.md"],
                ]:
                    runs = [measure(root, command) for _ in range(opts.repeat)]
                    print(
                        f"{size},{images},{command[0]},{statistics.median(t for t, _ in runs):.3f},{max(m for _, m in runs):.1f}",
                        flush=True,
                    )


if __name__ == "__main__":
    if sys.argv[1:2] == ["--worker"]:
        from agentdocxkit.cli import main as cli

        status = cli(sys.argv[2:])
        print(peak_mib())
        sys.exit(status)
    main()
