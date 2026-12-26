# -*- coding: utf-8 -*-
"""Compile and run C test programs in a directory.

Usage:
    python verify_c.py --dir work/code_tests
    python verify_c.py --dir work/code_tests --gcc "C:/.../gcc.exe"

For each foo.c:
- compile foo.c -> foo.exe
- if foo.in exists, run with it as stdin
- write actual output to foo.out
- if foo.expected exists, compare stdout exactly (strip trailing whitespace)
- if no .expected, only require exit code 0

Only put complete, correct programs here. Intentional error demos
(a = b; char s[5] = "hello";) must stay in the handout, not in code_tests.
"""
from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

DEFAULT_GCC = r"C:\Program Files (x86)\Dev-Cpp\MinGW32\bin\gcc.exe"


def norm(s: str) -> str:
    return "\n".join(line.rstrip() for line in s.replace("\r\n", "\n").strip().split("\n"))


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--dir", required=True)
    parser.add_argument("--gcc", default=DEFAULT_GCC)
    parser.add_argument("--std", default="c99")
    parser.add_argument("--timeout", type=int, default=10)
    args = parser.parse_args()

    src_dir = Path(args.dir).resolve()
    if not src_dir.is_dir():
        raise SystemExit(f"not a directory: {src_dir}")
    gcc = Path(args.gcc)
    if not gcc.exists():
        raise SystemExit(f"gcc not found: {gcc}")

    # Use an ASCII work directory on Windows: gcc/cc1 can fail on Chinese paths.
    if os.name == "nt":
        work = Path(r"C:\Temp\c_handout_verify")
    else:
        work = Path(tempfile.gettempdir()) / "c_handout_verify"
    try:
        work.mkdir(parents=True, exist_ok=True)
    except OSError:
        work = src_dir / ".verify"
        work.mkdir(parents=True, exist_ok=True)

    env = os.environ.copy()
    env["PATH"] = str(gcc.parent) + os.pathsep + env.get("PATH", "")
    env["TMP"] = str(work)
    env["TEMP"] = str(work)

    sources = sorted(src_dir.glob("*.c"))
    if not sources:
        raise SystemExit(f"no .c files in {src_dir}")

    passed = 0
    failed = []
    for src in sources:
        local = work / src.name
        shutil.copy2(src, local)
        exe = work / (src.stem + ".exe")
        cmd = [str(gcc), "-pipe", f"-std={args.std}", "-Wall", "-Wextra", "-o", str(exe), local.name]
        cp = subprocess.run(cmd, cwd=work, env=env, capture_output=True, text=True,
                            encoding="utf-8", errors="replace")
        if cp.returncode != 0:
            print(f"[FAIL compile] {src.name}")
            print((cp.stderr or cp.stdout)[-2000:])
            failed.append(src.name)
            continue

        in_file = src.with_suffix(".in")
        stdin = None
        if in_file.exists():
            stdin = in_file.open("r", encoding="utf-8")
        try:
            rp = subprocess.run([str(exe)], cwd=work, env=env, stdin=stdin,
                                capture_output=True, text=True, encoding="utf-8",
                                errors="replace", timeout=args.timeout)
        finally:
            if stdin:
                stdin.close()

        out_file = src.with_suffix(".out")
        out_file.write_text(rp.stdout, encoding="utf-8")
        if rp.returncode != 0:
            print(f"[FAIL run] {src.name} exit={rp.returncode}")
            print((rp.stderr or "")[-1000:])
            failed.append(src.name)
            continue

        exp_file = src.with_suffix(".expected")
        if exp_file.exists():
            expected = exp_file.read_text(encoding="utf-8", errors="replace")
            if norm(rp.stdout) != norm(expected):
                print(f"[FAIL output] {src.name}")
                print("--- expected ---")
                print(expected[:1000])
                print("--- actual ---")
                print(rp.stdout[:1000])
                failed.append(src.name)
                continue

        print(f"[OK] {src.name}")
        passed += 1

    print(f"\n{passed}/{len(sources)} passed")
    if failed:
        print("failed:", ", ".join(failed))
        sys.exit(1)


if __name__ == "__main__":
    main()
