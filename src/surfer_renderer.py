"""Export contour and borehole maps from the same Surfer 8 map frame."""
import ctypes
import os
from pathlib import Path
import subprocess
import sys


def render(template, grid, points, contours, holes, bounds, zmin, zmax, scale, interval=1):
    host = Path(os.environ["SystemRoot"]) / "System32" / "cscript.exe"
    script = template.with_name("render.vbs")
    args = [host, "//NoLogo", "//T:150", script, template, grid, points, contours,
            holes, *bounds, zmin, zmax, scale, interval]
    frozen = getattr(sys, "frozen", False)
    if frozen:
        ctypes.windll.kernel32.SetDllDirectoryW(None)
    try:
        result = subprocess.run(list(map(str, args)), capture_output=True, timeout=160,
                                creationflags=subprocess.CREATE_NO_WINDOW)
    finally:
        if frozen:
            ctypes.windll.kernel32.SetDllDirectoryW(str(sys._MEIPASS))
    if result.returncode or result.stderr.strip():
        message = (result.stderr or result.stdout).decode("mbcs", errors="replace").strip()
        raise RuntimeError("Surfer 8 导出失败。" + message)
    if not all(path.is_file() and path.stat().st_size for path in (contours, holes)):
        raise RuntimeError("Surfer 8 未生成完整的两张 DXF。")
