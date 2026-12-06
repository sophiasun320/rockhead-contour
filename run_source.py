"""Run with Python after installing requirements, or with the bundled build deps."""
import sys
from pathlib import Path
root=Path(__file__).resolve().parent
if (root/"vendor").exists():
    import site
    sys.path.insert(0,str(root/"vendor"))
    site.addsitedir(str(root/"vendor"))
sys.path.insert(0,str(root/"src"))
import runpy
runpy.run_path(str(root/"src"/"app.py"),run_name="__main__")
