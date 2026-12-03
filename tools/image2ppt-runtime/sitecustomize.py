"""Restore normal script-directory imports for the isolated embedded Python.

Windows ``._pth`` isolation omits the executed script's directory from
``sys.path``. Upstream Image2PPT runs its local modules as subprocess scripts,
so they need the same import behavior as an ordinary CPython installation.
"""

import sys
from pathlib import Path

if sys.argv and sys.argv[0] not in ("", "-c", "-m"):
    script = Path(sys.argv[0]).resolve()
    if script.is_file():
        sys.path.insert(0, str(script.parent))
