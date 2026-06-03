"""Shared initialization for numbered scripts in this package.

Every numbered script (1a, 1b, ..., 7) imports from `modules` and therefore
loads this file first. We use that to guarantee UTF-8 stdout on Windows so
that ✓ / ✗ / arrow characters in print() output don't crash with
`'charmap' codec can't encode character ...` on cp1252 consoles.
"""

import sys

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except AttributeError:
    pass
