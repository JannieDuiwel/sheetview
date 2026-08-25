"""Windows double-click shim. All logic lives in launcher.py."""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from sheetview.launcher import main  # noqa: E402

sys.exit(main(sys.argv[1:]))
