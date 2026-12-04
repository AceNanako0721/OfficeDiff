#!/usr/bin/env python3
"""OfficeDiff launcher with a console window (shows progress and errors).

    python run.py                  open the start page in your browser
    python run.py OLD NEW          compare two files right away

Close the console window (or press Ctrl+C) to quit.  For a launch without a
console window, double-click OfficeDiff.pyw instead.
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path[:0] = [HERE, os.path.join(HERE, "vendor")]

if sys.version_info < (3, 11):
    sys.exit("OfficeDiff needs Python 3.11 or newer (found %d.%d)." % sys.version_info[:2])

from officediff.cli import main  # noqa: E402

sys.exit(main())
