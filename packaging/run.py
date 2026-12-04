"""OfficeDiff launcher for the release package (no pip install needed).

Usage:  python run.py OLD_FILE NEW_FILE [options]
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path[:0] = [HERE, os.path.join(HERE, "vendor")]

if sys.version_info < (3, 11):
    sys.exit("OfficeDiff needs Python 3.11 or newer (found %d.%d)." % sys.version_info[:2])

from officediff.cli import main  # noqa: E402

sys.exit(main())
