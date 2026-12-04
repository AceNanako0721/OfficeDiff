#!/bin/sh
# OfficeDiff launcher: ./officediff.sh old.xlsx new.xlsx
exec python3 "$(dirname "$0")/run.py" "$@"
