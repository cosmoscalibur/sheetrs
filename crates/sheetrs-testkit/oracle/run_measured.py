#!/usr/bin/env python3
"""Runs a command and prints how long it took and the most memory it held.

`run_measured.py <label> <command> [args...]` prints `label<TAB>wall_ms<TAB>max_rss_kib<TAB>exit` to
the standard error, with the standard output and error of the command left as they are.
"""

import os
import subprocess
import sys
import time


def main():
    label, command = sys.argv[1], sys.argv[2:]
    started = time.monotonic()
    child = subprocess.Popen(command)
    _, status, usage = os.wait4(child.pid, 0)
    elapsed = (time.monotonic() - started) * 1000
    code = os.waitstatus_to_exitcode(status)
    print(f"{label}\t{elapsed:.0f}\t{usage.ru_maxrss}\t{code}", file=sys.stderr)
    sys.exit(code)


main()
