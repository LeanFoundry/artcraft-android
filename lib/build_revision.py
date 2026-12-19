#!/usr/bin/env python3
"""The local build revision of release builds: 0.21.0.1, 0.21.0.2, … for upstream 0.21.0.

FILE (local/build-revisions/<app>) holds "<upstream version> <revision>" of the last successful
build. `next` prints the version the next build gets (the revision restarts at 1 when the
upstream version changed); `record` stores it once that build succeeded. A version that isn't
plain MAJOR.MINOR.PATCH (a pre-release) gets no revision.

Usage: build_revision.py next FILE UPSTREAM
       build_revision.py record FILE VERSION
"""

import re
import sys
from pathlib import Path

PLAIN = re.compile(r"\d+\.\d+\.\d+")


def next_version(file, upstream):
    if not PLAIN.fullmatch(upstream):
        return upstream
    last, rev = "", 0
    if file.is_file():
        parts = file.read_text().split()
        if len(parts) == 2 and parts[1].isdigit():
            last, rev = parts[0], int(parts[1])
    return f"{upstream}.{rev + 1 if last == upstream else 1}"


def record(file, version):
    upstream, _, rev = version.rpartition(".")
    if not PLAIN.fullmatch(upstream) or not rev.isdigit():
        return
    file.parent.mkdir(parents=True, exist_ok=True)
    file.write_text(f"{upstream} {rev}\n")


def main(argv):
    if len(argv) != 4 or argv[1] not in ("next", "record"):
        raise SystemExit(__doc__)
    if argv[1] == "next":
        print(next_version(Path(argv[2]), argv[3]))
    else:
        record(Path(argv[2]), argv[3])


if __name__ == "__main__":
    main(sys.argv)
