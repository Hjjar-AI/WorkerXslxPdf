#!/usr/bin/env python3
"""Downloads the Tajawal font (SIL Open Font License) into ./fonts  -  run once:  python download_fonts.py"""
import sys
import urllib.request
from pathlib import Path

BASE = "https://raw.githubusercontent.com/google/fonts/main/ofl/tajawal/"
FILES = ("Tajawal-Regular.ttf", "Tajawal-Bold.ttf", "OFL.txt")


def main():
    folder = Path(__file__).resolve().parent / "fonts"
    folder.mkdir(exist_ok=True)
    for name in FILES:
        target = folder / name
        if target.exists() and target.stat().st_size > 1000:
            print("exists  ", name)
            continue
        try:
            urllib.request.urlretrieve(BASE + name, target)
            print("downloaded", name)
        except Exception as e:                         # no internet etc.
            print("FAILED  ", name, e, file=sys.stderr)
            return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
