#!/usr/bin/env python3
import os
import sys

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

from rukomarscreener.classes.cli.RukomarCliRunner import RukomarCliRunner


def main():
    runner = RukomarCliRunner()
    runner.run(sys.argv[1:])


if __name__ == "__main__":
    main()
