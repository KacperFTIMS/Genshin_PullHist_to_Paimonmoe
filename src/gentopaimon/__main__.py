"""Entrypoint for `python -m gentopaimon` (GUI by default, CLI when arguments are given)."""

from __future__ import annotations

import sys
from typing import Sequence

from .cli import main as cli_main
from .gui import run_gui


def main(argv: Sequence[str] | None = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    if not args:
        run_gui()
        return 0
    return cli_main(args)


if __name__ == "__main__":
    raise SystemExit(main())
