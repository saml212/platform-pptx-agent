"""CLI entrypoint for the lean Rockie PPTAgent wrapper."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from .wrapper import render_presentation


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", required=True)
    parser.add_argument("--output", required=True)
    args = parser.parse_args(argv)

    try:
        request = json.loads(Path(args.input).read_text())
    except Exception as exc:
        print(json.dumps({"ok": False, "error": f"invalid input: {exc}"}), file=sys.stderr)
        return 2

    try:
        result = render_presentation(request, args.output)
    except ValueError as exc:
        message = str(exc)
        code = 3 if "slide_count" in message else 2
        print(json.dumps({"ok": False, "error": message}), file=sys.stderr)
        return code
    except Exception as exc:
        print(json.dumps({"ok": False, "error": str(exc)}), file=sys.stderr)
        return 4

    print(json.dumps(result))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
