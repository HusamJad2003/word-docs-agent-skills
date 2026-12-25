"""Cross-platform atomic OOXML packer for Microsoft Word (.docx/.dotx) packages.

Strips ZIP folder entries (which break OneDrive/SharePoint co-editing) and stores
[Content_Types].xml uncompressed (ZIP_STORED) for maximum Office compatibility.

Usage:
    python scripts/docx_toolkit/pack.py unpacked_dir output.docx [--validate]
"""

from __future__ import annotations

import argparse
import subprocess
import sys
from pathlib import Path

_TOOLKIT_DIR = Path(__file__).resolve().parent
if str(_TOOLKIT_DIR) not in sys.path:
    sys.path.insert(0, str(_TOOLKIT_DIR))

from helpers import folder_entries, rezip  # noqa: E402


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Atomically pack an unpacked OOXML directory into a .docx/.dotx file."
    )
    parser.add_argument("input_dir", type=Path, help="Unpacked OOXML directory")
    parser.add_argument("output", type=Path, help="Output .docx/.dotx path")
    parser.add_argument(
        "--validate",
        action="store_true",
        help="Run validate.py on the packed output after creation.",
    )
    args = parser.parse_args()

    if not args.input_dir.is_dir():
        print(f"Error: not a directory: {args.input_dir}", file=sys.stderr)
        sys.exit(2)

    try:
        rezip(args.input_dir, args.output)
    except Exception as exc:
        print(f"Error: failed to pack {args.input_dir}: {exc}", file=sys.stderr)
        sys.exit(2)

    folders = folder_entries(args.output)
    if folders:
        print(f"Warning: {len(folders)} folder entries present unexpectedly.", file=sys.stderr)

    size = args.output.stat().st_size
    print(f"Packed {args.input_dir} -> {args.output} ({size} bytes)")

    if args.validate:
        validator = _TOOLKIT_DIR / "validate.py"
        res = subprocess.run([sys.executable, str(validator), str(args.output)], check=False)
        sys.exit(res.returncode)


if __name__ == "__main__":
    main()
