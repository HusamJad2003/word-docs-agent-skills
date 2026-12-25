"""Cross-platform safe OOXML unpacker for Microsoft Word (.docx/.dotx) files.

Prevents Zip Slip path traversal, Windows drive-rooted entries, and symlink entries.

Usage:
    python scripts/docx_toolkit/unpack.py input.docx output_dir [--pretty]
"""

from __future__ import annotations

import argparse
import sys
import zipfile
from pathlib import Path

_TOOLKIT_DIR = Path(__file__).resolve().parent
if str(_TOOLKIT_DIR) not in sys.path:
    sys.path.insert(0, str(_TOOLKIT_DIR))

from helpers import safe_extract  # noqa: E402
from helpers.xml_compat import parse_minidom_string  # noqa: E402


def _prettify_xml_files(out_dir: Path) -> int:
    formatted = 0
    for xml_file in list(out_dir.rglob("*.xml")) + list(out_dir.rglob("*.rels")):
        try:
            raw = xml_file.read_bytes()
            dom = parse_minidom_string(raw)
            pretty = dom.toprettyxml(indent="  ", encoding="UTF-8")
            xml_file.write_bytes(pretty)
            formatted += 1
        except Exception:
            continue
    return formatted


def unpack_docx(package_path: Path, output_dir: Path, pretty: bool = False) -> int:
    if not package_path.is_file():
        raise FileNotFoundError(f"Package not found: {package_path}")
    output_dir.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(package_path, "r") as zf:
        safe_extract(zf, output_dir)
    if pretty:
        _prettify_xml_files(output_dir)
    return sum(1 for p in output_dir.rglob("*") if p.is_file())


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Safely unpack a .docx/.dotx package to a directory."
    )
    parser.add_argument("input", type=Path, help="Input .docx/.dotx file")
    parser.add_argument("output_dir", type=Path, help="Destination directory")
    parser.add_argument(
        "--pretty",
        action="store_true",
        help="Pretty-print XML files (for human inspection; avoid before redlining diffs).",
    )
    args = parser.parse_args()
    try:
        count = unpack_docx(args.input, args.output_dir, pretty=args.pretty)
    except Exception as exc:
        print(f"Error: failed to unpack {args.input}: {exc}", file=sys.stderr)
        sys.exit(2)
    print(f"Unpacked {count} file(s) from {args.input} -> {args.output_dir}")


if __name__ == "__main__":
    main()
