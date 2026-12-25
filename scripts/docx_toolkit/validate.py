"""Command-line validator for Microsoft Word (.docx/.dotx) OOXML packages.

Validates XML well-formedness, namespaces, unique IDs, OPC relationships,
content types, ISO/IEC 29500-4 XSD schemas, tracked-changes integrity
(redlining), and Arabic/RTL OOXML engineering (<w:bidi/>, <w:rtl/>,
<w:bidiVisual/>, <w:bCs/>, and Presentation Forms reversed-text detection).

Usage:
    python scripts/docx_toolkit/validate.py <path> [--original orig.docx]
        [--auto-repair] [--author NAME] [--strict-rtl] [-v]

The first argument can be either:
- An unpacked OOXML directory
- A packed .docx/.dotx/.docm/.dotm file (unpacked safely to a temp dir)

Auto-repair fixes:
- w14:paraId values >= 0x80000000
- w16cid:durableId / w16cex:durableId values >= 0x7FFFFFFF
- Missing xml:space="preserve" on w:t / w:delText / w:instrText / w:delInstrText
"""

from __future__ import annotations

import argparse
import sys
import tempfile
import zipfile
from pathlib import Path

_TOOLKIT_DIR = Path(__file__).resolve().parent
if str(_TOOLKIT_DIR) not in sys.path:
    sys.path.insert(0, str(_TOOLKIT_DIR))

from helpers import OOXML_FAMILY, folder_entries, rezip, safe_extract  # noqa: E402
from helpers.xml_compat import ET, DefusedXmlException, parser_backend_label  # noqa: E402
from validators import DOCXSchemaValidator, RedliningValidator  # noqa: E402

WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _count(folders: list[str]) -> str:
    return "1 folder entry" if len(folders) == 1 else f"{len(folders)} folder entries"


def _fail(message: str) -> None:
    print(f"Error: {message}", file=sys.stderr)
    sys.exit(2)


def _unpack(package: Path, dest: Path) -> None:
    try:
        with zipfile.ZipFile(package, "r") as zf:
            safe_extract(zf, dest)
    except Exception as exc:
        _fail(f"cannot unpack {package}: {exc}")


def _has_tracked_changes(unpacked_dir: Path) -> bool:
    document = unpacked_dir / "word" / "document.xml"
    if not document.is_file():
        return False
    try:
        root = ET.parse(document).getroot()
    except (ET.ParseError, DefusedXmlException):
        return False
    tracked = {f"{{{WORD_NS}}}ins", f"{{{WORD_NS}}}del"}
    return any(elem.tag in tracked for elem in root.iter())


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Validate Word (.docx/.dotx) OOXML files, XSD schemas, redlining, and Arabic RTL."
    )
    parser.add_argument(
        "path",
        help="Path to unpacked directory or packed Word file (.docx/.dotx/.docm/.dotm)",
    )
    parser.add_argument(
        "--original",
        required=False,
        default=None,
        help="Optional original Word file for diff-based XSD checks and redlining validation.",
    )
    parser.add_argument(
        "-v",
        "--verbose",
        action="store_true",
        help="Enable verbose per-check output.",
    )
    parser.add_argument(
        "--auto-repair",
        action="store_true",
        help="Repair paraId/durableId limits and missing xml:space='preserve' in place.",
    )
    parser.add_argument(
        "--author",
        default=None,
        help="Enable tracked-change verification against --original (flags untracked text edits).",
    )
    parser.add_argument(
        "--strict-rtl",
        action="store_true",
        help="Promote Arabic/RTL warnings (missing <w:bidi/>, <w:rtl/>, w:cs font, <w:bCs/>, <w:bidiVisual/>) to errors.",
    )
    args = parser.parse_args()

    if args.author is not None and not args.original:
        _fail("--author requires --original")

    path = Path(args.path)
    if not path.exists():
        _fail(f"{path} does not exist")

    original_file = None
    if args.original:
        original_file = Path(args.original)
        if not original_file.is_file():
            _fail(f"{original_file} is not a file")
        if original_file.suffix.lower() not in OOXML_FAMILY:
            _fail(f"{original_file} must be one of: {', '.join(sorted(OOXML_FAMILY))}")
        with tempfile.TemporaryDirectory() as scratch:
            _unpack(original_file, Path(scratch))

    target_suffix = (original_file or path).suffix.lower()
    if path.is_file() and path.suffix.lower() not in OOXML_FAMILY:
        _fail(
            f"Unsupported file type {path.suffix}. Expected one of: {', '.join(sorted(OOXML_FAMILY))}."
        )
    if path.is_dir() and original_file is None:
        if not (path / "word" / "document.xml").is_file():
            _fail(
                f"{path} does not contain word/document.xml; pass a valid unpacked .docx directory."
            )
    elif target_suffix not in OOXML_FAMILY:
        _fail(f"Cannot determine Word file type from {path}.")

    if args.verbose:
        print(f"XML parser backend: {parser_backend_label()}")

    packed_file = None
    temp_dir_ctx = None
    if path.is_file():
        packed_file = path
        temp_dir_ctx = tempfile.TemporaryDirectory()
        unpacked_dir = Path(temp_dir_ctx.name)
        _unpack(path, unpacked_dir)
    else:
        unpacked_dir = path

    validators = [
        DOCXSchemaValidator(
            unpacked_dir,
            original_file,
            verbose=args.verbose,
            strict_rtl=args.strict_rtl,
        )
    ]
    if args.author is not None:
        validators.append(
            RedliningValidator(unpacked_dir, original_file, verbose=args.verbose)
        )
    elif original_file and _has_tracked_changes(unpacked_dir):
        print(
            "Note: this document has tracked changes; they were not "
            "checked against the original (pass --author to check)."
        )

    folders = folder_entries(packed_file) if packed_file is not None else []

    unsaved_repairs = 0
    if args.auto_repair:
        total_repairs = sum(v.repair() for v in validators)
        if total_repairs:
            print(f"Auto-repaired {total_repairs} issue(s)")
        if packed_file is not None and (total_repairs or folders):
            try:
                rezip(unpacked_dir, packed_file)
            except OSError as exc:
                unsaved_repairs = total_repairs
                left = []
                if total_repairs:
                    left.append(f"{total_repairs} repair(s) not saved")
                if folders:
                    left.append(f"{_count(folders)} in its ZIP")
                print(
                    f"Could not write {packed_file} ({exc.strerror or exc}): "
                    f"left with {' and '.join(left)}."
                )
            else:
                if folders:
                    print(f"Removed {_count(folders)} from the ZIP")
                print(f"Wrote repaired file to {packed_file}")
    elif folders:
        print(
            f"Note: {_count(folders)} in the ZIP. Such files can fail to open or co-edit "
            "in OneDrive/SharePoint. Repack via scripts/docx_toolkit/pack.py to strip them."
        )

    try:
        success = all(v.validate() for v in validators)
        if unsaved_repairs:
            print(
                f"FAILED - {packed_file} was not rewritten and still has {unsaved_repairs} "
                "unwritten repair(s)."
            )
            success = False
    finally:
        if temp_dir_ctx is not None:
            temp_dir_ctx.cleanup()

    if success:
        print("All validations PASSED!")

    sys.exit(0 if success else 1)


if __name__ == "__main__":
    main()
