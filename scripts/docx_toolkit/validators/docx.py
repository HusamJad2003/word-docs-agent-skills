"""Validator for Microsoft Word (.docx/.dotx) OOXML files, XSD schemas, and Arabic/RTL."""

import random
import re
import tempfile
import zipfile
from collections import Counter
from pathlib import Path

import lxml.etree

from helpers import one_line, safe_extract
from helpers.docx_rtl import validate_docx_rtl
from helpers.xml_compat import parse_minidom_string, safe_lxml_fromstring, safe_lxml_parse

from .base import BaseSchemaValidator


class DOCXSchemaValidator(BaseSchemaValidator):

    WORD_2006_NAMESPACE = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    W14_NAMESPACE = "http://schemas.microsoft.com/office/word/2010/wordml"
    W16CID_NAMESPACE = "http://schemas.microsoft.com/office/word/2016/wordml/cid"

    ELEMENT_RELATIONSHIP_TYPES: dict[str, str] = {}

    def __init__(self, unpacked_dir, original_file=None, verbose=False, strict_rtl=False):
        super().__init__(unpacked_dir, original_file=original_file, verbose=verbose)
        self.strict_rtl = strict_rtl

    def validate(self):
        if not self.validate_xml():
            return False

        all_valid = True
        for check in (
            self.validate_namespaces,
            self.validate_unique_ids,
            self.validate_file_references,
            self.validate_content_types,
            self.validate_against_xsd,
            self.validate_whitespace_preservation,
            self.validate_deletions,
            self.validate_insertions,
            self.validate_all_relationship_ids,
            self.validate_id_constraints,
            self.validate_comment_markers,
            self.validate_style_ids,
            self.validate_rtl,
        ):
            if not check():
                all_valid = False

        self.compare_paragraph_counts()
        return all_valid

    def validate_rtl(self):
        return validate_docx_rtl(
            self.unpacked_dir, verbose=self.verbose, strict=self.strict_rtl
        )

    def validate_whitespace_preservation(self):
        errors = []
        for xml_file in self.xml_files:
            if xml_file.name != "document.xml":
                continue
            try:
                root = safe_lxml_parse(xml_file).getroot()
                for elem in root.iter(f"{{{self.WORD_2006_NAMESPACE}}}t"):
                    if elem.text and (
                        re.search(r"^[ \t\n\r]", elem.text)
                        or re.search(r"[ \t\n\r]$", elem.text)
                    ):
                        xml_space_attr = f"{{{self.XML_NAMESPACE}}}space"
                        if elem.attrib.get(xml_space_attr) != "preserve":
                            text_preview = (
                                repr(elem.text)[:50] + "..."
                                if len(repr(elem.text)) > 50
                                else repr(elem.text)
                            )
                            errors.append(
                                f"  {xml_file.relative_to(self.unpacked_dir)}: "
                                f"Line {elem.sourceline}: w:t element with whitespace missing "
                                f"xml:space='preserve': {text_preview}"
                            )
            except Exception as exc:
                errors.append(
                    f"  {xml_file.relative_to(self.unpacked_dir)}: Error: {exc}"
                )

        if errors:
            print(f"FAILED - Found {len(errors)} whitespace preservation violations:")
            for error in errors:
                print(error)
            return False
        if self.verbose:
            print("PASSED - All whitespace is properly preserved")
        return True

    def validate_deletions(self):
        errors = []
        for xml_file in self.xml_files:
            if xml_file.name != "document.xml":
                continue
            try:
                root = safe_lxml_parse(xml_file).getroot()
                namespaces = {"w": self.WORD_2006_NAMESPACE}

                for t_elem in root.xpath(".//w:del//w:t", namespaces=namespaces):
                    if t_elem.text:
                        preview = repr(t_elem.text)[:50]
                        errors.append(
                            f"  {xml_file.relative_to(self.unpacked_dir)}: "
                            f"Line {t_elem.sourceline}: <w:t> found within <w:del>: {preview}"
                        )

                for instr_elem in root.xpath(
                    ".//w:del//w:instrText", namespaces=namespaces
                ):
                    preview = repr(instr_elem.text or "")[:50]
                    errors.append(
                        f"  {xml_file.relative_to(self.unpacked_dir)}: "
                        f"Line {instr_elem.sourceline}: <w:instrText> found within <w:del> "
                        f"(use <w:delInstrText>): {preview}"
                    )
            except Exception as exc:
                errors.append(
                    f"  {xml_file.relative_to(self.unpacked_dir)}: Error: {exc}"
                )

        if errors:
            print(f"FAILED - Found {len(errors)} deletion validation violations:")
            for error in errors:
                print(error)
            return False
        if self.verbose:
            print("PASSED - No <w:t>/<w:instrText> found within <w:del>")
        return True

    def validate_insertions(self):
        errors = []
        for xml_file in self.xml_files:
            if xml_file.name != "document.xml":
                continue
            try:
                root = safe_lxml_parse(xml_file).getroot()
                namespaces = {"w": self.WORD_2006_NAMESPACE}
                invalid_elements = root.xpath(
                    ".//w:ins//w:delText[not(ancestor::w:del)]", namespaces=namespaces
                )
                for elem in invalid_elements:
                    preview = repr(elem.text or "")[:50]
                    errors.append(
                        f"  {xml_file.relative_to(self.unpacked_dir)}: "
                        f"Line {elem.sourceline}: <w:delText> within <w:ins>: {preview}"
                    )
            except Exception as exc:
                errors.append(
                    f"  {xml_file.relative_to(self.unpacked_dir)}: Error: {exc}"
                )

        if errors:
            print(f"FAILED - Found {len(errors)} insertion validation violations:")
            for error in errors:
                print(error)
            return False
        if self.verbose:
            print("PASSED - No stray <w:delText> elements within <w:ins>")
        return True

    def count_paragraphs_in_unpacked(self):
        for xml_file in self.xml_files:
            if xml_file.name != "document.xml":
                continue
            try:
                root = safe_lxml_parse(xml_file).getroot()
                return len(root.findall(f".//{{{self.WORD_2006_NAMESPACE}}}p"))
            except Exception as exc:
                print(f"Error counting paragraphs in unpacked document: {exc}")
        return 0

    def count_paragraphs_in_original(self):
        if self.original_file is None:
            return 0
        try:
            with tempfile.TemporaryDirectory() as temp_dir:
                with zipfile.ZipFile(self.original_file, "r") as zip_ref:
                    safe_extract(zip_ref, Path(temp_dir))
                doc_xml_path = Path(temp_dir) / "word" / "document.xml"
                root = safe_lxml_parse(doc_xml_path).getroot()
                return len(root.findall(f".//{{{self.WORD_2006_NAMESPACE}}}p"))
        except Exception as exc:
            print(f"Error counting paragraphs in original document: {exc}")
            return 0

    def compare_paragraph_counts(self):
        new_count = self.count_paragraphs_in_unpacked()
        if self.original_file is None:
            print(f"\nParagraphs: {new_count}")
            return
        original_count = self.count_paragraphs_in_original()
        diff = new_count - original_count
        diff_str = f"+{diff}" if diff > 0 else str(diff)
        print(f"\nParagraphs: {original_count} -> {new_count} ({diff_str})")

    def _parse_id_value(self, val: str, base: int = 16) -> int:
        return int(val, base)

    def validate_id_constraints(self):
        errors = []
        para_id_attr = f"{{{self.W14_NAMESPACE}}}paraId"
        durable_id_attr = f"{{{self.W16CID_NAMESPACE}}}durableId"

        for xml_file in self.xml_files:
            try:
                tree = safe_lxml_parse(xml_file)
                is_numbering = lxml.etree.QName(tree.getroot()).localname == "numbering"
                for elem in tree.iter():
                    if val := elem.get(para_id_attr):
                        try:
                            if self._parse_id_value(val, base=16) >= 0x80000000:
                                errors.append(
                                    f"  {xml_file.name}:{elem.sourceline}: paraId={val} >= 0x80000000"
                                )
                        except ValueError:
                            errors.append(
                                f"  {xml_file.name}:{elem.sourceline}: paraId={val} is not valid hex"
                            )
                    if val := elem.get(durable_id_attr):
                        base = 10 if is_numbering else 16
                        label = "decimal in numbering" if is_numbering else "hex"
                        try:
                            if self._parse_id_value(val, base=base) >= 0x7FFFFFFF:
                                errors.append(
                                    f"  {xml_file.name}:{elem.sourceline}: durableId={val} >= 0x7FFFFFFF"
                                )
                        except ValueError:
                            errors.append(
                                f"  {xml_file.name}:{elem.sourceline}: durableId={val} is not valid {label}"
                            )
            except Exception:
                continue

        if errors:
            print(f"FAILED - {len(errors)} ID constraint violations:")
            for err in errors:
                print(one_line(err, 300))
        elif self.verbose:
            print("PASSED - All paraId/durableId values within constraints")
        return not errors

    def _repeated_style_ids(self, styles_root) -> set[str]:
        attr = f"{{{self.WORD_2006_NAMESPACE}}}styleId"
        ids = Counter(
            s.get(attr)
            for s in styles_root.iter(f"{{{self.WORD_2006_NAMESPACE}}}style")
        )
        return {i for i, n in ids.items() if i is not None and n > 1}

    def _original_part(self, xml_file: Path) -> bytes | None:
        if self.original_file is None:
            return None
        name = xml_file.relative_to(self.unpacked_dir).as_posix()
        try:
            with zipfile.ZipFile(self.original_file) as zf:
                return zf.read(name)
        except (KeyError, OSError, zipfile.BadZipFile):
            return None

    def validate_style_ids(self):
        errors = []
        styles_tag = f"{{{self.WORD_2006_NAMESPACE}}}styles"
        if self.original_file is None:
            return True

        for xml_file in self.xml_files:
            try:
                root = safe_lxml_parse(xml_file).getroot()
                if root.tag != styles_tag:
                    continue
                repeated = self._repeated_style_ids(root)
                original = self._original_part(xml_file) if repeated else None
                if original is not None:
                    repeated -= self._repeated_style_ids(safe_lxml_fromstring(original))
            except Exception:
                continue
            errors.extend(
                f"  {xml_file.relative_to(self.unpacked_dir)}: style id {style_id!r:.40} "
                "is defined more than once"
                for style_id in sorted(repeated)
            )

        if errors:
            print(f"FAILED - Found {len(errors)} duplicate style id(s):")
            for error in errors:
                print(one_line(error, 300))
        elif self.verbose:
            print("PASSED - No duplicate style IDs introduced")
        return not errors

    def validate_comment_markers(self):
        errors = []
        document_xml = None
        comments_xml = None
        for xml_file in self.xml_files:
            if xml_file.name == "document.xml" and "word" in xml_file.parts:
                document_xml = xml_file
            elif xml_file.name == "comments.xml":
                comments_xml = xml_file

        if not document_xml:
            if self.verbose:
                print("PASSED - No document.xml found (skipping comment validation)")
            return True

        try:
            doc_root = safe_lxml_parse(document_xml).getroot()
            namespaces = {"w": self.WORD_2006_NAMESPACE}
            id_attr = f"{{{self.WORD_2006_NAMESPACE}}}id"

            range_starts = {
                e.get(id_attr)
                for e in doc_root.xpath(".//w:commentRangeStart", namespaces=namespaces)
            }
            range_ends = {
                e.get(id_attr)
                for e in doc_root.xpath(".//w:commentRangeEnd", namespaces=namespaces)
            }
            references = {
                e.get(id_attr)
                for e in doc_root.xpath(".//w:commentReference", namespaces=namespaces)
            }

            for comment_id in sorted(
                range_ends - range_starts,
                key=lambda x: int(x) if x and x.isdigit() else 0,
            ):
                errors.append(
                    f'  document.xml: commentRangeEnd id="{comment_id}" has no matching commentRangeStart'
                )
            for comment_id in sorted(
                range_starts - range_ends,
                key=lambda x: int(x) if x and x.isdigit() else 0,
            ):
                errors.append(
                    f'  document.xml: commentRangeStart id="{comment_id}" has no matching commentRangeEnd'
                )

            if comments_xml and comments_xml.exists():
                comments_root = safe_lxml_parse(comments_xml).getroot()
                comment_ids = {
                    e.get(id_attr)
                    for e in comments_root.xpath(".//w:comment", namespaces=namespaces)
                }
                for comment_id in sorted(
                    (range_starts | range_ends | references) - comment_ids,
                    key=lambda x: int(x) if x and x.isdigit() else 0,
                ):
                    if comment_id:
                        errors.append(
                            f'  document.xml: marker id="{comment_id}" references non-existent comment'
                        )
        except Exception as exc:
            errors.append(f"  Error parsing XML: {exc}")

        if errors:
            print(f"FAILED - {len(errors)} comment marker violations:")
            for error in errors:
                print(error)
            return False
        if self.verbose:
            print("PASSED - All comment markers properly paired")
        return True

    def repair(self) -> int:
        repairs = super().repair()
        repairs += self.repair_paraId()
        repairs += self.repair_durableId()
        return repairs

    def repair_paraId(self) -> int:
        repairs = 0
        for xml_file in self.xml_files:
            try:
                content = xml_file.read_text(encoding="utf-8")
                dom = parse_minidom_string(content)
                pending = []
                modified = False
                for elem in dom.getElementsByTagName("*"):
                    if not elem.hasAttribute("w14:paraId"):
                        continue
                    para_id = elem.getAttribute("w14:paraId")
                    try:
                        needs_repair = self._parse_id_value(para_id, base=16) >= 0x80000000
                    except ValueError:
                        needs_repair = True
                    if needs_repair:
                        new_id = f"{random.randint(1, 0x7FFFFFFE):08X}"
                        elem.setAttribute("w14:paraId", new_id)
                        pending.append(
                            f"  Repaired: {xml_file.name}: paraId {para_id} -> {new_id}"
                        )
                        modified = True
                if modified:
                    xml_file.write_bytes(dom.toxml(encoding="UTF-8"))
                    for message in pending:
                        print(message)
                    repairs += len(pending)
            except Exception:
                pass
        return repairs

    def repair_durableId(self) -> int:
        durable_id_attrs = ("w16cid:durableId", "w16cex:durableId")
        repairs = 0
        renames: dict = {}

        for xml_file in self.xml_files:
            try:
                content = xml_file.read_text(encoding="utf-8")
                dom = parse_minidom_string(content)
                is_numbering = dom.documentElement.localName == "numbering"
                base = 10 if is_numbering else 16
                pending = []
                seen_in_file = set()
                modified = False

                for elem in dom.getElementsByTagName("*"):
                    for attr_name in durable_id_attrs:
                        if not elem.hasAttribute(attr_name):
                            continue
                        durable_id = elem.getAttribute(attr_name)
                        try:
                            key = self._parse_id_value(durable_id, base=base)
                            needs_repair = key >= 0x7FFFFFFF
                        except ValueError:
                            key = durable_id
                            needs_repair = True

                        if needs_repair:
                            if key in seen_in_file:
                                value = random.randint(1, 0x7FFFFFFE)
                            else:
                                seen_in_file.add(key)
                                if key not in renames:
                                    renames[key] = random.randint(1, 0x7FFFFFFE)
                                value = renames[key]
                            new_id = str(value) if is_numbering else f"{value:08X}"
                            elem.setAttribute(attr_name, new_id)
                            pending.append(
                                f"  Repaired: {xml_file.name}: durableId {durable_id} -> {new_id}"
                            )
                            modified = True

                if modified:
                    xml_file.write_bytes(dom.toxml(encoding="UTF-8"))
                    for message in pending:
                        print(message)
                    repairs += len(pending)
            except Exception:
                pass

        return repairs
