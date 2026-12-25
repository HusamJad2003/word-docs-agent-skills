"""Safe XML parsing compatibility layer (Python 3.14+ portable).

Uses ``defusedxml`` whenever installed. When ``defusedxml`` is absent, safely
falls back to stdlib ``xml.etree.ElementTree`` / ``xml.dom.minidom`` while
rejecting ``<!DOCTYPE`` and ``<!ENTITY`` declarations before parsing to mitigate
XXE and billion-laughs entity expansion attacks.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Union

import lxml.etree

_UNSAFE_DECL_RE = re.compile(rb"<!\s*(?:DOCTYPE|ENTITY)\b", re.IGNORECASE)

try:
    import defusedxml.ElementTree as ET
    import defusedxml.minidom as minidom
    from defusedxml.common import DefusedXmlException

    USING_DEFUSEDXML = True
except ImportError:  # pragma: no cover - exercised when defusedxml is absent
    import xml.dom.minidom as _stdlib_minidom
    import xml.etree.ElementTree as _stdlib_et

    USING_DEFUSEDXML = False

    class DefusedXmlException(ValueError):
        """Raised when unsafe XML constructs (DTD/ENTITY) are encountered."""

    def _reject_unsafe_xml(data: Union[str, bytes]) -> bytes:
        raw = data.encode("utf-8", errors="strict") if isinstance(data, str) else bytes(data)
        if _UNSAFE_DECL_RE.search(raw):
            raise DefusedXmlException(
                "Unsafe XML declaration (DOCTYPE/ENTITY) blocked by xml_compat"
            )
        return raw

    class _SafeETProxy:
        ParseError = _stdlib_et.ParseError
        Element = _stdlib_et.Element
        ElementTree = _stdlib_et.ElementTree

        @staticmethod
        def parse(source):
            if isinstance(source, (str, Path)):
                raw = Path(source).read_bytes()
            else:
                raw = source.read()
                if isinstance(raw, str):
                    raw = raw.encode("utf-8")
            _reject_unsafe_xml(raw)
            return _stdlib_et.ElementTree(_stdlib_et.fromstring(raw))

        @staticmethod
        def fromstring(text):
            raw = _reject_unsafe_xml(text)
            return _stdlib_et.fromstring(raw)

        def __getattr__(self, name):
            return getattr(_stdlib_et, name)

    class _SafeMinidomProxy:
        @staticmethod
        def parseString(string):
            raw = _reject_unsafe_xml(string)
            return _stdlib_minidom.parseString(raw)

        @staticmethod
        def parse(file):
            if isinstance(file, (str, Path)):
                raw = Path(file).read_bytes()
            else:
                raw = file.read()
                if isinstance(raw, str):
                    raw = raw.encode("utf-8")
            _reject_unsafe_xml(raw)
            return _stdlib_minidom.parseString(raw)

        def __getattr__(self, name):
            return getattr(_stdlib_minidom, name)

    ET = _SafeETProxy()  # type: ignore[assignment]
    minidom = _SafeMinidomProxy()  # type: ignore[assignment]


def safe_lxml_parser() -> lxml.etree.XMLParser:
    """Return an lxml XMLParser hardened against XXE and network access."""
    return lxml.etree.XMLParser(
        resolve_entities=False,
        no_network=True,
        dtd_validation=False,
        load_dtd=False,
    )


def safe_lxml_parse(path: Union[str, Path]) -> lxml.etree._ElementTree:
    """Safely parse an XML file into an lxml ElementTree."""
    p = Path(path)
    raw = p.read_bytes()
    if _UNSAFE_DECL_RE.search(raw):
        raise DefusedXmlException(
            f"Unsafe XML declaration (DOCTYPE/ENTITY) blocked in {p.name}"
        )
    return lxml.etree.parse(str(p), parser=safe_lxml_parser())


def safe_lxml_fromstring(data: Union[str, bytes]) -> lxml.etree._Element:
    """Safely parse an XML string/bytes payload into an lxml Element."""
    raw = data.encode("utf-8") if isinstance(data, str) else bytes(data)
    if _UNSAFE_DECL_RE.search(raw):
        raise DefusedXmlException(
            "Unsafe XML declaration (DOCTYPE/ENTITY) blocked by xml_compat"
        )
    return lxml.etree.fromstring(raw, parser=safe_lxml_parser())


def parse_minidom_string(content: Union[str, bytes]):
    """Safely parse XML string/bytes into a DOM Document."""
    return minidom.parseString(content)


def parser_backend_label() -> str:
    return "defusedxml" if USING_DEFUSEDXML else "stdlib+xxe-guard"
