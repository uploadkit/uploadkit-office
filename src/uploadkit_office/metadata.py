"""Office document metadata and structure inspection (ZIP/OOXML/ODF)."""

from __future__ import annotations

import io
import zipfile
from dataclasses import dataclass
from enum import Enum
from xml.etree import ElementTree as ET

from uploadkit import InvalidFileContent

UPLOADER_OFFICE_ATTR = "uploader_office_metadata"

_ZIP_MAGIC = b"PK\x03\x04"
_OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

_CONTENT_TYPES = "[Content_Types].xml"
_RELS_NS = {
    "r": "http://schemas.openxmlformats.org/package/2006/relationships",
}


class OfficeKind(str, Enum):
    DOCX = "docx"
    XLSX = "xlsx"
    PPTX = "pptx"
    ODT = "odt"
    ODS = "ods"


@dataclass(frozen=True, slots=True)
class OfficeMetadata:
    """Read-only office document inspection result."""

    kind: OfficeKind
    has_macros: bool
    has_external_links: bool
    has_embedded_objects: bool
    part_count: int
    sheet_count: int | None = None
    slide_count: int | None = None
    creator: str | None = None
    app_name: str | None = None


_KIND_REQUIRED: dict[OfficeKind, tuple[str, ...]] = {
    OfficeKind.DOCX: ("word/document.xml",),
    OfficeKind.XLSX: ("xl/workbook.xml",),
    OfficeKind.PPTX: ("ppt/presentation.xml",),
    OfficeKind.ODT: ("content.xml", "mimetype"),
    OfficeKind.ODS: ("content.xml", "mimetype"),
}

_EXT_TO_KIND: dict[str, OfficeKind] = {
    "docx": OfficeKind.DOCX,
    "xlsx": OfficeKind.XLSX,
    "pptx": OfficeKind.PPTX,
    "odt": OfficeKind.ODT,
    "ods": OfficeKind.ODS,
}

_CONTENT_TYPE_HINTS: dict[str, OfficeKind] = {
    "wordprocessingml": OfficeKind.DOCX,
    "spreadsheetml": OfficeKind.XLSX,
    "presentationml": OfficeKind.PPTX,
}


def _extension(name: str) -> str:
    if "." not in name:
        return ""
    return name.rsplit(".", 1)[-1].lower()


def detect_office_kind(names: set[str], *, filename: str = "") -> OfficeKind:
    """Infer office kind from ZIP member names and/or filename extension."""
    ext = _extension(filename)
    if ext in _EXT_TO_KIND:
        kind = _EXT_TO_KIND[ext]
        required = _KIND_REQUIRED[kind]
        if all(part in names for part in required if part != "mimetype"):
            return kind

    if "word/document.xml" in names:
        return OfficeKind.DOCX
    if "xl/workbook.xml" in names:
        return OfficeKind.XLSX
    if "ppt/presentation.xml" in names:
        return OfficeKind.PPTX

    if "mimetype" in names and "content.xml" in names:
        # ODF: caller should pass mimetype content when available
        if ext == "ods":
            return OfficeKind.ODS
        return OfficeKind.ODT

    if _CONTENT_TYPES in names:
        # Fall through to content types scan by caller
        pass

    raise InvalidFileContent("Unrecognized office document structure")


def _has_macros(names: set[str]) -> bool:
    lowered = {n.lower() for n in names}
    return any(
        n.endswith("vbaproject.bin")
        or n.endswith("vbaproject.bin/")
        or "vbaproject.bin" in n
        or n.endswith(".xlsm")
        for n in lowered
    ) or any(
        "vbaProject.bin" in n or n.endswith("macros.xml") for n in names
    )


def _scan_relationships(zf: zipfile.ZipFile) -> tuple[bool, bool]:
    """Return (has_external_links, has_embedded_objects)."""
    has_external = False
    has_embedded = False
    for name in zf.namelist():
        if not name.endswith(".rels"):
            continue
        try:
            root = ET.fromstring(zf.read(name))
        except ET.ParseError:
            continue
        for rel in root.findall("r:Relationship", _RELS_NS):
            target_mode = rel.attrib.get("TargetMode", "")
            rel_type = rel.attrib.get("Type", "")
            target = rel.attrib.get("Target", "")
            if target_mode == "External" or target.startswith(("http://", "https://", "file:")):
                has_external = True
            if "oleObject" in rel_type or "package" in rel_type.lower():
                has_embedded = True
            if "hyperlink" in rel_type.lower() and target_mode == "External":
                has_external = True
    # Also flag embeddings folder
    if any("embeddings/" in n.lower() for n in zf.namelist()):
        has_embedded = True
    return has_external, has_embedded


def _count_sheets(zf: zipfile.ZipFile) -> int | None:
    try:
        root = ET.fromstring(zf.read("xl/workbook.xml"))
    except (KeyError, ET.ParseError):
        return None
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    sheets = root.findall(".//m:sheet", ns)
    if sheets:
        return len(sheets)
    # namespace-agnostic fallback
    return len([el for el in root.iter() if el.tag.endswith("sheet")])


def _count_slides(zf: zipfile.ZipFile) -> int | None:
    slides = [
        n
        for n in zf.namelist()
        if n.startswith("ppt/slides/slide") and n.endswith(".xml")
    ]
    return len(slides) if slides else None


def _core_props(zf: zipfile.ZipFile) -> tuple[str | None, str | None]:
    creator = None
    app_name = None
    for path in ("docProps/core.xml", "meta.xml"):
        if path not in zf.namelist():
            continue
        try:
            root = ET.fromstring(zf.read(path))
        except ET.ParseError:
            continue
        for el in root.iter():
            tag = el.tag.rsplit("}", 1)[-1].lower()
            if tag == "creator" and el.text:
                creator = el.text.strip()
            if tag in {"application", "generator"} and el.text:
                app_name = el.text.strip()
    if "docProps/app.xml" in zf.namelist():
        try:
            root = ET.fromstring(zf.read("docProps/app.xml"))
            for el in root.iter():
                if el.tag.rsplit("}", 1)[-1] == "Application" and el.text:
                    app_name = el.text.strip()
        except ET.ParseError:
            pass
    return creator, app_name


def _kind_from_content_types(zf: zipfile.ZipFile) -> OfficeKind | None:
    if _CONTENT_TYPES not in zf.namelist():
        return None
    try:
        data = zf.read(_CONTENT_TYPES).decode("utf-8", errors="ignore").lower()
    except KeyError:
        return None
    for hint, kind in _CONTENT_TYPE_HINTS.items():
        if hint in data:
            return kind
    return None


def _kind_from_odf_mimetype(zf: zipfile.ZipFile) -> OfficeKind | None:
    if "mimetype" not in zf.namelist():
        return None
    mime = zf.read("mimetype").decode("utf-8", errors="ignore").strip()
    if "opendocument.text" in mime:
        return OfficeKind.ODT
    if "opendocument.spreadsheet" in mime:
        return OfficeKind.ODS
    return None


def inspect_office(data: bytes, *, filename: str = "") -> OfficeMetadata:
    """Parse OOXML/ODF bytes and return metadata."""
    if data.startswith(_OLE_MAGIC):
        raise InvalidFileContent(
            "Legacy OLE Office documents are not supported; use OOXML (.docx/.xlsx/.pptx)"
        )
    if not data.startswith(_ZIP_MAGIC):
        raise InvalidFileContent("File is not a ZIP-based office document")

    try:
        zf = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile as exc:
        raise InvalidFileContent(f"Invalid office ZIP: {exc}") from exc

    with zf:
        # Zip bomb heuristic: extreme compression ratio
        total_uncompressed = sum(info.file_size for info in zf.infolist())
        total_compressed = sum(info.compress_size for info in zf.infolist()) or 1
        if total_uncompressed > 100 * 1024 * 1024 and total_uncompressed / total_compressed > 100:
            raise InvalidFileContent("Office archive looks like a zip bomb")

        names = set(zf.namelist())
        kind = _kind_from_odf_mimetype(zf) or _kind_from_content_types(zf)
        if kind is None:
            try:
                kind = detect_office_kind(names, filename=filename)
            except InvalidFileContent:
                raise InvalidFileContent("Unrecognized office document structure") from None

        required = _KIND_REQUIRED[kind]
        missing = [p for p in required if p not in names]
        if missing:
            raise InvalidFileContent(
                f"Office document missing required parts: {', '.join(missing)}"
            )

        has_external, has_embedded = _scan_relationships(zf)
        creator, app_name = _core_props(zf)
        sheet_count = _count_sheets(zf) if kind in {OfficeKind.XLSX, OfficeKind.ODS} else None
        slide_count = _count_slides(zf) if kind == OfficeKind.PPTX else None

        return OfficeMetadata(
            kind=kind,
            has_macros=_has_macros(names),
            has_external_links=has_external,
            has_embedded_objects=has_embedded,
            part_count=len(names),
            sheet_count=sheet_count,
            slide_count=slide_count,
            creator=creator,
            app_name=app_name,
        )


def read_file_bytes(file: object) -> bytes:
    position = file.tell() if hasattr(file, "tell") else None  # type: ignore[union-attr]
    try:
        if hasattr(file, "seek"):
            file.seek(0)  # type: ignore[union-attr]
        data = file.read()  # type: ignore[union-attr]
    finally:
        if hasattr(file, "seek"):
            file.seek(position if position is not None else 0)  # type: ignore[union-attr]
    if not data:
        raise InvalidFileContent("Uploaded file is empty")
    return data
