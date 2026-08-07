"""Tests for office validators."""

from __future__ import annotations

import io
import zipfile

import pytest
from uploadkit import InvalidFileContent, Uploader, UploadPolicy
from uploadkit_testing import FakeStorageProvider, make_upload_file

from uploadkit_office import (
    UPLOADER_OFFICE_ATTR,
    OfficeKind,
    OfficePolicy,
    OfficeSecurityValidator,
    OfficeStructureValidator,
    XlsxPolicy,
    default_office_validators,
    inspect_office,
)


def _ooxml_zip(parts: dict[str, bytes]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        for name, data in parts.items():
            zf.writestr(name, data)
    return buf.getvalue()


def _minimal_docx(*, with_macro: bool = False, external: bool = False) -> bytes:
    parts = {
        "[Content_Types].xml": (
            b'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            b'<Default Extension="xml" ContentType="application/xml"/>'
            b'<Override PartName="/word/document.xml" '
            b'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            b"</Types>"
        ),
        "word/document.xml": b'<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>',
        "docProps/core.xml": (
            b'<?xml version="1.0"?><cp:coreProperties '
            b'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            b'xmlns:dc="http://purl.org/dc/elements/1.1/">'
            b"<dc:creator>Test</dc:creator></cp:coreProperties>"
        ),
    }
    if with_macro:
        parts["word/vbaProject.bin"] = b"MZ-fake-macro"
    if external:
        parts["word/_rels/document.xml.rels"] = (
            b'<?xml version="1.0"?><Relationships '
            b'xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
            b'Target="https://evil.example" TargetMode="External"/>'
            b"</Relationships>"
        )
    return _ooxml_zip(parts)


def _minimal_xlsx(*, sheets: int = 1) -> bytes:
    sheet_xml = "".join(
        f'<sheet name="S{i}" sheetId="{i}" r:id="rId{i}"/>' for i in range(1, sheets + 1)
    )
    parts = {
        "[Content_Types].xml": (
            b'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            b'<Override PartName="/xl/workbook.xml" '
            b'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            b"</Types>"
        ),
        "xl/workbook.xml": (
            '<?xml version="1.0"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f"<sheets>{sheet_xml}</sheets></workbook>"
        ).encode(),
    }
    return _ooxml_zip(parts)


def test_inspect_docx() -> None:
    meta = inspect_office(_minimal_docx(), filename="a.docx")
    assert meta.kind == OfficeKind.DOCX
    assert meta.has_macros is False
    assert meta.creator == "Test"


def test_inspect_rejects_non_zip() -> None:
    with pytest.raises(InvalidFileContent, match="ZIP"):
        inspect_office(b"not-office")


def test_structure_attaches_metadata() -> None:
    file = make_upload_file(_minimal_docx(), name="a.docx")
    OfficeStructureValidator().validate(file, UploadPolicy())
    assert getattr(file, UPLOADER_OFFICE_ATTR).kind == OfficeKind.DOCX


def test_security_rejects_macros() -> None:
    file = make_upload_file(_minimal_docx(with_macro=True), name="a.docx")
    with pytest.raises(InvalidFileContent, match="macros"):
        OfficeSecurityValidator().validate(file, UploadPolicy())


def test_security_rejects_external_links() -> None:
    file = make_upload_file(_minimal_docx(external=True), name="a.docx")
    with pytest.raises(InvalidFileContent, match="external"):
        OfficeSecurityValidator().validate(file, UploadPolicy())


def test_xlsx_sheet_limit() -> None:
    storage = FakeStorageProvider()
    uploader = Uploader(XlsxPolicy(max_sheets=1), storage)
    with pytest.raises(InvalidFileContent, match="sheets"):
        uploader.upload(
            make_upload_file(_minimal_xlsx(sheets=3), name="a.xlsx"),
            bucket="b",
            object_name="a.xlsx",
        )


def test_office_policy_upload_ok() -> None:
    storage = FakeStorageProvider()
    uploader = Uploader(OfficePolicy(kinds=frozenset({OfficeKind.DOCX})), storage)
    result = uploader.upload(
        make_upload_file(_minimal_docx(), name="a.docx"),
        bucket="b",
        object_name="a.docx",
    )
    assert result.etag == "fake-etag"


def test_default_exclude() -> None:
    stack = default_office_validators(exclude=OfficeSecurityValidator)
    assert all(not isinstance(v, OfficeSecurityValidator) for v in stack)
