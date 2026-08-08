"""Tests for async office validators."""

from __future__ import annotations

import io
import zipfile

import pytest
from uploadkit import AsyncUploader, InvalidFileContent, UploadPolicy

from uploadkit_office import (
    AsyncOfficeSecurityValidator,
    AsyncOfficeSheetLimitValidator,
    AsyncOfficeStructureValidator,
    OfficeKind,
    OfficePolicy,
    default_async_office_validators,
)


def _ooxml_zip(parts: dict[str, bytes]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        for name, data in parts.items():
            zf.writestr(name, data)
    return buf.getvalue()


def _minimal_docx(
    *,
    with_macro: bool = False,
    external: bool = False,
    embedded: bool = False,
) -> bytes:
    parts = {
        "[Content_Types].xml": (
            b'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            b'<Override PartName="/word/document.xml" '
            b'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            b"</Types>"
        ),
        "word/document.xml": b'<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>',
    }
    if with_macro:
        parts["word/vbaProject.bin"] = b"MZ"
    if external:
        parts["word/_rels/document.xml.rels"] = (
            b'<?xml version="1.0"?><Relationships '
            b'xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
            b'Target="https://evil.example" TargetMode="External"/>'
            b"</Relationships>"
        )
    if embedded:
        parts["word/embeddings/oleObject1.bin"] = b"OLE"
    return _ooxml_zip(parts)


def _minimal_xlsx(*, sheets: int = 1) -> bytes:
    sheet_xml = "".join(
        f'<sheet name="S{i}" sheetId="{i}" r:id="rId{i}"/>' for i in range(1, sheets + 1)
    )
    return _ooxml_zip(
        {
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
    )


class MemoryAsyncSource:
    def __init__(self, content: bytes, *, name: str = "a.docx") -> None:
        self._content = content
        self._offset = 0
        self.name = name
        self.size = len(content)
        self.content_type = (
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )

    async def read(self, size: int = -1) -> bytes:
        if size < 0:
            size = len(self._content) - self._offset
        data = self._content[self._offset : self._offset + size]
        self._offset += len(data)
        return data


class FakeAsyncWriter:
    def __init__(self, storage: FakeAsyncStorage) -> None:
        self._storage = storage
        self._chunks: list[bytes] = []

    async def write(self, chunk: bytes) -> None:
        self._chunks.append(chunk)

    async def abort(self) -> None:
        return

    async def complete(self) -> str | None:
        self._storage.puts.append(b"".join(self._chunks))
        return "async-etag"


class FakeAsyncStorage:
    def __init__(self) -> None:
        self.puts: list[bytes] = []

    async def open_write(
        self, *, bucket: str, object_name: str, content_type: str
    ) -> FakeAsyncWriter:
        return FakeAsyncWriter(self)


@pytest.mark.asyncio
async def test_async_structure_ok() -> None:
    uploader = AsyncUploader(
        UploadPolicy(async_validators=(AsyncOfficeStructureValidator(),)),
        FakeAsyncStorage(),
    )
    result = await uploader.upload(
        MemoryAsyncSource(_minimal_docx()), bucket="b", object_name="a.docx"
    )
    assert result.etag == "async-etag"


@pytest.mark.asyncio
async def test_async_rejects_macros() -> None:
    uploader = AsyncUploader(
        UploadPolicy(async_validators=(AsyncOfficeSecurityValidator(),)),
        FakeAsyncStorage(),
    )
    with pytest.raises(InvalidFileContent, match="macros"):
        await uploader.upload(
            MemoryAsyncSource(_minimal_docx(with_macro=True)),
            bucket="b",
            object_name="a.docx",
        )


@pytest.mark.asyncio
async def test_office_policy_async() -> None:
    uploader = AsyncUploader(OfficePolicy(), FakeAsyncStorage())
    result = await uploader.upload(
        MemoryAsyncSource(_minimal_docx()), bucket="b", object_name="a.docx"
    )
    assert result.etag == "async-etag"


def test_default_async_exclude() -> None:
    stack = default_async_office_validators(exclude=AsyncOfficeSecurityValidator)
    assert len(stack) == 2


def test_default_async_include() -> None:
    stack = default_async_office_validators(include=AsyncOfficeStructureValidator)
    assert len(stack) == 1
    assert isinstance(stack[0], AsyncOfficeStructureValidator)


@pytest.mark.asyncio
async def test_async_rejects_disallowed_kind() -> None:
    uploader = AsyncUploader(
        UploadPolicy(
            async_validators=(
                AsyncOfficeStructureValidator(
                    allowed_kinds=frozenset({OfficeKind.XLSX})
                ),
            )
        ),
        FakeAsyncStorage(),
    )
    with pytest.raises(InvalidFileContent, match="not allowed"):
        await uploader.upload(
            MemoryAsyncSource(_minimal_docx()),
            bucket="b",
            object_name="a.docx",
        )


@pytest.mark.asyncio
async def test_async_rejects_external_and_embedded() -> None:
    storage = FakeAsyncStorage()
    with pytest.raises(InvalidFileContent, match="external"):
        await AsyncUploader(
            UploadPolicy(async_validators=(AsyncOfficeSecurityValidator(),)),
            storage,
        ).upload(
            MemoryAsyncSource(_minimal_docx(external=True)),
            bucket="b",
            object_name="a.docx",
        )

    with pytest.raises(InvalidFileContent, match="embedded"):
        await AsyncUploader(
            UploadPolicy(async_validators=(AsyncOfficeSecurityValidator(),)),
            storage,
        ).upload(
            MemoryAsyncSource(_minimal_docx(embedded=True)),
            bucket="b",
            object_name="a.docx",
        )


@pytest.mark.asyncio
async def test_async_sheet_limit() -> None:
    uploader = AsyncUploader(
        UploadPolicy(async_validators=(AsyncOfficeSheetLimitValidator(max_sheets=1),)),
        FakeAsyncStorage(),
    )
    with pytest.raises(InvalidFileContent, match="sheets"):
        await uploader.upload(
            MemoryAsyncSource(_minimal_xlsx(sheets=3), name="a.xlsx"),
            bucket="b",
            object_name="a.xlsx",
        )


@pytest.mark.asyncio
async def test_async_empty_upload_rejected() -> None:
    uploader = AsyncUploader(
        UploadPolicy(async_validators=(AsyncOfficeStructureValidator(),)),
        FakeAsyncStorage(),
    )
    with pytest.raises(InvalidFileContent, match="empty"):
        await uploader.upload(
            MemoryAsyncSource(b""),
            bucket="b",
            object_name="a.docx",
        )
