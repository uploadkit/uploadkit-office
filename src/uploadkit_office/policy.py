"""Office-oriented UploadPolicy helpers."""

from __future__ import annotations

from collections.abc import Sequence

from uploadkit import UploadPolicy
from uploadkit.async_pipeline import AsyncStreamingValidator
from uploadkit.pipeline import Validator

from uploadkit_office.async_validators import default_async_office_validators
from uploadkit_office.metadata import OfficeKind
from uploadkit_office.validators import default_office_validators

_DEFAULT_MAX_SIZE = 25 * 1024 * 1024

_KIND_EXTENSIONS: dict[OfficeKind, str] = {
    OfficeKind.DOCX: "docx",
    OfficeKind.XLSX: "xlsx",
    OfficeKind.PPTX: "pptx",
    OfficeKind.ODT: "odt",
    OfficeKind.ODS: "ods",
}

_KIND_MIME: dict[OfficeKind, str] = {
    OfficeKind.DOCX: (
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    ),
    OfficeKind.XLSX: (
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    ),
    OfficeKind.PPTX: (
        "application/vnd.openxmlformats-officedocument.presentationml.presentation"
    ),
    OfficeKind.ODT: "application/vnd.oasis.opendocument.text",
    OfficeKind.ODS: "application/vnd.oasis.opendocument.spreadsheet",
}

_ALL_KINDS = frozenset(OfficeKind)


def OfficePolicy(
    *,
    kinds: frozenset[OfficeKind] | None = None,
    max_size: int | None = _DEFAULT_MAX_SIZE,
    allow_macros: bool = False,
    allow_external_links: bool = False,
    allow_embedded_objects: bool = False,
    max_sheets: int | None = 50,
    validators: Sequence[Validator] | None = None,
    async_validators: Sequence[AsyncStreamingValidator] | None = None,
) -> UploadPolicy:
    """Safe-by-default policy for OOXML/ODF uploads (no macros/external links)."""
    allowed = kinds if kinds is not None else _ALL_KINDS
    # OOXML is ZIP; uploadkit-security often reports application/zip for
    # .docx/.pptx (only .xlsx is remapped today).
    mime_types = frozenset(_KIND_MIME[k] for k in allowed) | frozenset(
        {"application/zip"}
    )
    return UploadPolicy(
        max_size=max_size,
        allowed_extensions=frozenset(_KIND_EXTENSIONS[k] for k in allowed),
        allowed_mime_types=mime_types,
        validators=tuple(
            validators
            if validators is not None
            else default_office_validators(
                allowed_kinds=allowed,
                allow_macros=allow_macros,
                allow_external_links=allow_external_links,
                allow_embedded_objects=allow_embedded_objects,
                max_sheets=max_sheets,
            )
        ),
        async_validators=tuple(
            async_validators
            if async_validators is not None
            else default_async_office_validators(
                allowed_kinds=allowed,
                allow_macros=allow_macros,
                allow_external_links=allow_external_links,
                allow_embedded_objects=allow_embedded_objects,
                max_sheets=max_sheets,
            )
        ),
    )


def DocxPolicy(**kwargs: object) -> UploadPolicy:
    return OfficePolicy(kinds=frozenset({OfficeKind.DOCX}), **kwargs)  # type: ignore[arg-type]


def XlsxPolicy(**kwargs: object) -> UploadPolicy:
    return OfficePolicy(kinds=frozenset({OfficeKind.XLSX}), **kwargs)  # type: ignore[arg-type]


def PptxPolicy(**kwargs: object) -> UploadPolicy:
    return OfficePolicy(kinds=frozenset({OfficeKind.PPTX}), **kwargs)  # type: ignore[arg-type]
