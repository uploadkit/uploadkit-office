"""Sync office document validators for UploadKit."""

from __future__ import annotations

from collections.abc import Sequence
from typing import Final

from uploadkit import InvalidFileContent, UploadableFile, UploadPolicy, Validator

from uploadkit_office.metadata import (
    UPLOADER_OFFICE_ATTR,
    OfficeKind,
    OfficeMetadata,
    inspect_office,
    read_file_bytes,
)


class OfficeStructureValidator:
    """Confirm the file is a parseable OOXML/ODF document and attach metadata."""

    def __init__(self, *, allowed_kinds: frozenset[OfficeKind] | None = None) -> None:
        self.allowed_kinds = allowed_kinds

    def validate(self, file: UploadableFile, policy: UploadPolicy) -> None:
        data = read_file_bytes(file)
        meta = inspect_office(data, filename=file.name or "")
        if self.allowed_kinds is not None and meta.kind not in self.allowed_kinds:
            raise InvalidFileContent(
                f"Office kind '{meta.kind.value}' is not allowed"
            )
        setattr(file, UPLOADER_OFFICE_ATTR, meta)


class OfficeSecurityValidator:
    """Reject macros, external links, and embedded objects when disallowed."""

    def __init__(
        self,
        *,
        allow_macros: bool = False,
        allow_external_links: bool = False,
        allow_embedded_objects: bool = False,
    ) -> None:
        self.allow_macros = allow_macros
        self.allow_external_links = allow_external_links
        self.allow_embedded_objects = allow_embedded_objects

    def validate(self, file: UploadableFile, policy: UploadPolicy) -> None:
        meta = self._meta(file)
        if meta.has_macros and not self.allow_macros:
            raise InvalidFileContent("Office documents with macros are not allowed")
        if meta.has_external_links and not self.allow_external_links:
            raise InvalidFileContent(
                "Office documents with external links are not allowed"
            )
        if meta.has_embedded_objects and not self.allow_embedded_objects:
            raise InvalidFileContent(
                "Office documents with embedded objects are not allowed"
            )

    def _meta(self, file: UploadableFile) -> OfficeMetadata:
        existing = getattr(file, UPLOADER_OFFICE_ATTR, None)
        if isinstance(existing, OfficeMetadata):
            return existing
        data = read_file_bytes(file)
        meta = inspect_office(data, filename=file.name or "")
        setattr(file, UPLOADER_OFFICE_ATTR, meta)
        return meta


class OfficeSheetLimitValidator:
    """Reject spreadsheets exceeding ``max_sheets``."""

    def __init__(self, *, max_sheets: int | None = 50) -> None:
        self.max_sheets = max_sheets

    def validate(self, file: UploadableFile, policy: UploadPolicy) -> None:
        meta = self._meta(file)
        if (
            self.max_sheets is not None
            and meta.sheet_count is not None
            and meta.sheet_count > self.max_sheets
        ):
            raise InvalidFileContent(
                f"Spreadsheet has {meta.sheet_count} sheets; "
                f"maximum allowed is {self.max_sheets}"
            )

    def _meta(self, file: UploadableFile) -> OfficeMetadata:
        existing = getattr(file, UPLOADER_OFFICE_ATTR, None)
        if isinstance(existing, OfficeMetadata):
            return existing
        data = read_file_bytes(file)
        meta = inspect_office(data, filename=file.name or "")
        setattr(file, UPLOADER_OFFICE_ATTR, meta)
        return meta


_DEFAULT_VALIDATOR_TYPES: Final[tuple[type, ...]] = (
    OfficeStructureValidator,
    OfficeSecurityValidator,
    OfficeSheetLimitValidator,
)


def _as_type_set(
    value: type | tuple[type, ...] | list[type] | frozenset[type] | set[type],
) -> frozenset[type]:
    if isinstance(value, (tuple, list, set, frozenset)):
        return frozenset(value)
    return frozenset((value,))


def default_office_validators(
    *,
    allowed_kinds: frozenset[OfficeKind] | None = None,
    allow_macros: bool = False,
    allow_external_links: bool = False,
    allow_embedded_objects: bool = False,
    max_sheets: int | None = 50,
    include: type
    | tuple[type, ...]
    | list[type]
    | frozenset[type]
    | set[type]
    | None = None,
    exclude: type | tuple[type, ...] | list[type] | frozenset[type] | set[type] = (),
    extra: Sequence[Validator] = (),
) -> tuple[Validator, ...]:
    """Build the stock office validator stack."""
    excluded = _as_type_set(exclude)
    if include is None:
        selected = frozenset(_DEFAULT_VALIDATOR_TYPES) - excluded
    else:
        selected = _as_type_set(include) - excluded

    stock: list[Validator] = []
    if OfficeStructureValidator in selected:
        stock.append(OfficeStructureValidator(allowed_kinds=allowed_kinds))
    if OfficeSecurityValidator in selected:
        stock.append(
            OfficeSecurityValidator(
                allow_macros=allow_macros,
                allow_external_links=allow_external_links,
                allow_embedded_objects=allow_embedded_objects,
            )
        )
    if OfficeSheetLimitValidator in selected:
        stock.append(OfficeSheetLimitValidator(max_sheets=max_sheets))
    return (*stock, *extra)
