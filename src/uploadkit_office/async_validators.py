"""Async streaming office validators for UploadKit."""

from __future__ import annotations

from collections.abc import Sequence
from typing import Final

from uploadkit import InvalidFileContent, UploadContext, UploadPolicy
from uploadkit.async_pipeline import AsyncStreamingValidator

from uploadkit_office.metadata import OfficeKind, OfficeMetadata, inspect_office
from uploadkit_office.validators import (
    OfficeSecurityValidator,
    OfficeSheetLimitValidator,
    OfficeStructureValidator,
)

_CONTEXT_KEY = "office_metadata"


class _AsyncOfficeBufferMixin:
    def __init__(self) -> None:
        self._context: UploadContext | None = None
        self._name: str | None = None
        self._buffer = bytearray()

    async def begin(
        self,
        *,
        name: str | None,
        size: int | None,
        content_type: str | None,
        policy: UploadPolicy,
        context: UploadContext,
    ) -> None:
        self._context = context
        self._name = name
        self._buffer.clear()

    async def feed(self, chunk: bytes) -> None:
        if chunk:
            self._buffer.extend(chunk)

    def _resolve_meta(self) -> OfficeMetadata:
        if self._context is not None:
            existing = self._context.extras.get(_CONTEXT_KEY)
            if isinstance(existing, OfficeMetadata):
                return existing
        if not self._buffer:
            raise InvalidFileContent("Uploaded file is empty")
        meta = inspect_office(bytes(self._buffer), filename=self._name or "")
        if self._context is not None:
            self._context.extras[_CONTEXT_KEY] = meta
        return meta


class AsyncOfficeStructureValidator(_AsyncOfficeBufferMixin):
    def __init__(self, *, allowed_kinds: frozenset[OfficeKind] | None = None) -> None:
        super().__init__()
        self.allowed_kinds = allowed_kinds

    async def finalize(self) -> None:
        meta = self._resolve_meta()
        if self.allowed_kinds is not None and meta.kind not in self.allowed_kinds:
            raise InvalidFileContent(
                f"Office kind '{meta.kind.value}' is not allowed"
            )


class AsyncOfficeSecurityValidator(_AsyncOfficeBufferMixin):
    def __init__(
        self,
        *,
        allow_macros: bool = False,
        allow_external_links: bool = False,
        allow_embedded_objects: bool = False,
    ) -> None:
        super().__init__()
        self.allow_macros = allow_macros
        self.allow_external_links = allow_external_links
        self.allow_embedded_objects = allow_embedded_objects

    async def finalize(self) -> None:
        meta = self._resolve_meta()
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


class AsyncOfficeSheetLimitValidator(_AsyncOfficeBufferMixin):
    def __init__(self, *, max_sheets: int | None = 50) -> None:
        super().__init__()
        self.max_sheets = max_sheets

    async def finalize(self) -> None:
        meta = self._resolve_meta()
        if (
            self.max_sheets is not None
            and meta.sheet_count is not None
            and meta.sheet_count > self.max_sheets
        ):
            raise InvalidFileContent(
                f"Spreadsheet has {meta.sheet_count} sheets; "
                f"maximum allowed is {self.max_sheets}"
            )


_DEFAULT_ASYNC_TYPES: Final[tuple[type, ...]] = (
    AsyncOfficeStructureValidator,
    AsyncOfficeSecurityValidator,
    AsyncOfficeSheetLimitValidator,
)


def _as_type_set(
    value: type | tuple[type, ...] | list[type] | frozenset[type] | set[type],
) -> frozenset[type]:
    if isinstance(value, (tuple, list, set, frozenset)):
        return frozenset(value)
    return frozenset((value,))


def default_async_office_validators(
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
    extra: Sequence[AsyncStreamingValidator] = (),
) -> tuple[AsyncStreamingValidator, ...]:
    excluded = _as_type_set(exclude)
    if include is None:
        selected = frozenset(_DEFAULT_ASYNC_TYPES) - excluded
    else:
        selected = _as_type_set(include) - excluded

    stock: list[AsyncStreamingValidator] = []
    if AsyncOfficeStructureValidator in selected:
        stock.append(AsyncOfficeStructureValidator(allowed_kinds=allowed_kinds))
    if AsyncOfficeSecurityValidator in selected:
        stock.append(
            AsyncOfficeSecurityValidator(
                allow_macros=allow_macros,
                allow_external_links=allow_external_links,
                allow_embedded_objects=allow_embedded_objects,
            )
        )
    if AsyncOfficeSheetLimitValidator in selected:
        stock.append(AsyncOfficeSheetLimitValidator(max_sheets=max_sheets))
    return (*stock, *extra)


__all_sync_types__ = (
    OfficeStructureValidator,
    OfficeSecurityValidator,
    OfficeSheetLimitValidator,
)
