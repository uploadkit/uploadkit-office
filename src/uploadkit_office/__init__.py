"""Office document validators, policies, and metadata for UploadKit."""

from uploadkit_office.async_validators import (
    AsyncOfficeSecurityValidator,
    AsyncOfficeSheetLimitValidator,
    AsyncOfficeStructureValidator,
    default_async_office_validators,
)
from uploadkit_office.metadata import (
    UPLOADER_OFFICE_ATTR,
    OfficeKind,
    OfficeMetadata,
    inspect_office,
)
from uploadkit_office.policy import DocxPolicy, OfficePolicy, PptxPolicy, XlsxPolicy
from uploadkit_office.validators import (
    OfficeSecurityValidator,
    OfficeSheetLimitValidator,
    OfficeStructureValidator,
    default_office_validators,
)

__all__ = [
    "OfficeKind",
    "OfficeMetadata",
    "UPLOADER_OFFICE_ATTR",
    "inspect_office",
    "OfficeStructureValidator",
    "OfficeSecurityValidator",
    "OfficeSheetLimitValidator",
    "default_office_validators",
    "AsyncOfficeStructureValidator",
    "AsyncOfficeSecurityValidator",
    "AsyncOfficeSheetLimitValidator",
    "default_async_office_validators",
    "OfficePolicy",
    "DocxPolicy",
    "XlsxPolicy",
    "PptxPolicy",
]

__version__ = "0.1.0"
