# uploadkit-office

[![CI](https://github.com/uploadkit/uploadkit-office/actions/workflows/ci.yml/badge.svg)](https://github.com/uploadkit/uploadkit-office/actions/workflows/ci.yml)
[![Coverage](https://img.shields.io/badge/coverage-90%25-brightgreen)](https://github.com/uploadkit/uploadkit-office/actions/workflows/ci.yml)
[![Python](https://img.shields.io/badge/python-3.10%20%7C%203.11%20%7C%203.12%20%7C%203.13%20%7C%203.14-blue)](pyproject.toml)

Office document validators, policies, and metadata for UploadKit.

## What problem does this solve?

OOXML/ODF structure and security checks (macros, external links, embeds) that
plug into `UploadPolicy.validators` without modifying UploadKit Core.

## When to use it

Use for DOCX, XLSX, PPTX, ODT, and ODS uploads that must stay macro-free by default.

## When not to use it

- Do not edit or convert office documents here.
- Do not put generic MIME/filename checks here (see `uploadkit-security`).

## Installation

Requires **Python 3.10+**. No extra native dependencies (stdlib `zipfile` + XML).

```bash
pip install uploadkit-office
```

## Quick Start

```python
from uploadkit import Uploader
from uploadkit_office import DocxPolicy, OfficePolicy, OfficeKind

uploader = Uploader(DocxPolicy(max_size=10 * 1024 * 1024), storage=my_storage)

# Or allow multiple kinds:
policy = OfficePolicy(kinds=frozenset({OfficeKind.DOCX, OfficeKind.XLSX}))
```

## Public API

| Symbol | Kind |
|--------|------|
| `OfficePolicy` / `DocxPolicy` / `XlsxPolicy` / `PptxPolicy` | Public |
| `OfficeKind` / `OfficeMetadata` / `inspect_office` | Public |
| `OfficeStructureValidator` / `OfficeSecurityValidator` / `OfficeSheetLimitValidator` | Public |
| `default_office_validators` / `default_async_office_validators` | Public |
| Async validator equivalents | Public |

## Coverage

The coverage badge is a **measured** total from
`coverage report --include='src/*'`, not an aspirational 100%. CI enforces
`--fail-under=80`.

Most of the remaining gap is defensive and format-variant code in `metadata.py`
(edge-case ZIP/ODF parsing, zip-bomb heuristics). Validators and policies are
fully covered. Unlike Core / framework adapters, this package does not claim
100% yet — fixtures for those branches are welcome.

## Changelog

See [CHANGELOG.md](CHANGELOG.md).

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md).
