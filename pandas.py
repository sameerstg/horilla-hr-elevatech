"""
Lightweight pandas fallback for serverless deployments.

The full pandas/numpy stack exceeds the Vercel Python runtime's temporary
storage during cold-start dependency installation. Horilla imports pandas in
several view modules, but the core attendance pages do not need it at import
time. This shim lets the app boot; routes that genuinely need pandas will raise
a clear error.
"""


class _MissingPandasError(ImportError):
    pass


def _missing(*args, **kwargs):
    raise _MissingPandasError(
        "pandas is not installed in this deployment. Use the full local/Docker "
        "environment for Excel import/export features that require pandas."
    )


class _Errors:
    ParserError = ValueError


DataFrame = _missing
ExcelWriter = _missing
IndexSlice = object()
errors = _Errors()
read_csv = _missing
read_excel = _missing
to_datetime = _missing


def isna(value):
    return value is None or value != value


def isnull(value):
    return isna(value)
