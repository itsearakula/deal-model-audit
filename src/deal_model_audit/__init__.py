"""deal-model-audit: deterministic audit of Excel deal and financial models."""
from .audit import AuditResult, audit
from .findings import Finding

__version__ = "0.1.0"
__all__ = ["AuditResult", "Finding", "audit", "__version__"]
