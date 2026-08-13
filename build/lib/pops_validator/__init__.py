"""Validation opérationnelle des classeurs POPS."""

from .analyzer import analyse_pair
from .engine import run_validation
from .models import Anomaly, CountryResult, RunResult, Severity, Status
from .reporting import write_reports

__all__ = [
    "Anomaly",
    "CountryResult",
    "RunResult",
    "Severity",
    "Status",
    "analyse_pair",
    "run_validation",
    "write_reports",
]

__version__ = "0.1.0"
