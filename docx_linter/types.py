from __future__ import annotations

from dataclasses import dataclass
from typing import Literal, Optional

Severity = Literal["error", "warn"]


@dataclass(frozen=True)
class Violation:
    rule_id: str
    severity: Severity
    message: str
    location: str
    snippet: Optional[str] = None

