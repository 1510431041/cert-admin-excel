from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date


@dataclass
class Certificate:
    category: str
    name: str
    number: str
    expires_on: date | None
    issuer: str
    note: str = ""


@dataclass
class Person:
    sequence: str
    name: str
    id_number: str
    position: str
    department: str
    employment_type: str
    certificates: dict[str, list[Certificate]] = field(default_factory=dict)

    @property
    def key(self) -> str:
        if self.id_number:
            return f"id:{self.id_number}"
        return f"name:{self.sequence}:{self.name}"
