"""Options shared by all diff engines."""

from __future__ import annotations

from dataclasses import asdict, dataclass, field


@dataclass
class DiffOptions:
    ignore_case: bool = False
    ignore_whitespace: bool = False  # collapse runs of whitespace, strip ends
    compare_formatting: bool = True  # False = values/text only
    compare_formulas: bool = True  # Excel: formula text differences count
    ignored_props: list[str] = field(default_factory=list)  # e.g. ["font.name"]

    def to_dict(self) -> dict:
        return asdict(self)

    @classmethod
    def from_dict(cls, d: dict | None) -> "DiffOptions":
        d = d or {}
        known = {k: v for k, v in d.items() if k in cls.__dataclass_fields__}
        return cls(**known)

    def norm_text(self, s: str) -> str:
        """Normalise text for *equality* tests according to the options."""
        if self.ignore_whitespace:
            s = " ".join(s.split())
        if self.ignore_case:
            s = s.casefold()
        return s

    def prop_ignored(self, prop: str) -> bool:
        return any(prop == p or prop.startswith(p + ".") for p in self.ignored_props)
