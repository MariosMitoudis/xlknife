"""Templates for PDF to Excel: named boxes drawn once on a page, read from every PDF.

A box is ``(x0, top, x1, bottom)`` in PDF points from the top-left corner of the
page, the units pdfplumber uses, so it does not depend on zoom or screen size.
See ``docs/design/pdf-template.md``.
"""

from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path

from xlknife.core.io import XlknifeError

FORMAT_VERSION = 1

Box = tuple[float, float, float, float]  # x0, top, x1, bottom


@dataclass(frozen=True)
class Field:
    name: str  # the column it fills
    page: int  # 1-based
    box: Box


@dataclass(frozen=True)
class Template:
    fields: tuple[Field, ...]

    def check(self, reserved: tuple[str, ...] = ()) -> None:
        """Raise ``XlknifeError`` unless every field has a usable, unique column name."""
        if not self.fields:
            raise XlknifeError("The template has no fields. Draw at least one box.")
        seen: set[str] = set()
        for field in self.fields:
            name = field.name.strip()
            if not name:
                raise XlknifeError("Every field needs a name: it becomes the column header.")
            if name in reserved:
                raise XlknifeError(f'"{name}" is a column xlknife adds itself. Pick another name.')
            if name in seen:
                raise XlknifeError(f'Two fields are called "{name}". Column names must differ.')
            seen.add(name)

    def save(self, path: Path) -> None:
        data = {
            "xlknife_template": FORMAT_VERSION,
            "fields": [
                {"name": f.name, "page": f.page, "box": [round(v, 2) for v in f.box]}
                for f in self.fields
            ],
        }
        Path(path).write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")

    @classmethod
    def load(cls, path: Path) -> Template:
        try:
            data = json.loads(Path(path).read_text(encoding="utf-8"))
            if data.get("xlknife_template") != FORMAT_VERSION:
                raise ValueError("not an xlknife template")
            fields = tuple(
                Field(str(f["name"]), int(f["page"]), _box(f["box"])) for f in data["fields"]
            )
        except (OSError, ValueError, KeyError, TypeError, AttributeError) as exc:
            raise XlknifeError(f"Could not read the template {Path(path).name}: {exc}") from exc
        return cls(fields)


def _box(values: list[float]) -> Box:
    x0, top, x1, bottom = (float(v) for v in values)
    return (min(x0, x1), min(top, bottom), max(x0, x1), max(top, bottom))
