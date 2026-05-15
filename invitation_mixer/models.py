from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path


@dataclass(frozen=True)
class WorkbookPreview:
    sheet_names: list[str]
    selected_sheet: str
    headers: list[str]
    rows: list[dict[str, str]]


@dataclass(frozen=True)
class GuestRecord:
    guest_name: str
    filename_stem: str
    source_row: int
    output_stem: str = ""


@dataclass(frozen=True)
class RenderSettings:
    font_path: str | None
    font_size: int
    text_color: str
    x: int
    y: int
    alignment: str


@dataclass(frozen=True)
class GenerationOptions:
    template_path: Path
    output_dir: Path
    render_settings: RenderSettings
    export_png: bool
    export_pdf: bool
    conflict_policy: str


@dataclass(frozen=True)
class GeneratedInvitation:
    guest_name: str
    output_stem: str
    created_files: list[Path] = field(default_factory=list)
    skipped_files: list[Path] = field(default_factory=list)
