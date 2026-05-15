from __future__ import annotations

import re
from dataclasses import replace
from pathlib import Path
from typing import Callable

from PIL import Image, ImageDraw, ImageFont
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

from invitation_mixer.models import GeneratedInvitation, GenerationOptions, GuestRecord, RenderSettings

INVALID_FILENAME_CHARACTERS = re.compile(r'[<>:"/\\|?*\x00-\x1F]')
PDF_FONT_CACHE: dict[str, str] = {}


def get_default_font_path() -> str | None:
    candidates = [
        Path(r"C:\Windows\Fonts\arial.ttf"),
        Path(r"C:\Windows\Fonts\calibri.ttf"),
        Path(r"C:\Windows\Fonts\segoeui.ttf"),
    ]

    for candidate in candidates:
        if candidate.exists():
            return str(candidate)

    return None


def sanitize_filename(value: str) -> str:
    cleaned = INVALID_FILENAME_CHARACTERS.sub("", value).strip()
    cleaned = re.sub(r"\s+", " ", cleaned)
    cleaned = cleaned.rstrip(".")

    if not cleaned:
        cleaned = "invitation"

    return cleaned[:120]


def prepare_guest_records(records: list[GuestRecord]) -> list[GuestRecord]:
    seen_stems: dict[str, int] = {}
    prepared: list[GuestRecord] = []

    for record in records:
        base_stem = sanitize_filename(record.filename_stem or record.guest_name)
        base_key = base_stem.casefold()
        duplicate_count = seen_stems.get(base_key, 0)
        candidate = base_stem if duplicate_count == 0 else f"{base_stem} ({duplicate_count + 1})"
        seen_stems[base_key] = duplicate_count + 1
        prepared.append(replace(record, output_stem=candidate))

    return prepared


def parse_hex_color(value: str) -> tuple[int, int, int]:
    cleaned = value.strip().lstrip("#")
    if len(cleaned) != 6 or any(character not in "0123456789abcdefABCDEF" for character in cleaned):
        raise ValueError("Text color must be a 6-digit hex color, for example #1F1F1F.")

    return tuple(int(cleaned[index : index + 2], 16) for index in range(0, 6, 2))


def load_pillow_font(render_settings: RenderSettings) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    if render_settings.font_path:
        return ImageFont.truetype(render_settings.font_path, render_settings.font_size)

    return ImageFont.load_default()


def register_pdf_font(font_path: str | None) -> str:
    if not font_path:
        return "Helvetica"

    resolved_path = str(Path(font_path).resolve())
    cached_font = PDF_FONT_CACHE.get(resolved_path)
    if cached_font:
        return cached_font

    font_name = f"InvitationMixerFont{len(PDF_FONT_CACHE) + 1}"
    pdfmetrics.registerFont(TTFont(font_name, resolved_path))
    PDF_FONT_CACHE[resolved_path] = font_name
    return font_name


def _resolve_aligned_x(alignment: str, anchor_x: int, text_width: int) -> float:
    normalized_alignment = alignment.lower()
    if normalized_alignment == "center":
        return anchor_x - (text_width / 2)
    if normalized_alignment == "right":
        return anchor_x - text_width
    return anchor_x


def _fit_output_path(target_path: Path, conflict_policy: str) -> tuple[Path | None, bool]:
    if not target_path.exists():
        return target_path, False

    if conflict_policy == "overwrite":
        return target_path, False

    if conflict_policy == "skip":
        return None, True

    stem = target_path.stem
    suffix = target_path.suffix
    index = 2

    while True:
        candidate = target_path.with_name(f"{stem} ({index}){suffix}")
        if not candidate.exists():
            return candidate, False
        index += 1


def render_invitation_image(
    template_path: Path,
    guest_name: str,
    render_settings: RenderSettings,
) -> Image.Image:
    color = parse_hex_color(render_settings.text_color)
    font = load_pillow_font(render_settings)

    with Image.open(template_path) as template:
        canvas_image = template.convert("RGBA")
        draw = ImageDraw.Draw(canvas_image)
        text_box = draw.textbbox((0, 0), guest_name, font=font)
        text_width = text_box[2] - text_box[0]
        text_height = text_box[3] - text_box[1]
        x = _resolve_aligned_x(render_settings.alignment, render_settings.x, text_width)
        y = render_settings.y - (text_height / 2)
        draw.text((x, y), guest_name, fill=color, font=font)
        return canvas_image


def render_png_invitation(
    template_path: Path,
    output_path: Path,
    guest_name: str,
    render_settings: RenderSettings,
) -> None:
    canvas_image = render_invitation_image(template_path, guest_name, render_settings)
    try:
        canvas_image.save(output_path, format="PNG")
    finally:
        canvas_image.close()


def render_pdf_invitation(
    template_path: Path,
    output_path: Path,
    guest_name: str,
    render_settings: RenderSettings,
) -> None:
    color = parse_hex_color(render_settings.text_color)
    font_name = register_pdf_font(render_settings.font_path)

    with Image.open(template_path) as template:
        image_width, image_height = template.size
        pdf_canvas = canvas.Canvas(str(output_path), pagesize=(image_width, image_height))
        pdf_canvas.drawImage(ImageReader(template), 0, 0, width=image_width, height=image_height)
        pdf_canvas.setFont(font_name, render_settings.font_size)
        pdf_canvas.setFillColorRGB(*(component / 255 for component in color))

        pdf_y = image_height - render_settings.y - (render_settings.font_size * 0.35)
        alignment = render_settings.alignment.lower()
        if alignment == "center":
            pdf_canvas.drawCentredString(render_settings.x, pdf_y, guest_name)
        elif alignment == "right":
            pdf_canvas.drawRightString(render_settings.x, pdf_y, guest_name)
        else:
            pdf_canvas.drawString(render_settings.x, pdf_y, guest_name)

        pdf_canvas.showPage()
        pdf_canvas.save()


def generate_invitations(
    guest_records: list[GuestRecord],
    options: GenerationOptions,
    progress_callback: Callable[[int, int, GeneratedInvitation], None] | None = None,
) -> list[GeneratedInvitation]:
    if not guest_records:
        raise ValueError("There are no guests to generate invitations for.")
    if not options.export_png and not options.export_pdf:
        raise ValueError("Select at least one export format.")

    prepared_records = prepare_guest_records(guest_records)
    options.output_dir.mkdir(parents=True, exist_ok=True)

    generated: list[GeneratedInvitation] = []

    for index, record in enumerate(prepared_records, start=1):
        created_files: list[Path] = []
        skipped_files: list[Path] = []

        if options.export_png:
            requested_path = options.output_dir / f"{record.output_stem}.png"
            png_path, skipped = _fit_output_path(requested_path, options.conflict_policy)
            if skipped:
                skipped_files.append(requested_path)
            else:
                assert png_path is not None
                render_png_invitation(options.template_path, png_path, record.guest_name, options.render_settings)
                created_files.append(png_path)

        if options.export_pdf:
            requested_path = options.output_dir / f"{record.output_stem}.pdf"
            pdf_path, skipped = _fit_output_path(requested_path, options.conflict_policy)
            if skipped:
                skipped_files.append(requested_path)
            else:
                assert pdf_path is not None
                render_pdf_invitation(options.template_path, pdf_path, record.guest_name, options.render_settings)
                created_files.append(pdf_path)

        generated_invitation = GeneratedInvitation(
            guest_name=record.guest_name,
            output_stem=record.output_stem,
            created_files=created_files,
            skipped_files=skipped_files,
        )
        generated.append(generated_invitation)

        if progress_callback:
            progress_callback(index, len(prepared_records), generated_invitation)

    return generated
