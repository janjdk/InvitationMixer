from pathlib import Path
import tempfile
import unittest

from PIL import Image, ImageChops

from invitation_mixer.generator import (
    generate_invitations,
    prepare_guest_records,
    render_invitation_image,
    sanitize_filename,
)
from invitation_mixer.models import GenerationOptions, GuestRecord, RenderSettings


class GeneratorTests(unittest.TestCase):
    def test_sanitize_filename_removes_invalid_characters(self) -> None:
        self.assertEqual(sanitize_filename('Ada:/\\*?"<>|.'), "Ada")

    def test_prepare_guest_records_resolves_duplicate_output_names(self) -> None:
        prepared = prepare_guest_records(
            [
                GuestRecord(guest_name="Ada Lovelace", filename_stem="Family Invite", source_row=2),
                GuestRecord(guest_name="Grace Hopper", filename_stem="Family Invite", source_row=3),
                GuestRecord(guest_name="Margaret Hamilton", filename_stem="Family Invite", source_row=4),
            ]
        )

        self.assertEqual(
            [record.output_stem for record in prepared],
            ["Family Invite", "Family Invite (2)", "Family Invite (3)"],
        )

    def test_generate_invitations_creates_png_and_pdf(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            temp_path = Path(temp_dir)
            template_path = temp_path / "template.png"
            Image.new("RGB", (800, 600), color=(255, 255, 255)).save(template_path)

            output_dir = temp_path / "output"
            options = GenerationOptions(
                template_path=template_path,
                output_dir=output_dir,
                render_settings=RenderSettings(
                    font_path=None,
                    font_size=48,
                    text_color="#000000",
                    x=400,
                    y=300,
                    alignment="center",
                ),
                export_png=True,
                export_pdf=True,
                conflict_policy="rename",
            )

            results = generate_invitations(
                [GuestRecord(guest_name="Ada Lovelace", filename_stem="Ada Lovelace", source_row=2)],
                options,
            )

            self.assertEqual(len(results), 1)
            self.assertTrue((output_dir / "Ada Lovelace.png").exists())
            self.assertTrue((output_dir / "Ada Lovelace.pdf").exists())

    def test_render_invitation_image_returns_single_guest_preview(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            temp_path = Path(temp_dir)
            template_path = temp_path / "template.png"
            template_image = Image.new("RGB", (640, 480), color=(255, 255, 255))
            template_image.save(template_path)
            template_image.close()

            preview_image = render_invitation_image(
                template_path,
                "Ada Lovelace",
                RenderSettings(
                    font_path=None,
                    font_size=48,
                    text_color="#000000",
                    x=40,
                    y=40,
                    alignment="left",
                ),
            )

            try:
                self.assertEqual(preview_image.size, (640, 480))
                with Image.open(template_path) as original_image:
                    difference = ImageChops.difference(preview_image.convert("RGB"), original_image.convert("RGB"))
                    self.assertIsNotNone(difference.getbbox())
            finally:
                preview_image.close()


if __name__ == "__main__":
    unittest.main()
