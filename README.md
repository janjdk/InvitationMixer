# Invitation Mixer

Invitation Mixer is a local desktop app for generating personalized invitations from an image template and an Excel workbook of guest names.

## Features

- Load a PNG or JPEG invitation template
- Import guest data from `.xlsx` and `.xlsm` workbooks
- Choose the worksheet and which column contains the guest name
- Optionally choose a separate filename column
- Preview a single personalized invitation for the currently selected guest
- Configure text placement, font, size, color, and alignment
- Export each invitation as **PNG**, **PDF**, or both
- Handle filename conflicts by overwriting, skipping, or creating numbered copies

## Run the app

1. Create a virtual environment:
   `python -m venv .venv`
2. Install dependencies:
   `.venv\Scripts\python -m pip install -r requirements.txt`
3. Start the desktop app:
   `.venv\Scripts\python app.py`

If `invitation.png` is present in the repository root, the app pre-selects it as the default template.

## Preview a single mix

1. Load the template image and workbook.
2. Choose the worksheet, guest name column, and optional filename column.
3. Select a guest from the preview list.
4. Click **Preview selected guest** to render a single personalized mix with the current text settings.

The preview updates the right-hand panel without exporting any files, so you can fine-tune placement and styling before generating the full batch.

## Excel format

- The first row must contain column headers.
- Each following row represents one invitation.
- Blank guest names are skipped and shown in the warnings list.
- If multiple rows resolve to the same filename, the app automatically adds ` (2)`, ` (3)`, and so on.

## Notes

- The first version assumes the invitation template is an image file.
- PDF output is produced by drawing the template image and guest name onto a PDF page.
