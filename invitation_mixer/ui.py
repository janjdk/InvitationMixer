from __future__ import annotations

from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from openpyxl.utils.exceptions import InvalidFileException
from PIL import ImageTk

from invitation_mixer.excel import load_workbook_preview, resolve_guest_records
from invitation_mixer.generator import (
    generate_invitations,
    get_default_font_path,
    prepare_guest_records,
    render_invitation_image,
)
from invitation_mixer.models import GenerationOptions, GuestRecord, RenderSettings, WorkbookPreview


class InvitationMixerApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Invitation Mixer")
        self.minsize(1120, 760)

        self.template_var = tk.StringVar(value=self._default_template_path())
        self.workbook_var = tk.StringVar()
        self.sheet_var = tk.StringVar()
        self.guest_column_var = tk.StringVar()
        self.filename_column_var = tk.StringVar()
        self.font_path_var = tk.StringVar(value=get_default_font_path() or "")
        self.output_dir_var = tk.StringVar(value=str(Path.cwd() / "output"))
        self.color_var = tk.StringVar(value="#1F1F1F")
        self.x_var = tk.StringVar(value="1200")
        self.y_var = tk.StringVar(value="900")
        self.font_size_var = tk.StringVar(value="96")
        self.alignment_var = tk.StringVar(value="center")
        self.export_png_var = tk.BooleanVar(value=True)
        self.export_pdf_var = tk.BooleanVar(value=True)
        self.conflict_policy_var = tk.StringVar(value="rename")
        self.status_var = tk.StringVar(value="Choose a template and workbook to begin.")

        self.workbook_preview: WorkbookPreview | None = None
        self.guest_records: list[GuestRecord] = []
        self.prepared_guest_records: list[GuestRecord] = []
        self.preview_photo: ImageTk.PhotoImage | None = None

        self.column_labels: dict[str, str] = {"": "Use guest name"}
        self.label_to_column: dict[str, str] = {"Use guest name": ""}

        self._build_ui()

        if self.template_var.get() and Path(self.template_var.get()).exists():
            self.status_var.set("Template loaded from the repository root. Choose a workbook next.")

    def _build_ui(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)

        root_frame = ttk.Frame(self, padding=16)
        root_frame.grid(row=0, column=0, sticky="nsew")
        root_frame.columnconfigure(0, weight=1)
        root_frame.rowconfigure(4, weight=1)

        ttk.Label(
            root_frame,
            text="Create personalized invitations from an image template and an Excel workbook.",
            font=("Segoe UI", 12, "bold"),
        ).grid(row=0, column=0, sticky="w", pady=(0, 12))

        self._build_files_section(root_frame)
        self._build_mapping_section(root_frame)
        self._build_render_section(root_frame)
        self._build_preview_section(root_frame)

        actions = ttk.Frame(root_frame)
        actions.grid(row=5, column=0, sticky="ew", pady=(16, 0))
        actions.columnconfigure(0, weight=1)

        ttk.Label(actions, textvariable=self.status_var).grid(row=0, column=0, sticky="w")
        ttk.Button(actions, text="Preview selected guest", command=self.preview_selected_guest).grid(
            row=0,
            column=1,
            sticky="e",
            padx=(8, 0),
        )
        ttk.Button(actions, text="Generate invitations", command=self.generate).grid(
            row=0,
            column=2,
            sticky="e",
            padx=(8, 0),
        )

    def _build_files_section(self, parent: ttk.Frame) -> None:
        files_frame = ttk.LabelFrame(parent, text="Files", padding=12)
        files_frame.grid(row=1, column=0, sticky="ew")
        files_frame.columnconfigure(1, weight=1)

        ttk.Label(files_frame, text="Template image").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(files_frame, textvariable=self.template_var).grid(row=0, column=1, sticky="ew", pady=4)
        ttk.Button(files_frame, text="Browse", command=self.browse_template).grid(row=0, column=2, padx=(8, 0), pady=4)

        ttk.Label(files_frame, text="Excel workbook").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(files_frame, textvariable=self.workbook_var).grid(row=1, column=1, sticky="ew", pady=4)
        ttk.Button(files_frame, text="Browse", command=self.browse_workbook).grid(row=1, column=2, padx=(8, 0), pady=4)

        ttk.Label(files_frame, text="Worksheet").grid(row=2, column=0, sticky="w", padx=(0, 8), pady=4)
        self.sheet_combo = ttk.Combobox(files_frame, textvariable=self.sheet_var, state="readonly")
        self.sheet_combo.grid(row=2, column=1, sticky="ew", pady=4)
        self.sheet_combo.bind("<<ComboboxSelected>>", self.on_sheet_changed)

        ttk.Label(files_frame, text="Output folder").grid(row=3, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(files_frame, textvariable=self.output_dir_var).grid(row=3, column=1, sticky="ew", pady=4)
        ttk.Button(files_frame, text="Browse", command=self.browse_output_dir).grid(row=3, column=2, padx=(8, 0), pady=4)

    def _build_mapping_section(self, parent: ttk.Frame) -> None:
        mapping_frame = ttk.LabelFrame(parent, text="Workbook mapping", padding=12)
        mapping_frame.grid(row=2, column=0, sticky="ew", pady=(12, 0))
        mapping_frame.columnconfigure(1, weight=1)

        ttk.Label(mapping_frame, text="Guest name column").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        self.guest_column_combo = ttk.Combobox(mapping_frame, textvariable=self.guest_column_var, state="readonly")
        self.guest_column_combo.grid(row=0, column=1, sticky="ew", pady=4)
        self.guest_column_combo.bind("<<ComboboxSelected>>", self.refresh_guest_preview)

        ttk.Label(mapping_frame, text="Filename column").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=4)
        self.filename_column_combo = ttk.Combobox(mapping_frame, textvariable=self.filename_column_var, state="readonly")
        self.filename_column_combo.grid(row=1, column=1, sticky="ew", pady=4)
        self.filename_column_combo.bind("<<ComboboxSelected>>", self.refresh_guest_preview)

        ttk.Label(
            mapping_frame,
            text='Leave the filename column set to "Use guest name" to name each file from the guest column.',
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=(8, 0))

    def _build_render_section(self, parent: ttk.Frame) -> None:
        render_frame = ttk.LabelFrame(parent, text="Text and export settings", padding=12)
        render_frame.grid(row=3, column=0, sticky="ew", pady=(12, 0))
        for column in range(7):
            render_frame.columnconfigure(column, weight=1 if column in {1, 3, 5} else 0)

        ttk.Label(render_frame, text="Font file").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(render_frame, textvariable=self.font_path_var).grid(row=0, column=1, columnspan=4, sticky="ew", pady=4)
        ttk.Button(render_frame, text="Browse", command=self.browse_font).grid(row=0, column=5, sticky="ew", pady=4)

        ttk.Label(render_frame, text="X").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(render_frame, textvariable=self.x_var, width=10).grid(row=1, column=1, sticky="ew", pady=4)
        ttk.Label(render_frame, text="Y").grid(row=1, column=2, sticky="w", pady=4)
        ttk.Entry(render_frame, textvariable=self.y_var, width=10).grid(row=1, column=3, sticky="ew", pady=4)
        ttk.Label(render_frame, text="Font size").grid(row=1, column=4, sticky="w", pady=4)
        ttk.Entry(render_frame, textvariable=self.font_size_var, width=10).grid(row=1, column=5, sticky="ew", pady=4)

        ttk.Label(render_frame, text="Text color").grid(row=2, column=0, sticky="w", pady=4)
        ttk.Entry(render_frame, textvariable=self.color_var).grid(row=2, column=1, sticky="ew", pady=4)
        ttk.Label(render_frame, text="Alignment").grid(row=2, column=2, sticky="w", pady=4)
        ttk.Combobox(
            render_frame,
            textvariable=self.alignment_var,
            state="readonly",
            values=["left", "center", "right"],
        ).grid(row=2, column=3, sticky="ew", pady=4)

        ttk.Label(render_frame, text="If files exist").grid(row=2, column=4, sticky="w", pady=4)
        ttk.Combobox(
            render_frame,
            textvariable=self.conflict_policy_var,
            state="readonly",
            values=["rename", "overwrite", "skip"],
        ).grid(row=2, column=5, sticky="ew", pady=4)

        export_frame = ttk.Frame(render_frame)
        export_frame.grid(row=3, column=0, columnspan=6, sticky="w", pady=(8, 0))
        ttk.Checkbutton(export_frame, text="Export PNG", variable=self.export_png_var).grid(row=0, column=0, sticky="w")
        ttk.Checkbutton(export_frame, text="Export PDF", variable=self.export_pdf_var).grid(row=0, column=1, sticky="w", padx=(12, 0))
        ttk.Label(
            render_frame,
            text="X and Y are measured from the top-left of the template image.",
        ).grid(row=4, column=0, columnspan=6, sticky="w", pady=(8, 0))

    def _build_preview_section(self, parent: ttk.Frame) -> None:
        preview_frame = ttk.LabelFrame(parent, text="Preview", padding=12)
        preview_frame.grid(row=4, column=0, sticky="nsew", pady=(12, 0))
        preview_frame.columnconfigure(0, weight=1)
        preview_frame.columnconfigure(1, weight=1)
        preview_frame.columnconfigure(2, weight=2)
        preview_frame.rowconfigure(1, weight=1)

        ttk.Label(preview_frame, text="Guests and output names").grid(row=0, column=0, sticky="w")
        ttk.Label(preview_frame, text="Warnings").grid(row=0, column=1, sticky="w")
        ttk.Label(preview_frame, text="Single invitation preview").grid(row=0, column=2, sticky="w")

        self.preview_listbox = tk.Listbox(preview_frame, exportselection=False)
        self.preview_listbox.grid(row=1, column=0, sticky="nsew", padx=(0, 8))
        self.preview_listbox.bind("<<ListboxSelect>>", self.on_guest_selected)

        self.warning_listbox = tk.Listbox(preview_frame, exportselection=False)
        self.warning_listbox.grid(row=1, column=1, sticky="nsew", padx=(0, 8))

        image_preview_frame = ttk.Frame(preview_frame)
        image_preview_frame.grid(row=1, column=2, sticky="nsew")
        image_preview_frame.columnconfigure(0, weight=1)
        image_preview_frame.rowconfigure(1, weight=1)

        self.preview_guest_var = tk.StringVar(value="Select a guest to preview a single mix.")
        ttk.Label(image_preview_frame, textvariable=self.preview_guest_var).grid(row=0, column=0, sticky="w", pady=(0, 8))
        self.preview_image_label = ttk.Label(
            image_preview_frame,
            text="No preview loaded.",
            anchor="center",
            relief="solid",
            padding=8,
        )
        self.preview_image_label.grid(row=1, column=0, sticky="nsew")

    def _default_template_path(self) -> str:
        for file_name in ("invitation.png", "invitatioin.png"):
            default_template = Path.cwd() / file_name
            if default_template.exists():
                return str(default_template)
        return ""

    def _set_column_choices(self, headers: list[str]) -> None:
        self.column_labels = {"": "Use guest name"}
        self.label_to_column = {"Use guest name": ""}

        guest_values: list[str] = []
        filename_values: list[str] = ["Use guest name"]

        for header in headers:
            label = header
            guest_values.append(label)
            filename_values.append(label)
            self.column_labels[header] = label
            self.label_to_column[label] = header

        self.guest_column_combo.configure(values=guest_values)
        self.filename_column_combo.configure(values=filename_values)

        if guest_values and self.guest_column_var.get() not in guest_values:
            self.guest_column_var.set(guest_values[0])

        if self.filename_column_var.get() not in filename_values:
            self.filename_column_var.set("Use guest name")

    def _filename_column_name(self) -> str:
        return self.label_to_column.get(self.filename_column_var.get(), "")

    def browse_template(self) -> None:
        selected_path = filedialog.askopenfilename(
            title="Choose an invitation template",
            filetypes=[("Image files", "*.png *.jpg *.jpeg"), ("All files", "*.*")],
        )
        if selected_path:
            self.template_var.set(selected_path)
            self.status_var.set("Template selected.")

    def browse_workbook(self) -> None:
        selected_path = filedialog.askopenfilename(
            title="Choose an Excel workbook",
            filetypes=[("Excel workbooks", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if selected_path:
            self.workbook_var.set(selected_path)
            self.load_workbook()

    def browse_output_dir(self) -> None:
        selected_path = filedialog.askdirectory(title="Choose an output folder")
        if selected_path:
            self.output_dir_var.set(selected_path)

    def browse_font(self) -> None:
        selected_path = filedialog.askopenfilename(
            title="Choose a TrueType font",
            filetypes=[("TrueType fonts", "*.ttf *.otf"), ("All files", "*.*")],
        )
        if selected_path:
            self.font_path_var.set(selected_path)

    def on_sheet_changed(self, _event: object | None = None) -> None:
        self.load_workbook(sheet_name=self.sheet_var.get())

    def on_guest_selected(self, _event: object | None = None) -> None:
        self.preview_selected_guest(suppress_errors=True)

    def load_workbook(self, sheet_name: str | None = None) -> None:
        workbook_path = self.workbook_var.get().strip()
        if not workbook_path:
            messagebox.showerror("Workbook required", "Choose an Excel workbook first.")
            return

        try:
            preview = load_workbook_preview(workbook_path, sheet_name=sheet_name)
        except (FileNotFoundError, InvalidFileException, OSError, ValueError) as error:
            messagebox.showerror("Workbook error", str(error))
            return

        self.workbook_preview = preview
        self.sheet_combo.configure(values=preview.sheet_names)
        self.sheet_var.set(preview.selected_sheet)
        self._set_column_choices(preview.headers)
        self.refresh_guest_preview()
        self.status_var.set(
            f'Loaded worksheet "{preview.selected_sheet}" with {len(preview.rows)} invitation rows.'
        )

    def refresh_guest_preview(self, _event: object | None = None) -> None:
        previously_selected = self.selected_guest_index()
        self.preview_listbox.delete(0, tk.END)
        self.warning_listbox.delete(0, tk.END)

        if not self.workbook_preview:
            self.guest_records = []
            self.prepared_guest_records = []
            self._clear_single_preview("Load a workbook to preview a single invitation.")
            return

        guest_column = self.guest_column_var.get()
        filename_column = self._filename_column_name()
        if not guest_column:
            return

        records, warnings = resolve_guest_records(
            self.workbook_preview.rows,
            guest_name_column=guest_column,
            filename_column=filename_column or None,
        )
        self.guest_records = records
        prepared_records = prepare_guest_records(records)
        self.prepared_guest_records = prepared_records

        for record in prepared_records:
            self.preview_listbox.insert(tk.END, f"{record.guest_name} -> {record.output_stem}")

        if not prepared_records:
            self.preview_listbox.insert(tk.END, "No guests are ready to generate yet.")
            self._clear_single_preview("No guests are ready to preview yet.")
        else:
            selected_index = previously_selected if previously_selected is not None else 0
            selected_index = min(selected_index, len(prepared_records) - 1)
            self.preview_listbox.selection_set(selected_index)
            self.preview_listbox.activate(selected_index)
            self.preview_selected_guest(suppress_errors=True)

        for warning in warnings:
            self.warning_listbox.insert(tk.END, warning)

        if not warnings:
            self.warning_listbox.insert(tk.END, "No workbook warnings.")

    def _clear_single_preview(self, message: str) -> None:
        self.preview_photo = None
        self.preview_guest_var.set(message)
        self.preview_image_label.configure(image="", text="No preview loaded.")

    def selected_guest_index(self) -> int | None:
        selection = self.preview_listbox.curselection()
        if not selection:
            return None
        return int(selection[0])

    def _selected_guest_record(self) -> GuestRecord:
        selected_index = self.selected_guest_index()
        if selected_index is None or selected_index >= len(self.prepared_guest_records):
            raise ValueError("Select a guest from the preview list first.")
        return self.prepared_guest_records[selected_index]

    def _build_template_path(self) -> Path:
        template_path = Path(self.template_var.get().strip())
        if not template_path.exists():
            raise ValueError("Choose a valid template image before previewing or generating invitations.")
        if template_path.suffix.lower() not in {".png", ".jpg", ".jpeg"}:
            raise ValueError("The template must be a PNG or JPEG image.")
        return template_path

    def _build_render_settings(self) -> RenderSettings:
        font_path = self.font_path_var.get().strip() or None
        if font_path and not Path(font_path).exists():
            raise ValueError("The selected font file does not exist.")

        render_settings = RenderSettings(
            font_path=font_path,
            font_size=int(self.font_size_var.get().strip()),
            text_color=self.color_var.get().strip(),
            x=int(self.x_var.get().strip()),
            y=int(self.y_var.get().strip()),
            alignment=self.alignment_var.get().strip().lower(),
        )

        if render_settings.font_size <= 0:
            raise ValueError("Font size must be greater than zero.")
        if render_settings.alignment not in {"left", "center", "right"}:
            raise ValueError("Alignment must be left, center, or right.")
        return render_settings

    def _build_generation_options(self) -> GenerationOptions:
        template_path = self._build_template_path()

        raw_output_dir = self.output_dir_var.get().strip()
        if not raw_output_dir:
            raise ValueError("Choose an output folder before generating invitations.")
        output_dir = Path(raw_output_dir)
        render_settings = self._build_render_settings()
        if self.conflict_policy_var.get().strip().lower() not in {"rename", "overwrite", "skip"}:
            raise ValueError("Conflict handling must be rename, overwrite, or skip.")

        return GenerationOptions(
            template_path=template_path,
            output_dir=output_dir,
            render_settings=render_settings,
            export_png=self.export_png_var.get(),
            export_pdf=self.export_pdf_var.get(),
            conflict_policy=self.conflict_policy_var.get().strip().lower(),
        )

    def preview_selected_guest(self, suppress_errors: bool = False) -> None:
        try:
            guest_record = self._selected_guest_record()
            preview_image = render_invitation_image(
                self._build_template_path(),
                guest_record.guest_name,
                self._build_render_settings(),
            )
        except (FileNotFoundError, OSError, ValueError) as error:
            if suppress_errors:
                self._clear_single_preview("Preview is unavailable until the current settings are valid.")
                return
            messagebox.showerror("Preview error", str(error))
            return

        try:
            display_image = preview_image.copy()
            display_image.thumbnail((560, 360))
            self.preview_photo = ImageTk.PhotoImage(display_image)
            self.preview_guest_var.set(
                f'Previewing: {guest_record.guest_name} ({guest_record.output_stem})'
            )
            self.preview_image_label.configure(image=self.preview_photo, text="")
            self.status_var.set(f"Preview refreshed for {guest_record.guest_name}.")
        finally:
            preview_image.close()
            display_image.close()

    def generate(self) -> None:
        if not self.workbook_preview:
            messagebox.showerror("Workbook required", "Load an Excel workbook before generating invitations.")
            return

        self.refresh_guest_preview()

        if not self.guest_records:
            messagebox.showerror("No guests found", "The selected workbook does not contain any valid guest names.")
            return

        try:
            options = self._build_generation_options()
            results = generate_invitations(
                self.guest_records,
                options,
                progress_callback=self._report_progress,
            )
        except (FileNotFoundError, OSError, ValueError) as error:
            messagebox.showerror("Generation error", str(error))
            return

        created_count = sum(len(result.created_files) for result in results)
        skipped_count = sum(len(result.skipped_files) for result in results)
        self.status_var.set(
            f"Generated {created_count} files for {len(results)} guests in {options.output_dir}."
        )
        messagebox.showinfo(
            "Generation complete",
            (
                f"Generated invitations for {len(results)} guests.\n\n"
                f"Created files: {created_count}\n"
                f"Skipped files: {skipped_count}\n"
                f"Output folder: {options.output_dir}"
            ),
        )

    def _report_progress(self, current: int, total: int, result: object) -> None:
        self.status_var.set(f"Generating invitations... {current}/{total}")
        self.update_idletasks()
