"""End-to-end batch runner combining Excel lookups, preprocessing, AcroForm, text & image overlays."""

from __future__ import annotations

import os
import re
import unicodedata
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Mapping, Sequence

import pymupdf

from pdf_bulk_fill.currency_parser import (
    resolve_locale_spec,
    validate_configured_currency,
)
from pdf_bulk_fill.errors import (
    ExcelLoadError,
    PdfBulkFillError,
    PdfRenderError,
    PreprocessError,
    TemplateParseError,
)
from pdf_bulk_fill.excel_loader import WorkbookStore, open_workbook
from pdf_bulk_fill.pdf_form import (
    RR_FORM_COMB_GROUPS,
    apply_form_fields_to_page,
    expand_comb_groups,
)
from pdf_bulk_fill.pdf_image_overlay import apply_image_overlays_to_page
from pdf_bulk_fill.pdf_text_overlay import apply_text_overlays_to_page
from pdf_bulk_fill.preprocess import apply_preprocess
from pdf_bulk_fill.session import (
    SessionConfig,
    SourceFileEntry,
    resolve_source_path,
    save_session,
)
from pdf_bulk_fill.template_parser import (
    DEFAULT_OVERLAY_SHEET,
    DEFAULT_RECORD_SHEET,
    DEFAULT_SETTINGS_SHEET,
    OverlayDefinition,
    RecordEntry,
    TemplateSettings,
    apply_concat,
    get_required_source_files,
    load_overlay_definitions,
    load_record_list,
    load_template_settings,
    parse_comb_leading_space,
    parse_comb_wrap,
)

_UNSAFE_FILENAME_CHARS = re.compile(r'[\x00-\x1f<>:"/\\|?*]+')
_WINDOWS_RESERVED_NAMES = frozenset(
    {"CON", "PRN", "AUX", "NUL"}
    | {f"COM{i}" for i in range(1, 10)}
    | {f"LPT{i}" for i in range(1, 10)}
)
MAX_FILENAME_PART_LEN = 100


def _restrict_file_permissions(path: Path) -> None:
    """Restrict sensitive output file permissions to owner read/write (0o600) on POSIX."""
    if os.name == "posix":
        try:
            os.chmod(path, 0o600)
        except OSError:
            pass


@dataclass(frozen=True)
class RecordResult:
    """Outcome of generating a single PDF record."""

    key: str
    identifier: str
    output_path: Path | None
    success: bool
    error: str | None = None
    warnings: tuple[str, ...] = ()


@dataclass
class BatchSummary:
    """Aggregated outcome of a bulk PDF fill run."""

    total: int
    succeeded: int
    failed: int
    results: list[RecordResult] = field(default_factory=list)


def sanitize_filename_part(text: str) -> str:
    """Normalize Unicode (NFC), strip unsafe chars, guard Windows device names, and cap length."""
    normalized = unicodedata.normalize("NFC", str(text))
    cleaned = _UNSAFE_FILENAME_CHARS.sub("_", normalized).strip(" .")
    if len(cleaned) > MAX_FILENAME_PART_LEN:
        cleaned = cleaned[:MAX_FILENAME_PART_LEN].rstrip(" .")
    if not cleaned:
        return "record"
    stem = cleaned.split(".", 1)[0].upper()
    if stem in _WINDOWS_RESERVED_NAMES:
        cleaned = f"_{cleaned}"
    return cleaned


def _canonical_filename_key(filename: str) -> str:
    """Compute a filesystem-safe canonical caseless key (Unicode 3.13: NFD(casefold(NFD(s)))).

    Detects collisions across NFC vs NFD (macOS APFS/HFS+), casefolding (e.g. ß vs SS),
    combining-mark reordering, and ASCII case differences.
    """
    nfd = unicodedata.normalize("NFD", filename)
    return unicodedata.normalize("NFD", nfd.casefold())


def _build_record_filename(record: RecordEntry) -> str:
    return (
        f"{sanitize_filename_part(record.key)}"
        f"-{sanitize_filename_part(record.identifier)}.pdf"
    )


def _resolve_raw_value(
    overlay: OverlayDefinition,
    record: RecordEntry,
    store: WorkbookStore,
) -> Any:
    """Fetch the native raw value (int/float/datetime/str) for one OverlayDefinition & RecordEntry."""
    content = overlay.content

    if "File" in content or overlay.content_type == "File":
        file_name = str(content.get("File", "")).strip()
        sheet_name = str(content.get("Sheet", "")).strip()
        key_col = str(content.get("PrimaryKey", content.get("PrimeryKey", ""))).strip()
        value_col = str(content.get("Value", "")).strip()
        missing = [
            req
            for req, val in (
                ("File", file_name),
                ("Sheet", sheet_name),
                ("PrimaryKey", key_col),
                ("Value", value_col),
            )
            if not val
        ]
        if missing:
            raise TemplateParseError(
                f"Incomplete file lookup at Overlay index {overlay.index} ('{overlay.name}'): "
                f"missing required key(s): {', '.join(missing)}."
            )
        found, value = store.lookup_raw(file_name, sheet_name, record.key, key_col, value_col)
        if not found:
            raise ExcelLoadError(
                f"Primary key '{record.key}' not found in {file_name}[{sheet_name}:{key_col}]."
            )
        return value

    return content.get("Text", "")


def resolve_record_payload(
    record: RecordEntry,
    overlays: Sequence[OverlayDefinition],
    store: WorkbookStore,
    *,
    default_currency: str | None = None,
    default_locale: str | None = None,
) -> tuple[dict[str, Any], list[dict[str, Any]], list[dict[str, Any]]]:
    """Resolve all overlays for one record into (form_fields, text_overlays, image_overlays)."""
    form_fields: dict[str, Any] = {}
    text_overlays: list[dict[str, Any]] = []
    image_overlays: list[dict[str, Any]] = []

    # Unified list so !<CONCAT><TargetName> can append to either text overlays or form fields
    concat_targets: list[dict[str, Any]] = []

    for overlay in overlays:
        if overlay.is_overflow:
            continue
        if overlay.content_type == "Image":
            if "File" in overlay.content:
                # Data-driven image: cell in source workbook contains <DocType=...><FileName=...>
                asset_spec: Any = _resolve_raw_value(overlay, record, store)
            else:
                # Constant/static image: properties defined directly in TEMPLATE.xlsx Content
                asset_spec = overlay.content
            image_overlays.append(
                {
                    "name": overlay.name,
                    "asset": asset_spec,
                    "param": overlay.params or {},
                }
            )
            continue

        raw_val = _resolve_raw_value(overlay, record, store)
        try:
            processed_val = apply_preprocess(
                raw_val,
                overlay.preprocess,
                default_currency=default_currency,
                default_locale=default_locale,
            )
        except PreprocessError as exc:
            raise PreprocessError(
                f"Record '{record.key}' mapping '{overlay.name}': {exc}"
            ) from exc

        if overlay.is_concat:
            apply_concat(concat_targets, overlay.name, processed_val)
            continue

        if overlay.content_type == "FormField":
            params = overlay.params or {}
            field_name = str(params.get("Field", overlay.name))
            entry = {"name": overlay.name, "field": field_name, "string": processed_val}
            concat_targets.append(entry)
        else:
            entry = {
                "name": overlay.name,
                "string": processed_val,
                "param": overlay.params or {},
            }
            text_overlays.append(entry)
            concat_targets.append(entry)

    # Extract final form_fields values (after any !<CONCAT> mutations)
    for target in concat_targets:
        if "field" in target:
            form_fields[target["field"]] = target["string"]

    return form_fields, text_overlays, image_overlays


def extract_comb_field_options(
    overlays: Sequence[OverlayDefinition],
    settings: TemplateSettings | None = None,
) -> dict[str, dict[str, Any]]:
    """Build per-field comb wrapping options combining ``Settings`` defaults and ``Overlay`` params.

    Precedence: per-field ``Overlay`` ``Param`` > ``Settings`` sheet > Python API defaults
    (``wrap_mode='continuous'``, ``leading_space_on_newline=False``).
    """
    default_wrap = (
        parse_comb_wrap(settings.comb_wrap, context="Settings comb_wrap")
        if settings and settings.comb_wrap is not None
        else "continuous"
    )
    default_leading = (
        parse_comb_leading_space(
            settings.comb_leading_space, context="Settings comb_leading_space"
        )
        if settings and settings.comb_leading_space is not None
        else False
    )

    options: dict[str, dict[str, Any]] = {
        group_name: {
            "wrap_mode": default_wrap,
            "leading_space_on_newline": default_leading,
        }
        for group_name in RR_FORM_COMB_GROUPS
    }

    for overlay in overlays:
        if overlay.content_type != "FormField" or overlay.is_concat:
            continue
        params = overlay.params or {}
        field_name = str(params.get("Field", overlay.name))
        entry = dict(
            options.get(
                field_name,
                {
                    "wrap_mode": default_wrap,
                    "leading_space_on_newline": default_leading,
                },
            )
        )
        if "CombWrap" in params:
            entry["wrap_mode"] = parse_comb_wrap(
                params["CombWrap"], context=f"Field '{field_name}' CombWrap"
            )
        if "CombLeadingSpace" in params:
            entry["leading_space_on_newline"] = parse_comb_leading_space(
                params["CombLeadingSpace"],
                context=f"Field '{field_name}' CombLeadingSpace",
            )
        options[field_name] = entry

    return options


def extract_overflow_definitions(
    overlays: Sequence[OverlayDefinition],
) -> dict[str, dict[str, Any]]:
    """Map target AcroForm field names to their ``!<OVERFLOW>`` continuation text overlay specs."""
    target_field_by_name: dict[str, str] = {}
    for overlay in overlays:
        if overlay.content_type == "FormField" and not overlay.is_concat:
            params = overlay.params or {}
            target_field_by_name[overlay.name] = str(params.get("Field", overlay.name))

    overflow_specs: dict[str, dict[str, Any]] = {}
    for overlay in overlays:
        if not overlay.is_overflow:
            continue
        target_name = overlay.overflow_target
        if target_name is None or target_name not in target_field_by_name:
            continue
        field_name = target_field_by_name[target_name]
        overflow_specs[field_name] = {
            "name": overlay.name,
            "param": overlay.params or {},
            "preprocess": overlay.preprocess,
        }
    return overflow_specs


def render_record_pdf(
    template_pdf: str | Path,
    output_pdf: str | Path,
    *,
    form_fields: Mapping[str, Any] | None = None,
    text_overlays: Sequence[Mapping[str, Any]] | None = None,
    image_overlays: Sequence[Mapping[str, Any]] | None = None,
    overflow_specs: Mapping[str, Mapping[str, Any]] | None = None,
    default_currency: str | None = None,
    default_locale: str | None = None,
    page_index: int = 0,
    flatten: bool = False,
    image_base_dir: str | Path | None = None,
    skip_missing_images: bool = False,
    strict_unknown_fields: bool = True,
    strict_maxlen: bool = True,
    comb_options: Mapping[str, Mapping[str, Any]] | None = None,
    warnings_out: list[str] | None = None,
) -> Path:
    """Render a single output PDF combining images, coordinate text, AcroForm, and overflow overlays."""
    src_path = Path(template_pdf)
    if not src_path.exists():
        raise PdfRenderError(f"PDF template not found: {src_path}")

    doc = pymupdf.open(src_path)
    try:
        if page_index < 0 or page_index >= len(doc):
            raise PdfRenderError(
                f"Page index {page_index} out of range for '{src_path.name}' ({len(doc)} pages)."
            )
        page = doc[page_index]

        if image_overlays:
            apply_image_overlays_to_page(
                page,
                image_overlays,
                base_dir=image_base_dir,
                skip_missing=skip_missing_images,
                warnings_out=warnings_out,
            )

        if text_overlays:
            apply_text_overlays_to_page(page, text_overlays)

        captured_overflows: dict[str, str] = {}
        overflow_field_names = set(overflow_specs.keys()) if overflow_specs else None

        if form_fields:
            expanded = expand_comb_groups(
                form_fields,
                strict=strict_maxlen,
                field_options=comb_options,
                overflow_fields=overflow_field_names,
                overflows_out=captured_overflows,
                warnings_out=warnings_out,
            )
            apply_form_fields_to_page(
                page,
                expanded,
                strict_maxlen=strict_maxlen,
                strict_unknown_fields=strict_unknown_fields,
                overflow_fields=overflow_field_names,
                overflows_out=captured_overflows,
                warnings_out=warnings_out,
            )

        if overflow_specs and captured_overflows:
            overflow_overlays: list[dict[str, Any]] = []
            for field_name, raw_overflow in captured_overflows.items():
                spec = overflow_specs.get(field_name)
                if not spec or not raw_overflow:
                    continue
                try:
                    processed_overflow = apply_preprocess(
                        raw_overflow,
                        spec.get("preprocess"),
                        default_currency=default_currency,
                        default_locale=default_locale,
                    )
                except PreprocessError as exc:
                    raise PreprocessError(
                        f"Overflow mapping '{spec['name']}': {exc}"
                    ) from exc
                overflow_overlays.append(
                    {
                        "name": spec["name"],
                        "string": processed_overflow,
                        "param": spec.get("param") or {},
                    }
                )
            if overflow_overlays:
                apply_text_overlays_to_page(page, overflow_overlays)

        if flatten:
            doc.bake(annots=False, widgets=True)

        dst_path = Path(output_pdf)
        if dst_path.is_symlink():
            raise PdfRenderError(f"Refusing to write output PDF through symlink: {dst_path}")
        dst_path.parent.mkdir(parents=True, exist_ok=True)
        doc.save(dst_path, deflate=True)
        _restrict_file_permissions(dst_path)
        return dst_path
    finally:
        doc.close()


def run_batch(
    pdf_template: str | Path,
    template_excel: str | Path,
    output_dir: str | Path,
    *,
    session: SessionConfig | None = None,
    source_dir: str | Path | None = None,
    image_dir: str | Path | None = None,
    page_index: int = 0,
    flatten: bool = False,
    skip_missing_images: bool = False,
    strict_unknown_fields: bool = True,
    allow_truncation: bool = False,
    default_currency: str | None = None,
    input_locale: str | None = None,
    record_sheet: str = DEFAULT_RECORD_SHEET,
    overlay_sheet: str = DEFAULT_OVERLAY_SHEET,
    settings_sheet: str = DEFAULT_SETTINGS_SHEET,
    password_provider: Callable[[str], str | None] | None = None,
    file_locator: Callable[[str], str | Path | None] | None = None,
    save_session_path: str | Path | None = None,
) -> BatchSummary:
    """Execute a full batch PDF fill run across all records in ``template_excel``."""
    pdf_path = Path(pdf_template)
    tpl_path = Path(template_excel)
    out_dir = Path(output_dir)

    effective_source_dir = (
        Path(source_dir)
        if source_dir is not None
        else (Path(session.source_dir) if session and session.source_dir else tpl_path.parent)
    )
    effective_image_dir = (
        Path(image_dir)
        if image_dir is not None
        else (Path(session.image_dir) if session and session.image_dir else effective_source_dir)
    )

    if not tpl_path.exists():
        raise TemplateParseError(f"Template file not found: {tpl_path}")

    tpl_wb = open_workbook(tpl_path, password_provider=password_provider)
    try:
        records = load_record_list(tpl_path, sheet_name=record_sheet, workbook=tpl_wb)
        overlays = load_overlay_definitions(tpl_path, sheet_name=overlay_sheet, workbook=tpl_wb)
        tpl_settings = load_template_settings(tpl_path, sheet_name=settings_sheet, workbook=tpl_wb)
    finally:
        tpl_wb.close()
    comb_options = extract_comb_field_options(overlays, tpl_settings)
    overflow_specs = extract_overflow_definitions(overlays)
    required_files = get_required_source_files(overlays)

    effective_currency = (
        default_currency
        if default_currency is not None
        else (
            session.currency
            if session and session.currency is not None
            else tpl_settings.currency
        )
    )
    effective_locale = (
        input_locale
        if input_locale is not None
        else (
            session.input_locale
            if session and session.input_locale is not None
            else tpl_settings.input_locale
        )
    )

    # Validate configured locale and currency eagerly before processing or writing any PDFs
    resolve_locale_spec(effective_locale)
    validate_configured_currency(effective_currency, input_locale=effective_locale)

    active_session = session or SessionConfig(
        pdf_file=str(pdf_path),
        template_file=str(tpl_path),
        source_files=[],
        output_dir=str(out_dir),
    )

    # Pre-detect canonical caseless output filename collisions across the batch
    planned_filenames = [_build_record_filename(r) for r in records]
    collision_groups: dict[str, list[RecordEntry]] = defaultdict(list)
    for rec, fname in zip(records, planned_filenames):
        collision_groups[_canonical_filename_key(fname)].append(rec)

    results: list[RecordResult] = []
    succeeded = 0
    failed = 0
    batch_written_paths: list[Path] = []

    with WorkbookStore() as store:
        resolved_entries: list[SourceFileEntry] = []
        for file_name in required_files:
            if source_dir is not None:
                # Explicit --source-dir / source_dir override takes precedence over saved session
                src_base = Path(source_dir)
                src_rel = Path(file_name)
                candidate = src_base / src_rel
                if src_rel.is_absolute() or not candidate.resolve().is_relative_to(src_base.resolve()):
                    raise ExcelLoadError(
                        f"Source workbook path '{file_name}' escapes configured source directory '{src_base}'."
                    )
                if not candidate.exists():
                    if file_locator is not None:
                        located = file_locator(file_name)
                        if located:
                            candidate = Path(located)
                    if not candidate.exists():
                        raise ExcelLoadError(
                            f"Required source workbook '{file_name}' not found in "
                            f"explicit source directory '{src_base}'."
                        )
            else:
                candidate = resolve_source_path(
                    file_name, active_session, effective_source_dir
                )
                if not candidate.exists() and file_locator is not None:
                    located = file_locator(file_name)
                    if located:
                        candidate = Path(located)
            store.load(
                candidate,
                alias=file_name,
                password_provider=password_provider,
            )
            resolved_path = candidate.resolve()
            resolved_entries.append(
                SourceFileEntry(
                    name=file_name,
                    path=str(resolved_path.parent),
                    file_path=str(resolved_path),
                )
            )

        if save_session_path is not None:
            updated_session = SessionConfig(
                pdf_file=str(pdf_path.resolve()),
                template_file=str(tpl_path.resolve()),
                source_files=resolved_entries,
                output_dir=str(out_dir.resolve()),
                source_dir=str(effective_source_dir.resolve()),
                image_dir=str(effective_image_dir.resolve()),
                page_index=page_index,
                flatten=flatten,
                skip_missing_images=skip_missing_images,
                allow_truncation=allow_truncation,
                currency=effective_currency,
                input_locale=effective_locale,
            )
            save_session(save_session_path, updated_session)

        out_dir.mkdir(parents=True, exist_ok=True)
        for record, filename in zip(records, planned_filenames):
            colliding = collision_groups[_canonical_filename_key(filename)]
            if len(colliding) > 1:
                conflict_desc = ", ".join(
                    f"({r.key!r}, {r.identifier!r})" for r in colliding
                )
                results.append(
                    RecordResult(
                        key=record.key,
                        identifier=record.identifier,
                        output_path=None,
                        success=False,
                        error=(
                            f"Output filename collision: '{filename}' is targeted by "
                            f"multiple records: {conflict_desc}."
                        ),
                    )
                )
                failed += 1
                continue

            target_pdf = out_dir / filename
            if target_pdf.exists() and any(
                os.path.samefile(target_pdf, prev) for prev in batch_written_paths
            ):
                results.append(
                    RecordResult(
                        key=record.key,
                        identifier=record.identifier,
                        output_path=None,
                        success=False,
                        error=(
                            f"Output filename collision: '{filename}' resolves to an "
                            "output file already written in this batch."
                        ),
                    )
                )
                failed += 1
                continue

            record_warnings: list[str] = []
            try:
                form_fields, text_overlays, image_overlays = resolve_record_payload(
                    record,
                    overlays,
                    store,
                    default_currency=effective_currency,
                    default_locale=effective_locale,
                )
                rendered_path = render_record_pdf(
                    pdf_path,
                    target_pdf,
                    form_fields=form_fields,
                    text_overlays=text_overlays,
                    image_overlays=image_overlays,
                    overflow_specs=overflow_specs,
                    default_currency=effective_currency,
                    default_locale=effective_locale,
                    page_index=page_index,
                    flatten=flatten,
                    image_base_dir=effective_image_dir,
                    skip_missing_images=skip_missing_images,
                    strict_unknown_fields=strict_unknown_fields,
                    strict_maxlen=not allow_truncation,
                    comb_options=comb_options,
                    warnings_out=record_warnings,
                )
                batch_written_paths.append(rendered_path)
                results.append(
                    RecordResult(
                        key=record.key,
                        identifier=record.identifier,
                        output_path=rendered_path,
                        success=True,
                        warnings=tuple(record_warnings),
                    )
                )
                succeeded += 1
            except PdfBulkFillError as exc:
                results.append(
                    RecordResult(
                        key=record.key,
                        identifier=record.identifier,
                        output_path=None,
                        success=False,
                        error=str(exc),
                        warnings=tuple(record_warnings),
                    )
                )
                failed += 1

    return BatchSummary(
        total=len(records),
        succeeded=succeeded,
        failed=failed,
        results=results,
    )
