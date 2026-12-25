"""FastAPI application over the matching pipeline.

Thin HTTP layer only: it accepts two uploads, delegates to
app.services.write_result.run_and_write, and renders the outcome. All
matching / pricing / reading logic stays in the tested core and service
modules. Uploaded files (and the produced `WA` workbook) are kept per session
token so the multi-sheet choice / confirmation step can re-run without a
re-upload.

Flow:
  GET  /                       -> upload form
  GET  /admin                  -> admin dashboard
  GET  /admin/{section}        -> admin section
  POST /run                    -> save uploads, resolve sheet, show
                                   region/coefficient confirmation (or sheet
                                   choice first, if the file has several)
  GET  /run?token=&sheet=      -> re-run preview for a chosen sheet
  POST /confirm                -> user-confirmed region/coefficient -> run
  GET  /download?token=        -> download the produced WA workbook
"""

import shutil
import sqlite3
from html import escape
import sys
import tempfile
import uuid
from urllib.parse import parse_qsl, quote, urlencode
from dataclasses import dataclass, field, replace
from datetime import date, datetime
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from fastapi import FastAPI, File, Form, Request, UploadFile
from starlette.background import BackgroundTask
from starlette.concurrency import run_in_threadpool
from fastapi.responses import FileResponse, HTMLResponse, RedirectResponse

from app.web.brand import PRODUCT_NAME
from app.web.grand_routes import install_grand_routes
from app.web.lsr_learning_routes import install_lsr_learning_routes
from app.services.lsr_evidence import EvidenceReport, evaluate_lsr_sources
from app.services.catalog_source import CatalogNotAvailableError, database_has_catalog
from app.services.read_estimate import (
    EstimateReadError,
    KeyDataNotFoundError,
    MultipleSheetsError,
)
from app.services.write_result import preview_estimate_context, run_and_write
from app.services.postprocessing import persist_processing_job
from app.services.rnmc_zip import analyze_rnmc_zip_dry_run, commit_rnmc_zip_import_log
from app.services.rnmc_excel import analyze_rnmc_zip_row_preview, import_rnmc_zip_catalog_rows
from app.services.tkp_shadow import (
    SemanticModelUnavailableError,
    ShadowComparison,
    build_shadow_comparison,
    discover_local_semantic_backends,
    load_qwen_semantic_backend,
)
from core.tkp_matching import TkpSemanticScoringError, build_tkp_catalog_index
from core.task_numbers import normalize_single_task_number
from core.storage.catalog import (
    allow_import_retry,
    clear_catalog_for_rebuild,
    count_catalog_rows,
    get_imported_file,
    import_catalog_from_excel,
    import_legacy_file_log,
    sync_legacy_file_log_history,
    list_catalog_editor_page,
    normalize_import_filename,
    list_catalog_items_for_imported_file,
    list_catalog_sources,
    list_import_row_logs,
    list_imported_files,
    update_imported_file_metadata,
    write_catalog_export_xlsx,
)
from core.storage.corrections import (
    ACTION_DELETE,
    ACTION_UPDATE,
    ROLE_SENIOR,
    ROLE_SPECIALIST,
    approve_catalog_correction,
    approve_catalog_corrections,
    create_bulk_catalog_corrections,
    create_catalog_correction,
    list_catalog_corrections,
    reject_catalog_correction,
    reject_catalog_corrections,
)
from core.storage.tkp import (
    TkpImportResult,
    import_tkp_catalog_workbook,
    import_tkp_parse_result,
    list_tkp_catalog_page,
    list_tkp_items,
    list_tkp_sources,
)
from core.tkp_folder_ingest import (
    SUPPORTED_SOURCE_SUFFIXES,
    TkpSourceInput,
    parse_tkp_source_workbooks,
)
from core.tkp_ingest import (
    STATUS_OK,
    TkpCatalogParseResult,
    TkpSourceFile,
    tkp_item_has_usable_unit_price,
)
from core.storage.section_mappings import (
    list_manual_section_mappings,
    set_manual_section_mapping_enabled,
    upsert_manual_section_mapping,
)
from core.storage.risk_log import (
    STATUS_OPEN,
    approve_risk,
    get_price_risk,
    list_gesn_exceptions,
    list_price_risks,
)
from core.storage.rules import (
    list_name_exclusion_rules,
    list_task_color_entries,
    list_task_highlight_reasons,
    set_name_exclusion_rule_enabled,
    set_task_color_enabled,
    set_task_highlight_reason_enabled,
    upsert_name_exclusion_rule,
    upsert_task_color_entry,
    upsert_task_highlight_reason,
)
from core.storage.connection import connect, default_database_path, init_database
from core.storage.lsr_learning import save_learning_case
from core.grand_smeta import read_gsfx, GrandSmetaFormatError
from core.excel_io import read_catalog_rows_with_positions
from app.web.workspace import install_workspace_routes
from app.web.rendering import (
    ADMIN_SECTION_SLUGS,
    XLSX_MIME,
    render_admin_approvals,
    render_admin_catalog,
    render_admin_corrections,
    render_admin_gesn_exceptions,
    render_admin_tkp,
    render_admin_tkp_stage_macro,
    render_admin_tkp_stage_rows,
    render_admin_import_detail,
    render_admin_imports,
    render_admin_name_exclusions,
    render_admin_index,
    render_admin_task_colors,
    render_admin_risks,
    render_admin_section,
    render_admin_settings,
    render_admin_sources,
    render_choice,
    render_confirm,
    render_error,
    render_index,
    render_result,
)

MAX_UPLOAD_BYTES = 64 * 1024 * 1024
LEGACY_ZLVL_CATALOG_FILENAME = "РНМЦ_КА_ЖО_ZLVL_V3.xlsx"
VBA_DATE_BASE = date(1899, 12, 30)
_INVALID = object()


@dataclass
class UploadRecord:
    """Files and options stored for one upload token (survives sheet choice
    and the region/coefficient confirmation step)."""

    directory: Path
    catalog_path: Path | None
    estimate_path: Path
    estimate_name: str
    coefficient: float | None = None
    target_region: str | None = None
    use_tkp_analogs: bool = False
    compatible_code_families_enabled: bool = False
    unit_filter_enabled: bool = True
    demontazh_filter_enabled: bool = True
    use_database_catalog: bool = False
    output_path: Path | None = None
    output_name: str = ""
    owner_user_id: int | None = None
    lsr_paths: tuple[Path, ...] = ()
    lsr_names: tuple[str, ...] = ()
    evidence_sheet: str = ""
    evidence_report: EvidenceReport | None = None
    evidence_message: str = ""

    @property
    def lsr_path(self) -> Path | None:
        return self.lsr_paths[0] if self.lsr_paths else None

    @property
    def lsr_name(self) -> str:
        return self.lsr_names[0] if self.lsr_names else ''


@dataclass
class RnmcImportStage:
    """Saved RNMC upload awaiting final import confirmation."""

    archive_path: Path
    original_name: str
    region_override: str
    import_kind: str = "zip"


@dataclass
class TkpImportStage:
    """Original KL files parsed and waiting for explicit DB confirmation."""

    directory: Path
    parsed: TkpCatalogParseResult
    source_paths: dict[str, Path]
    ignored_files: int = 0
    excluded_paths: set[str] = field(default_factory=set)


@dataclass
class AppState:
    """Shared server state (upload stores + working directory)."""

    base_dir: Path
    store: dict[str, UploadRecord] = field(default_factory=dict)
    rnmc_stages: dict[str, RnmcImportStage] = field(default_factory=dict)
    tkp_stages: dict[str, TkpImportStage] = field(default_factory=dict)



def _tkp_source_with_task_override(
    source: TkpSourceFile,
    task_no: str,
) -> TkpSourceFile:
    """Apply a staged task number and clear the matching review reason."""
    normalized = task_no.strip()
    if not normalized or normalized == source.task_no.strip():
        return replace(source, task_no=normalized)

    message = source.parse_message.replace("Task number not found.", "").replace("Task number not found or invalid.", "").strip()
    message = " ".join(message.split())
    status = source.parse_status
    if status == "Needs review" and message in {"Parsed.", "Parsed"}:
        status = STATUS_OK
        message = "Parsed. Task number supplied manually."
    elif "Task number supplied manually." not in message:
        if message and not message.endswith("."):
            message += "."
        message = (message + " Task number supplied manually.").strip()
    return replace(
        source,
        task_no=normalized,
        parse_status=status,
        parse_message=message,
    )


def _sync_bundled_file_log(connection) -> int:
    """Restore missing processed-file names after the legacy catalog exists."""
    if count_catalog_rows(connection) <= 0:
        return 0
    path = Path(__file__).resolve().parents[2] / "data" / "File_Log.xlsx"
    if not path.is_file():
        return 0
    result = sync_legacy_file_log_history(connection, path)
    return result.rows_imported


def create_app(base_dir: str | Path | None = None) -> FastAPI:
    """Build the FastAPI app; `base_dir` holds per-session uploads/outputs."""
    resolved_base = (
        Path(base_dir)
        if base_dir is not None
        else default_database_path().parent / "workspaces"
    )
    resolved_base.mkdir(parents=True, exist_ok=True)

    app = FastAPI(title=PRODUCT_NAME, docs_url=None, redoc_url=None)
    app.state.app_state = AppState(base_dir=resolved_base)
    install_workspace_routes(app)
    install_lsr_learning_routes(app)
    install_grand_routes(
        app, record_type=UploadRecord, preview=_preview,
        db_path=default_database_path, db_available=database_has_catalog,
        access_allowed=_upload_record_access_allowed,
        max_upload_bytes=MAX_UPLOAD_BYTES, xlsx_mime=XLSX_MIME,
    )

    @app.get("/", response_class=HTMLResponse)
    def index() -> HTMLResponse:
        return HTMLResponse(render_index())

    @app.get("/admin", response_class=HTMLResponse)
    def admin_index() -> HTMLResponse:
        return HTMLResponse(render_admin_index())

    @app.get("/admin/imports/{import_id}", response_class=HTMLResponse)
    def admin_import_detail(import_id: int, message: str = "", error: str = "") -> HTMLResponse:
        connection = connect(default_database_path())
        try:
            init_database(connection)
            record = get_imported_file(connection, import_id)
            if record is None:
                return HTMLResponse(
                    render_error(
                        "Импорт не найден",
                        f"Запись imported_files #{import_id} не найдена.",
                    ),
                    status_code=404,
                )
            catalog_rows = list_catalog_items_for_imported_file(connection, import_id)
            row_logs = list_import_row_logs(connection, import_id)
            return HTMLResponse(
                render_admin_import_detail(
                    record,
                    catalog_rows,
                    row_logs,
                    notice=message,
                    error=error,
                )
            )
        finally:
            connection.close()

    @app.post("/admin/imports/update", response_class=HTMLResponse)
    def admin_import_update(
        import_id: int = Form(...),
        region_folder: str = Form(""),
        task_number: str = Form(""),
        lsr_quarter: str = Form(""),
        planned_start: str = Form(""),
        planned_finish: str = Form(""),
        regional_coefficient: str = Form(""),
    ) -> RedirectResponse:
        connection = connect(default_database_path())
        try:
            init_database(connection)
            try:
                changed = update_imported_file_metadata(
                    connection,
                    import_id,
                    region_folder=region_folder,
                    task_number=task_number,
                    lsr_quarter=lsr_quarter,
                    planned_start=planned_start,
                    planned_finish=planned_finish,
                    regional_coefficient=regional_coefficient,
                )
            except Exception as exc:
                return RedirectResponse(
                    f"/admin/imports/{import_id}?error={quote('Не удалось сохранить: ' + str(exc))}",
                    status_code=303,
                )
        finally:
            connection.close()
        message = "Данные импорта обновлены." if changed else "Запись импорта не найдена."
        return RedirectResponse(
            f"/admin/imports/{import_id}?message={quote(message)}",
            status_code=303,
        )

    @app.post("/admin/imports/allow-retry", response_class=HTMLResponse)
    def admin_import_allow_retry(import_id: int = Form(...)) -> RedirectResponse:
        connection = connect(default_database_path())
        try:
            init_database(connection)
            changed = allow_import_retry(connection, import_id)
        finally:
            connection.close()
        if changed:
            message = "Повторная обработка разрешена. Загрузите ZIP еще раз, и этот файл будет обработан снова."
            return RedirectResponse(
                f"/admin/imports/{import_id}?message={quote(message)}",
                status_code=303,
            )
        error = "Retry доступен только для статусов failed и no_data."
        return RedirectResponse(
            f"/admin/imports/{import_id}?error={quote(error)}",
            status_code=303,
        )

    @app.get("/admin/catalog", response_class=HTMLResponse)
    def admin_catalog(
        request: Request,
        message: str = "",
        error: str = "",
        q: str = "",
        source: str = "",
        region: str = "",
        task_id: str = "",
        code: str = "",
        unit: str = "",
        filename: str = "",
        page: int = 1,
        page_size: int = 100,
    ) -> HTMLResponse:
        connection = connect(default_database_path())
        try:
            init_database(connection)
            catalog_page = list_catalog_editor_page(
                connection,
                filters={
                    "q": q,
                    "source": source,
                    "region": region,
                    "task_id": task_id,
                    "code": code,
                    "unit": unit,
                    "filename": filename,
                },
                page=page,
                page_size=page_size,
            )
            return HTMLResponse(
                render_admin_catalog(
                    catalog_page,
                    notice=message,
                    error=error,
                    return_url=_request_path_with_query(request),
                )
            )
        finally:
            connection.close()

    @app.get("/admin/catalog/export")
    def admin_catalog_export(
        q: str = "",
        source: str = "",
        region: str = "",
        task_id: str = "",
        code: str = "",
        unit: str = "",
        filename: str = "",
    ):
        export_path: Path | None = None
        try:
            connection = connect(default_database_path())
            try:
                init_database(connection)
                with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as handle:
                    export_path = Path(handle.name)
                row_count = write_catalog_export_xlsx(
                    connection,
                    export_path,
                    filters={
                        "q": q,
                        "source": source,
                        "region": region,
                        "task_id": task_id,
                        "code": code,
                        "unit": unit,
                        "filename": filename,
                    },
                )
            finally:
                connection.close()
        except Exception as error:  # noqa: BLE001 - surface it instead of a bare 500
            if export_path is not None and export_path.exists():
                export_path.unlink(missing_ok=True)
            print(f"[admin_catalog_export] failed: {error!r}", file=sys.stderr)
            return HTMLResponse(
                render_error(
                    "Экспорт не удался",
                    "Произошла ошибка при выгрузке каталога в Excel. "
                    "Смотрите логи сервера для деталей.",
                    detail=repr(error),
                ),
                status_code=500,
            )

        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        download_name = f"catalog_export_{stamp}_{row_count}rows.xlsx"
        return FileResponse(
            export_path,
            media_type=XLSX_MIME,
            filename=download_name,
            background=BackgroundTask(_delete_temp_file, export_path),
        )

    @app.get("/admin/tkp", response_class=HTMLResponse)
    def admin_tkp(
        message: str = "",
        error: str = "",
        q: str = "",
        task_no: str = "",
        unit: str = "",
        winner: str = "",
        customer: str = "",
        procedure: str = "",
        filename: str = "",
        sort: str = "id",
        direction: str = "desc",
        page: int = 1,
        page_size: int = 100,
    ) -> HTMLResponse:
        connection = connect(default_database_path())
        try:
            init_database(connection)
            sources = list_tkp_sources(connection)
            catalog_page = list_tkp_catalog_page(
                connection,
                filters={
                    "q": q,
                    "task_no": task_no,
                    "unit": unit,
                    "winner": winner,
                    "customer": customer,
                    "procedure": procedure,
                    "filename": filename,
                },
                page=page,
                page_size=page_size,
                sort=sort,
                direction=direction,
            )
            return HTMLResponse(
                render_admin_tkp(
                    sources,
                    catalog_page,
                    notice=message,
                    error=error,
                )
            )
        finally:
            connection.close()

    @app.post("/admin/tkp/shadow", response_class=HTMLResponse)
    def admin_tkp_shadow(
        work_name: str = Form(""),
        unit: str = Form(""),
    ) -> HTMLResponse:
        query_name = work_name.strip()
        query_unit = unit.strip()
        connection = connect(default_database_path())
        try:
            init_database(connection)
            sources = list_tkp_sources(connection)
            catalog_page = list_tkp_catalog_page(connection)
            if not query_name or not query_unit:
                return HTMLResponse(
                    render_admin_tkp(
                        sources,
                        catalog_page,
                        error="Для теневого подбора укажите наименование и единицу.",
                        shadow_query_name=query_name,
                        shadow_query_unit=query_unit,
                    ),
                    status_code=400,
                )
            items = list_tkp_items(connection, limit=100_000)
        finally:
            connection.close()

        index = build_tkp_catalog_index(items)
        models_dir = Path(__file__).resolve().parents[2] / "data" / "models"
        backends, unavailable_models = discover_local_semantic_backends(models_dir)
        comparison = build_shadow_comparison(
            query_name,
            query_unit,
            index,
            semantic_backends=backends,
        )
        comparison = ShadowComparison(
            live_candidates=comparison.live_candidates,
            strict_candidates=comparison.strict_candidates,
            rejected_candidates=comparison.rejected_candidates,
            semantic_models=[
                *comparison.semantic_models,
                *unavailable_models,
            ],
        )
        return HTMLResponse(
            render_admin_tkp(
                sources,
                catalog_page,
                shadow_result=comparison,
                shadow_query_name=query_name,
                shadow_query_unit=query_unit,
            )
        )

    @app.post("/admin/catalog/update-row")
    async def admin_catalog_update_row(request: Request) -> RedirectResponse:
        form = await request.form()
        item_id = int(str(form.get("row_id") or "0"))
        values = _catalog_row_form_values(form, item_id)
        reason = str(form.get(f"correction_reason_{item_id}") or "")
        return_url = _safe_admin_catalog_return_url(str(form.get("return_url") or ""))
        connection = connect(default_database_path())
        try:
            init_database(connection)
            try:
                create_catalog_correction(
                    connection,
                    item_id,
                    values=values,
                    reason=reason,
                    actor="local.specialist",
                    actor_role=ROLE_SPECIALIST,
                )
            except Exception as exc:
                error_text = str(exc)
                if error_text == "Correction reason is required":
                    error_text = "Укажите обязательное обоснование корректировки"
                return RedirectResponse(
                    _append_message(
                        return_url,
                        "error",
                        f"Не удалось отправить корректировку: {error_text}",
                    ),
                    status_code=303,
                )
        finally:
            connection.close()
        return RedirectResponse(
            _append_message(
                return_url,
                "message",
                "Корректировка отправлена на согласование и пока не применена.",
            ),
            status_code=303,
        )

    @app.post("/admin/catalog/delete-row")
    async def admin_catalog_delete_row(request: Request) -> RedirectResponse:
        form = await request.form()
        item_id = int(str(form.get("row_id") or "0"))
        reason = str(form.get(f"correction_reason_{item_id}") or "")
        return_url = _safe_admin_catalog_return_url(str(form.get("return_url") or ""))
        connection = connect(default_database_path())
        try:
            init_database(connection)
            try:
                create_catalog_correction(
                    connection,
                    item_id,
                    values={},
                    reason=reason,
                    actor="local.specialist",
                    actor_role=ROLE_SPECIALIST,
                    action=ACTION_DELETE,
                )
            except Exception as exc:
                error_text = str(exc)
                if error_text == "Correction reason is required":
                    error_text = "Укажите обязательное обоснование удаления"
                return RedirectResponse(
                    _append_message(
                        return_url,
                        "error",
                        f"Не удалось отправить удаление на согласование: {error_text}",
                    ),
                    status_code=303,
                )
        finally:
            connection.close()
        return RedirectResponse(
            _append_message(
                return_url,
                "message",
                "Удаление отправлено на согласование. Строка пока сохранена.",
            ),
            status_code=303,
        )

    @app.post("/admin/catalog/clear")
    async def admin_catalog_clear(request: Request) -> RedirectResponse:
        form = await request.form()
        if str(form.get("confirmation") or "") != "clear_catalog":
            return RedirectResponse(
                "/admin/catalog?error=" + quote("Очистка каталога не подтверждена."),
                status_code=303,
            )
        connection = connect(default_database_path())
        try:
            init_database(connection)
            catalog_count, import_count = clear_catalog_for_rebuild(connection)
        finally:
            connection.close()
        message = (
            f"Каталог очищен: удалено строк {catalog_count}, "
            f"записей журнала импорта {import_count}."
        )
        return RedirectResponse(
            "/admin/catalog?message=" + quote(message),
            status_code=303,
        )

    @app.post("/admin/catalog/bulk")
    async def admin_catalog_bulk_action(request: Request) -> RedirectResponse:
        form = await request.form()
        return_url = _safe_admin_catalog_return_url(str(form.get("return_url") or ""))
        selected_ids = [int(value) for value in form.getlist("selected_ids") if str(value).isdigit()]
        action = str(form.get("bulk_action") or "")
        reason = str(form.get("bulk_reason") or "")
        if not selected_ids:
            return RedirectResponse(
                _append_message(return_url, "error", "Сначала выделите строки каталога."),
                status_code=303,
            )
        connection = connect(default_database_path())
        try:
            init_database(connection)
            try:
                if action == "delete":
                    changed = create_bulk_catalog_corrections(
                        connection,
                        selected_ids,
                        action=ACTION_DELETE,
                        reason=reason,
                        actor="local.specialist",
                        actor_role=ROLE_SPECIALIST,
                    )
                    message = (
                        f"На согласование отправлено удалений: {changed}. "
                        "Строки пока сохранены."
                    )
                elif action == "update":
                    changed = create_bulk_catalog_corrections(
                        connection,
                        selected_ids,
                        action=ACTION_UPDATE,
                        reason=reason,
                        actor="local.specialist",
                        actor_role=ROLE_SPECIALIST,
                        field=str(form.get("bulk_field") or ""),
                        operation=str(form.get("bulk_operation") or ""),
                        value=str(form.get("bulk_value") or ""),
                    )
                    if changed:
                        message = (
                            f"На согласование отправлено групповых корректировок: {changed}. "
                            "Данные пока не изменены."
                        )
                    else:
                        message = (
                            "Новых корректировок не создано: выбранные значения уже "
                            "совпадают с каталогом или по строкам уже есть заявки."
                        )
                else:
                    return RedirectResponse(
                        _append_message(return_url, "error", "Неизвестное групповое действие."),
                        status_code=303,
                    )
            except Exception as exc:
                error_text = str(exc)
                if error_text == "Correction reason is required":
                    error_text = "Укажите обязательное обоснование группового действия"
                return RedirectResponse(
                    _append_message(
                        return_url,
                        "error",
                        f"Не удалось выполнить групповое действие: {error_text}",
                    ),
                    status_code=303,
                )
        finally:
            connection.close()
        return RedirectResponse(_append_message(return_url, "message", message), status_code=303)

    @app.get("/admin/corrections", response_class=HTMLResponse)
    def admin_corrections(
        message: str = "",
        error: str = "",
        status: str = "",
    ) -> HTMLResponse:
        connection = connect(default_database_path())
        try:
            init_database(connection)
            corrections = list_catalog_corrections(connection, status=status)
            return HTMLResponse(
                render_admin_corrections(
                    corrections,
                    status_filter=status,
                    notice=message,
                    error=error,
                )
            )
        finally:
            connection.close()

    @app.post("/admin/corrections/approve")
    def admin_correction_approve(
        correction_id: int = Form(...),
        comment: str = Form(""),
    ) -> RedirectResponse:
        connection = connect(default_database_path())
        try:
            init_database(connection)
            try:
                approve_catalog_correction(
                    connection,
                    correction_id,
                    actor="local.senior",
                    actor_role=ROLE_SENIOR,
                    comment=comment,
                )
            except Exception as exc:
                return RedirectResponse(
                    "/admin/corrections?error="
                    + quote(f"Не удалось согласовать корректировку: {exc}"),
                    status_code=303,
                )
        finally:
            connection.close()
        return RedirectResponse(
            "/admin/corrections?message="
            + quote("Корректировка согласована и применена к базе."),
            status_code=303,
        )

    @app.post("/admin/corrections/reject")
    def admin_correction_reject(
        correction_id: int = Form(...),
        comment: str = Form(""),
    ) -> RedirectResponse:
        connection = connect(default_database_path())
        try:
            init_database(connection)
            try:
                reject_catalog_correction(
                    connection,
                    correction_id,
                    actor="local.senior",
                    actor_role=ROLE_SENIOR,
                    comment=comment,
                )
            except Exception as exc:
                error_text = str(exc)
                if error_text == "Rejection comment is required":
                    error_text = "Для отклонения корректировки укажите комментарий"
                return RedirectResponse(
                    "/admin/corrections?error="
                    + quote(f"Не удалось отклонить корректировку: {error_text}"),
                    status_code=303,
                )
        finally:
            connection.close()
        return RedirectResponse(
            "/admin/corrections?message=" + quote("Корректировка отклонена."),
            status_code=303,
        )

    @app.post("/admin/corrections/bulk-approve")
    async def admin_corrections_bulk_approve(request: Request) -> RedirectResponse:
        form = await request.form()
        correction_ids = _form_positive_ids(form, "correction_ids")
        if not correction_ids:
            return RedirectResponse(
                "/admin/corrections?error=" + quote("Сначала выберите заявки."),
                status_code=303,
            )
        comment = str(form.get("comment") or "")
        connection = connect(default_database_path())
        try:
            init_database(connection)
            try:
                approved = approve_catalog_corrections(
                    connection,
                    correction_ids,
                    actor="local.senior",
                    actor_role=ROLE_SENIOR,
                    comment=comment,
                )
            except Exception as exc:
                return RedirectResponse(
                    "/admin/corrections?error="
                    + quote(f"Не удалось массово согласовать корректировки: {exc}"),
                    status_code=303,
                )
        finally:
            connection.close()
        message = (
            f"Согласовано и применено заявок: {approved}."
            if approved
            else "Среди выбранных заявок уже нет ожидающих согласования."
        )
        return RedirectResponse(
            "/admin/corrections?message=" + quote(message),
            status_code=303,
        )

    @app.post("/admin/corrections/bulk-reject")
    async def admin_corrections_bulk_reject(request: Request) -> RedirectResponse:
        form = await request.form()
        correction_ids = _form_positive_ids(form, "correction_ids")
        if not correction_ids:
            return RedirectResponse(
                "/admin/corrections?error=" + quote("Сначала выберите заявки."),
                status_code=303,
            )
        comment = str(form.get("comment") or "")
        connection = connect(default_database_path())
        try:
            init_database(connection)
            try:
                rejected = reject_catalog_corrections(
                    connection,
                    correction_ids,
                    actor="local.senior",
                    actor_role=ROLE_SENIOR,
                    comment=comment,
                )
            except Exception as exc:
                error_text = str(exc)
                if error_text == "Rejection comment is required":
                    error_text = "Для массового отклонения укажите комментарий"
                return RedirectResponse(
                    "/admin/corrections?error="
                    + quote(f"Не удалось массово отклонить корректировки: {error_text}"),
                    status_code=303,
                )
        finally:
            connection.close()
        message = (
            f"Отклонено заявок: {rejected}."
            if rejected
            else "Среди выбранных заявок уже нет ожидающих согласования."
        )
        return RedirectResponse(
            "/admin/corrections?message=" + quote(message),
            status_code=303,
        )

    @app.get("/admin/{section_slug}", response_class=HTMLResponse)
    def admin_section(section_slug: str, message: str = "", status: str = "") -> HTMLResponse:
        if section_slug not in ADMIN_SECTION_SLUGS:
            return HTMLResponse(
                render_error(
                    "\u0420\u0430\u0437\u0434\u0435\u043b \u0430\u0434\u043c\u0438\u043d\u043a\u0438 \u043d\u0435 \u043d\u0430\u0439\u0434\u0435\u043d",
                    f"\u041d\u0435\u0438\u0437\u0432\u0435\u0441\u0442\u043d\u044b\u0439 \u0440\u0430\u0437\u0434\u0435\u043b: {section_slug}",
                ),
                status_code=404,
            )

        connection = connect(default_database_path())
        try:
            init_database(connection)
            if section_slug == "sources":
                sources = list_catalog_sources(connection)
                return HTMLResponse(render_admin_sources(sources))
            if section_slug == "imports":
                _sync_bundled_file_log(connection)
                imports = list_imported_files(connection, status=status)
                return HTMLResponse(
                    render_admin_imports(
                        imports,
                        notice=message,
                        status_filter=status,
                    )
                )
            if section_slug == "risks":
                risks = list_price_risks(connection)
                return HTMLResponse(render_admin_risks(risks))
            if section_slug == "gesn-exceptions":
                exceptions = list_gesn_exceptions(connection)
                return HTMLResponse(render_admin_gesn_exceptions(exceptions))
            if section_slug == "approvals":
                risks = list_price_risks(connection, status="open")
                return HTMLResponse(render_admin_approvals(risks))
            if section_slug == "task-colors":
                entries = list_task_color_entries(connection)
                reasons = list_task_highlight_reasons(connection)
                return HTMLResponse(render_admin_task_colors(entries, reasons))
            if section_slug == "name-exclusions":
                rules = list_name_exclusion_rules(connection)
                return HTMLResponse(render_admin_name_exclusions(rules))
            if section_slug == "settings":
                settings_rows = _admin_settings_rows(connection)
                catalog_rows = connection.execute("SELECT COUNT(*) AS count FROM catalog_items").fetchone()["count"]
                section_mappings = list_manual_section_mappings(connection)
                return HTMLResponse(
                    render_admin_settings(
                        settings_rows,
                        catalog_rows=catalog_rows,
                        section_mappings=section_mappings,
                        notice=message,
                    )
                )
        finally:
            connection.close()

        return HTMLResponse(render_admin_section(section_slug))


    @app.post("/admin/imports/rnmc-dry-run", response_class=HTMLResponse)
    async def admin_imports_rnmc_dry_run(
        rnmc_zip: UploadFile = File(...),
        region_override: str = Form(""),
    ):
        raw_name = rnmc_zip.filename or ""
        if _safe_name(raw_name) == "":
            connection = connect(default_database_path())
            try:
                init_database(connection)
                imports = list_imported_files(connection)
                return HTMLResponse(
                    render_admin_imports(
                        imports,
                        error="ZIP-архив РНМЦ не выбран.",
                    ),
                    status_code=400,
                )
            finally:
                connection.close()

        upload_dir = app.state.app_state.base_dir / "admin_imports"
        upload_dir.mkdir(parents=True, exist_ok=True)
        saved_path = _save(
            upload_dir,
            f"rnmc_dry_run_{uuid.uuid4().hex}.zip",
            await rnmc_zip.read(),
        )
        connection = connect(default_database_path())
        try:
            init_database(connection)
            imports = list_imported_files(connection)
            try:
                dry_run_result = analyze_rnmc_zip_dry_run(
                    connection,
                    str(saved_path),
                    region_override=region_override,
                )
            except ValueError as exc:
                return HTMLResponse(
                    render_admin_imports(
                        imports,
                        error=f"Не удалось проверить ZIP: {exc}",
                    ),
                    status_code=400,
                )
            return HTMLResponse(
                render_admin_imports(
                    imports,
                    notice="ZIP проверен без записи в каталог.",
                    dry_run_result=dry_run_result,
                )
            )
        finally:
            connection.close()


    @app.post("/admin/imports/rnmc-log", response_class=HTMLResponse)
    async def admin_imports_rnmc_log(
        rnmc_zip: UploadFile = File(...),
        region_override: str = Form(""),
    ):
        raw_name = rnmc_zip.filename or ""
        if _safe_name(raw_name) == "":
            connection = connect(default_database_path())
            try:
                init_database(connection)
                imports = list_imported_files(connection)
                return HTMLResponse(
                    render_admin_imports(
                        imports,
                        error="ZIP-архив РНМЦ не выбран.",
                    ),
                    status_code=400,
                )
            finally:
                connection.close()

        upload_dir = app.state.app_state.base_dir / "admin_imports"
        upload_dir.mkdir(parents=True, exist_ok=True)
        saved_path = _save(
            upload_dir,
            f"rnmc_log_{uuid.uuid4().hex}.zip",
            await rnmc_zip.read(),
        )
        connection = connect(default_database_path())
        try:
            init_database(connection)
            try:
                result = commit_rnmc_zip_import_log(
                    connection,
                    str(saved_path),
                    region_override=region_override,
                )
            except ValueError as exc:
                imports = list_imported_files(connection)
                return HTMLResponse(
                    render_admin_imports(
                        imports,
                        error=f"Не удалось зафиксировать ZIP: {exc}",
                    ),
                    status_code=400,
                )
            imports = list_imported_files(connection)
            message = (
                "ZIP зафиксирован в журнале без записи строк в каталог: "
                f"pending {result.pending_recorded}, "
                f"skipped {result.skipped_recorded}, "
                f"duplicate_name {result.duplicates_recorded}, "
                f"существующие записи сохранены {result.existing_records_kept}."
            )
            return HTMLResponse(
                render_admin_imports(
                    imports,
                    notice=message,
                    dry_run_result=result.dry_run,
                )
            )
        finally:
            connection.close()


    @app.post("/admin/imports/rnmc-row-preview", response_class=HTMLResponse)
    async def admin_imports_rnmc_row_preview(
        rnmc_zip: UploadFile = File(...),
        region_override: str = Form(""),
    ):
        raw_name = rnmc_zip.filename or ""
        if _safe_name(raw_name) == "":
            connection = connect(default_database_path())
            try:
                init_database(connection)
                imports = list_imported_files(connection)
                return HTMLResponse(
                    render_admin_imports(
                        imports,
                        error="ZIP-архив РНМЦ не выбран.",
                    ),
                    status_code=400,
                )
            finally:
                connection.close()

        upload_dir = app.state.app_state.base_dir / "admin_imports"
        upload_dir.mkdir(parents=True, exist_ok=True)
        stage_token = uuid.uuid4().hex
        saved_path = _save(
            upload_dir,
            f"rnmc_stage_{stage_token}.zip",
            await rnmc_zip.read(),
        )
        app.state.app_state.rnmc_stages[stage_token] = RnmcImportStage(
            archive_path=saved_path,
            original_name=_safe_name(raw_name),
            region_override=region_override,
        )
        connection = connect(default_database_path())
        try:
            init_database(connection)
            _sync_bundled_file_log(connection)
            imports = list_imported_files(connection)
            try:
                row_preview_result = analyze_rnmc_zip_row_preview(
                    connection,
                    str(saved_path),
                    region_override=region_override,
                )
            except ValueError as exc:
                return HTMLResponse(
                    render_admin_imports(
                        imports,
                        error=f"Не удалось разобрать ZIP: {exc}",
                    ),
                    status_code=400,
                )
            return HTMLResponse(
                render_admin_imports(
                    imports,
                    notice="ZIP проверен. Просмотрите данные и подтвердите сохранение.",
                    row_preview_result=row_preview_result,
                    stage_token=stage_token,
                    stage_filename=_safe_name(raw_name),
                )
            )
        finally:
            connection.close()


    @app.post("/admin/imports/rnmc-file-preview", response_class=HTMLResponse)
    async def admin_imports_rnmc_file_preview(
        rnmc_file: UploadFile = File(...),
        region_override: str = Form(""),
    ):
        raw_name = _safe_name(rnmc_file.filename or "")
        suffix = Path(raw_name).suffix.lower()
        if raw_name == "" or suffix not in {".xlsx", ".xlsm"}:
            connection = connect(default_database_path())
            try:
                init_database(connection)
                imports = list_imported_files(connection)
                return HTMLResponse(
                    render_admin_imports(
                        imports,
                        error="Выберите Excel-файл РНМЦ в формате .xlsx или .xlsm.",
                    ),
                    status_code=400,
                )
            finally:
                connection.close()

        upload_dir = app.state.app_state.base_dir / "admin_imports"
        upload_dir.mkdir(parents=True, exist_ok=True)
        stage_token = uuid.uuid4().hex
        data = await rnmc_file.read()
        is_legacy_catalog = raw_name.casefold() == LEGACY_ZLVL_CATALOG_FILENAME.casefold()

        legacy_catalog_preview = None
        if is_legacy_catalog:
            saved_path = _save(upload_dir, f"rnmc_stage_{stage_token}{suffix}", data)
            import_kind = "legacy_catalog"
            row_preview_result = None
            try:
                positioned_rows = read_catalog_rows_with_positions(saved_path)
            except (ValueError, OSError) as exc:
                saved_path.unlink(missing_ok=True)
                connection = connect(default_database_path())
                try:
                    init_database(connection)
                    imports = list_imported_files(connection)
                    return HTMLResponse(
                        render_admin_imports(
                            imports,
                            error=f"Не удалось разобрать каталог: {exc}",
                        ),
                        status_code=400,
                    )
                finally:
                    connection.close()
            legacy_catalog_preview = {
                "total_rows": len(positioned_rows),
                "rows": positioned_rows[:30],
            }
            notice = (
                "Распознан старый ZLVL-каталог. Проверьте строки и подтвердите полную загрузку."
            )
        else:
            saved_path = upload_dir / f"rnmc_stage_{stage_token}.zip"
            with ZipFile(saved_path, "w", ZIP_DEFLATED) as archive:
                archive.writestr(raw_name, data)
            import_kind = "single_rnmc"
            connection = connect(default_database_path())
            try:
                init_database(connection)
                _sync_bundled_file_log(connection)
                imports = list_imported_files(connection)
                try:
                    row_preview_result = analyze_rnmc_zip_row_preview(
                        connection, str(saved_path), region_override=region_override
                    )
                except ValueError as exc:
                    saved_path.unlink(missing_ok=True)
                    return HTMLResponse(
                        render_admin_imports(
                            imports,
                            error=f"Не удалось разобрать Excel-файл: {exc}",
                        ),
                        status_code=400,
                    )
            finally:
                connection.close()
            notice = "Excel-файл проверен как новая РНМЦ. Просмотрите данные и подтвердите сохранение."

        app.state.app_state.rnmc_stages[stage_token] = RnmcImportStage(
            archive_path=saved_path,
            original_name=raw_name,
            region_override=region_override,
            import_kind=import_kind,
        )
        connection = connect(default_database_path())
        try:
            init_database(connection)
            imports = list_imported_files(connection)
            return HTMLResponse(
                render_admin_imports(
                    imports,
                    notice=notice,
                    row_preview_result=row_preview_result,
                    stage_token=stage_token,
                    stage_filename=raw_name,
                    stage_mode=import_kind,
                    legacy_catalog_preview=legacy_catalog_preview,
                )
            )
        finally:
            connection.close()


    @app.post("/admin/imports/rnmc-stage-commit", response_class=HTMLResponse)
    async def admin_imports_rnmc_stage_commit(
        request: Request,
        stage_token: str = Form(...),
    ):
        form = await request.form()
        coefficient_overrides, coefficient_error = _parse_coefficient_overrides(form)
        if coefficient_error:
            connection = connect(default_database_path())
            try:
                init_database(connection)
                imports = list_imported_files(connection)
                return HTMLResponse(
                    render_admin_imports(imports, error=coefficient_error),
                    status_code=400,
                )
            finally:
                connection.close()
        excluded_file_keys, excluded_rows_by_file, exclusion_error = (
            _parse_import_exclusions(form)
        )
        if exclusion_error:
            connection = connect(default_database_path())
            try:
                init_database(connection)
                imports = list_imported_files(connection)
                return HTMLResponse(
                    render_admin_imports(imports, error=exclusion_error),
                    status_code=400,
                )
            finally:
                connection.close()
        stage = app.state.app_state.rnmc_stages.get(stage_token)
        if stage is None or not stage.archive_path.exists():
            connection = connect(default_database_path())
            try:
                init_database(connection)
                imports = list_imported_files(connection)
                return HTMLResponse(
                    render_admin_imports(imports, error="Предпросмотр устарел. Выберите ZIP повторно."),
                    status_code=400,
                )
            finally:
                connection.close()

        connection = connect(default_database_path())
        try:
            init_database(connection)
            try:
                if stage.import_kind == "legacy_catalog":
                    legacy_result = import_catalog_from_excel(
                        connection, stage.archive_path, source_name="main", replace=True
                    )
                    result = None
                    message = (
                        f"{stage.original_name} загружен как полный ZLVL-каталог: "
                        f"добавлено {legacy_result.rows_imported}, "
                        f"пропущено {legacy_result.rows_skipped}."
                    )
                else:
                    result = import_rnmc_zip_catalog_rows(
                        connection,
                        str(stage.archive_path),
                        region_override=stage.region_override,
                        coefficient_overrides=coefficient_overrides,
                        excluded_file_keys=excluded_file_keys,
                        excluded_rows_by_file=excluded_rows_by_file,
                    )
                    message = (
                        f"{stage.original_name} импортирован: добавлено {result.rows_imported_total}, "
                        f"исключено пользователем {result.rows_excluded_total}, "
                        f"отклонено {result.rows_rejected_total}, пропущено {result.skipped_count}, "
                        f"дубликатов {result.duplicate_name_count}, ошибок {result.failed_count}."
                    )
            except (ValueError, OSError) as exc:
                imports = list_imported_files(connection)
                return HTMLResponse(
                    render_admin_imports(imports, error=f"Не удалось импортировать файл: {exc}"),
                    status_code=400,
                )
            imports = list_imported_files(connection)
            return HTMLResponse(render_admin_imports(
                imports, notice=message, catalog_import_result=result
            ))
        finally:
            connection.close()
            app.state.app_state.rnmc_stages.pop(stage_token, None)
            try:
                stage.archive_path.unlink(missing_ok=True)
            except OSError:
                pass


    @app.post("/admin/imports/rnmc-import", response_class=HTMLResponse)
    async def admin_imports_rnmc_import(
        rnmc_zip: UploadFile = File(...),
        region_override: str = Form(""),
    ):
        raw_name = rnmc_zip.filename or ""
        if _safe_name(raw_name) == "":
            connection = connect(default_database_path())
            try:
                init_database(connection)
                imports = list_imported_files(connection)
                return HTMLResponse(
                    render_admin_imports(
                        imports,
                        error="ZIP-архив РНМЦ не выбран.",
                    ),
                    status_code=400,
                )
            finally:
                connection.close()

        upload_dir = app.state.app_state.base_dir / "admin_imports"
        upload_dir.mkdir(parents=True, exist_ok=True)
        saved_path = _save(
            upload_dir,
            f"rnmc_import_{uuid.uuid4().hex}.zip",
            await rnmc_zip.read(),
        )
        connection = connect(default_database_path())
        try:
            init_database(connection)
            try:
                catalog_import_result = import_rnmc_zip_catalog_rows(
                    connection,
                    str(saved_path),
                    region_override=region_override,
                )
            except ValueError as exc:
                imports = list_imported_files(connection)
                return HTMLResponse(
                    render_admin_imports(
                        imports,
                        error=f"Не удалось импортировать ZIP: {exc}",
                    ),
                    status_code=400,
                )
            imports = list_imported_files(connection)
            message = (
                "ZIP импортирован в каталог: "
                f"строк добавлено {catalog_import_result.rows_imported_total}, "
                f"отклонено {catalog_import_result.rows_rejected_total}, "
                f"успешных файлов {catalog_import_result.success_count}, "
                f"без данных {catalog_import_result.no_data_count}, "
                f"пропущено {catalog_import_result.skipped_count}, "
                f"дубликатов {catalog_import_result.duplicate_name_count}, "
                f"ошибок {catalog_import_result.failed_count}."
            )
            return HTMLResponse(
                render_admin_imports(
                    imports,
                    notice=message,
                    catalog_import_result=catalog_import_result,
                )
            )
        finally:
            connection.close()


    @app.post("/admin/imports/file-log", response_class=HTMLResponse)
    async def admin_import_file_log(file_log: UploadFile = File(...)):
        raw_name = file_log.filename or ""
        if _safe_name(raw_name) == "":
            connection = connect(default_database_path())
            try:
                init_database(connection)
                imports = list_imported_files(connection)
                return HTMLResponse(
                    render_admin_imports(
                        imports,
                        error="Файл File_Log.xlsx не выбран.",
                    ),
                    status_code=400,
                )
            finally:
                connection.close()

        upload_dir = app.state.app_state.base_dir / "admin_imports"
        upload_dir.mkdir(parents=True, exist_ok=True)
        saved_path = _save(
            upload_dir,
            f"file_log_{uuid.uuid4().hex}{Path(_safe_name(raw_name)).suffix or '.xlsx'}",
            await file_log.read(),
        )
        connection = connect(default_database_path())
        try:
            init_database(connection)
            try:
                result = import_legacy_file_log(connection, saved_path)
            except Exception as exc:
                imports = list_imported_files(connection)
                return HTMLResponse(
                    render_admin_imports(
                        imports,
                        error=f"Не удалось импортировать File_Log.xlsx: {exc}",
                    ),
                    status_code=400,
                )
        finally:
            connection.close()
        message = (
            f"File_Log.xlsx импортирован: {result.rows_imported} записей, "
            f"дубликатов имен: {result.duplicates}."
        )
        return RedirectResponse(f"/admin/imports?message={quote(message)}", status_code=303)

    @app.post("/admin/tkp/import", response_class=HTMLResponse)
    async def admin_tkp_import(tkp_catalog: UploadFile = File(...)):
        raw_name = tkp_catalog.filename or ""
        if _safe_name(raw_name) == "":
            connection = connect(default_database_path())
            try:
                init_database(connection)
                sources = list_tkp_sources(connection)
                catalog_page = list_tkp_catalog_page(connection)
                return HTMLResponse(
                    render_admin_tkp(
                        sources,
                        catalog_page,
                        error="Файл каталога ТКП не выбран.",
                    ),
                    status_code=400,
                )
            finally:
                connection.close()

        upload_dir = app.state.app_state.base_dir / "admin_tkp"
        upload_dir.mkdir(parents=True, exist_ok=True)
        saved_path = _save(
            upload_dir,
            f"tkp_{uuid.uuid4().hex}{Path(_safe_name(raw_name)).suffix or '.xlsm'}",
            await tkp_catalog.read(),
        )
        connection = connect(default_database_path())
        try:
            init_database(connection)
            try:
                result: TkpImportResult = import_tkp_catalog_workbook(connection, saved_path)
            except Exception as exc:
                sources = list_tkp_sources(connection)
                catalog_page = list_tkp_catalog_page(connection)
                return HTMLResponse(
                    render_admin_tkp(
                        sources,
                        catalog_page,
                        error=f"Не удалось импортировать каталог ТКП: {exc}",
                    ),
                    status_code=400,
                )
        finally:
            connection.close()
        message = (
            f"Каталог ТКП обработан: файлов увидено {result.files_seen}, "
            f"новых {result.files_imported}, обновлено {result.files_updated}, "
            f"без изменений {result.files_skipped}. Всего позиций в базе: "
            f"{result.items_imported}."
        )
        return RedirectResponse(f"/admin/tkp?message={quote(message)}", status_code=303)

    @app.post("/admin/tkp/import-folder", response_class=HTMLResponse)
    async def admin_tkp_import_folder(
        tkp_files: list[UploadFile] | None = File(None),
    ):
        uploads = list(tkp_files or [])
        if not uploads:
            return RedirectResponse(
                f"/admin/tkp?error={quote('Папка с ТКП не выбрана.')}",
                status_code=303,
            )

        upload_dir = app.state.app_state.base_dir / "admin_tkp"
        upload_dir.mkdir(parents=True, exist_ok=True)
        stage_id = uuid.uuid4().hex
        stage_dir = upload_dir / f"stage_{stage_id}"
        stage_dir.mkdir(parents=True, exist_ok=False)
        source_inputs: list[TkpSourceInput] = []
        source_paths: dict[str, Path] = {}
        ignored_files = 0
        file_names: set[str] = set()
        duplicates: set[str] = set()

        for index, upload in enumerate(uploads):
            raw_name = (upload.filename or "").replace("\\", "/")
            file_name = _safe_name(raw_name)
            suffix = Path(file_name).suffix.casefold()
            if (
                file_name == ""
                or file_name.startswith("~$")
                or suffix not in SUPPORTED_SOURCE_SUFFIXES
            ):
                ignored_files += 1
                continue
            normalized_name = file_name.casefold()
            if normalized_name in file_names:
                duplicates.add(file_name)
                continue
            file_names.add(normalized_name)
            content = await upload.read()
            if len(content) > MAX_UPLOAD_BYTES:
                shutil.rmtree(stage_dir, ignore_errors=True)
                return RedirectResponse(
                    f"/admin/tkp?error={quote(f'Файл {file_name} превышает лимит 64 МБ.')}",
                    status_code=303,
                )
            display_path = raw_name or file_name
            saved_path = _save(
                stage_dir,
                f"{index:05d}_{uuid.uuid4().hex}_{file_name}",
                content,
            )
            source_inputs.append(
                TkpSourceInput(
                    path=saved_path,
                    display_path=display_path,
                )
            )
            source_paths[display_path] = saved_path

        if duplicates:
            shutil.rmtree(stage_dir, ignore_errors=True)
            duplicate_list = ", ".join(sorted(duplicates))
            return RedirectResponse(
                f"/admin/tkp?error={quote('В выбранной папке повторяются имена файлов: ' + duplicate_list)}",
                status_code=303,
            )
        if not source_inputs:
            shutil.rmtree(stage_dir, ignore_errors=True)
            return RedirectResponse(
                f"/admin/tkp?error={quote('В папке нет поддерживаемых файлов .xlsx или .xlsm.')}",
                status_code=303,
            )

        parsed = await run_in_threadpool(
            parse_tkp_source_workbooks,
            source_inputs,
        )
        app.state.app_state.tkp_stages[stage_id] = TkpImportStage(
            directory=stage_dir,
            parsed=parsed,
            source_paths=source_paths,
            ignored_files=ignored_files,
        )
        return RedirectResponse(
            f"/admin/tkp/stage/{stage_id}",
            status_code=303,
        )

    @app.get("/admin/tkp/stage/{stage_id}", response_class=HTMLResponse)
    def admin_tkp_stage_macro(stage_id: str, error: str = "") -> HTMLResponse:
        stage = app.state.app_state.tkp_stages.get(stage_id)
        if stage is None:
            return HTMLResponse(
                render_error(
                    "Предпросмотр ТКП не найден",
                    "Сессия предпросмотра завершена или сервер был перезапущен. Загрузите папку повторно.",
                ),
                status_code=404,
            )
        return HTMLResponse(
            render_admin_tkp_stage_macro(
                stage_id,
                stage.parsed,
                ignored_files=stage.ignored_files,
                excluded_paths=stage.excluded_paths,
                error=error,
            )
        )

    @app.get("/admin/tkp/stage/{stage_id}/rows", response_class=HTMLResponse)
    def admin_tkp_stage_rows(stage_id: str, show: str = "all") -> HTMLResponse:
        stage = app.state.app_state.tkp_stages.get(stage_id)
        if stage is None:
            return HTMLResponse(
                render_error(
                    "Предпросмотр ТКП не найден",
                    "Сессия предпросмотра завершена или сервер был перезапущен. Загрузите папку повторно.",
                ),
                status_code=404,
            )
        return HTMLResponse(
            render_admin_tkp_stage_rows(
                stage_id,
                stage.parsed,
                show=show,
                excluded_paths=stage.excluded_paths,
            )
        )

    @app.get("/admin/tkp/stage/{stage_id}/file/{file_index}")
    def admin_tkp_stage_file(stage_id: str, file_index: int):
        stage = app.state.app_state.tkp_stages.get(stage_id)
        if stage is None or file_index < 0 or file_index >= len(stage.parsed.files):
            return HTMLResponse(
                render_error(
                    "Исходный файл ТКП не найден",
                    "Файл отсутствует в текущем предпросмотре.",
                ),
                status_code=404,
            )
        source = stage.parsed.files[file_index]
        source_path = stage.source_paths.get(source.file_path)
        if source_path is None or not source_path.is_file():
            return HTMLResponse(
                render_error(
                    "Исходный файл ТКП не найден",
                    "Временная копия исходного файла уже недоступна.",
                ),
                status_code=404,
            )
        media_type = (
            "application/vnd.ms-excel.sheet.macroEnabled.12"
            if source_path.suffix.casefold() == ".xlsm"
            else XLSX_MIME
        )
        return FileResponse(
            source_path,
            media_type=media_type,
            filename=source.file_name,
        )

    @app.post("/admin/tkp/stage/{stage_id}/commit", response_class=HTMLResponse)
    async def admin_tkp_stage_commit(stage_id: str, request: Request):
        stage = app.state.app_state.tkp_stages.get(stage_id)
        if stage is None:
            return HTMLResponse(
                render_error(
                    "Предпросмотр ТКП не найден",
                    "Сессия предпросмотра завершена или сервер был перезапущен. Загрузите папку повторно.",
                ),
                status_code=404,
            )

        form = await request.form()
        task_overrides: dict[str, str] = {}
        excluded_paths: set[str] = set()
        missing_task_files: list[str] = []
        usable_paths = {
            item.file_path
            for item in stage.parsed.items
            if tkp_item_has_usable_unit_price(item)
        }
        for index, source in enumerate(stage.parsed.files):
            task_no_raw = str(form.get(f"task_no__{index}") or source.task_no).strip()
            task_no = normalize_single_task_number(task_no_raw)
            task_overrides[source.file_path] = task_no
            if form.get(f"exclude__{index}") is not None:
                excluded_paths.add(source.file_path)
                continue
            if (
                source.parse_status != "Skipped"
                and source.file_path in usable_paths
                and not task_no
            ):
                missing_task_files.append(source.file_name)

        staged_files = [
            _tkp_source_with_task_override(
                source,
                task_overrides.get(source.file_path, source.task_no),
            )
            for source in stage.parsed.files
        ]
        staged_items = [
            replace(
                item,
                task_no=task_overrides.get(item.file_path, item.task_no).strip(),
            )
            for item in stage.parsed.items
        ]
        stage.parsed = replace(
            stage.parsed,
            files=staged_files,
            items=staged_items,
        )
        stage.excluded_paths = excluded_paths

        if missing_task_files:
            return HTMLResponse(
                render_admin_tkp_stage_macro(
                    stage_id,
                    stage.parsed,
                    ignored_files=stage.ignored_files,
                    excluded_paths=stage.excluded_paths,
                    error=(
                        "Номер задачи обязателен перед записью в БД. "
                        "Заполните его для файлов: "
                        + ", ".join(missing_task_files)
                    ),
                ),
                status_code=400,
            )

        prepared_files = [
            source
            for source in staged_files
            if source.file_path not in excluded_paths
        ]
        prepared_items = [
            item
            for item in staged_items
            if item.file_path not in excluded_paths
        ]
        prepared = replace(
            stage.parsed,
            files=prepared_files,
            items=prepared_items,
        )

        accepted_rows = sum(
            tkp_item_has_usable_unit_price(item) and bool(item.task_no.strip())
            for item in prepared_items
        )
        rejected_price_rows = sum(
            not tkp_item_has_usable_unit_price(item)
            for item in prepared_items
        )
        needs_review = sum(
            source.parse_status == "Needs review"
            for source in prepared_files
        )
        not_kl = sum(
            source.parse_status == "Skipped"
            for source in prepared_files
        )
        manually_excluded = len(excluded_paths)

        connection = connect(default_database_path())
        try:
            init_database(connection)
            result = import_tkp_parse_result(connection, prepared)
        finally:
            connection.close()

        app.state.app_state.tkp_stages.pop(stage_id, None)
        shutil.rmtree(stage.directory, ignore_errors=True)
        message = (
            f"ТКП подтверждены: файлов {result.files_seen}, "
            f"новых {result.files_imported}, обновлено {result.files_updated}, "
            f"без изменений {result.files_skipped}, требуют проверки "
            f"{needs_review}, не распознаны как КЛ {not_kl}, "
            f"исключено вручную {manually_excluded}, "
            f"проигнорировано файлов {stage.ignored_files}, "
            f"допущено строк {accepted_rows}, без обеих цен отклонено "
            f"{rejected_price_rows}. Всего позиций в базе: {result.items_imported}."
        )
        return RedirectResponse(
            f"/admin/tkp?message={quote(message)}",
            status_code=303,
        )

    @app.post("/admin/tkp/stage/{stage_id}/cancel")
    def admin_tkp_stage_cancel(stage_id: str) -> RedirectResponse:
        stage = app.state.app_state.tkp_stages.pop(stage_id, None)
        if stage is not None:
            shutil.rmtree(stage.directory, ignore_errors=True)
        return RedirectResponse(
            f"/admin/tkp?message={quote('Предпросмотр ТКП отменён. База не изменена.')}",
            status_code=303,
        )

    @app.post("/admin/approvals/approve", response_class=HTMLResponse)
    def admin_approval_approve(exception_key: str = Form("")):
        normalized_key = exception_key.strip()
        connection = connect(default_database_path())
        try:
            init_database(connection)
            risk = get_price_risk(
                connection,
                exception_key=normalized_key,
                status=STATUS_OPEN,
            )
            if risk is None:
                open_risks = list_price_risks(connection, status=STATUS_OPEN)
                return HTMLResponse(
                    render_admin_approvals(
                        open_risks,
                        error="Открытый риск для одобрения не найден.",
                    ),
                    status_code=404,
                )
            if risk.min_price is None or risk.max_price is None:
                open_risks = list_price_risks(connection, status=STATUS_OPEN)
                return HTMLResponse(
                    render_admin_approvals(
                        open_risks,
                        error="У риска нет min/max цен для одобрения диапазона.",
                    ),
                    status_code=400,
                )
            approve_risk(
                connection,
                normalized_key,
                proposed_min=risk.min_price,
                proposed_max=risk.max_price,
                proposed_date_serial=_today_vba_date_serial(),
            )
        finally:
            connection.close()
        return RedirectResponse("/admin/approvals", status_code=303)


    @app.post("/admin/name-exclusions/add", response_class=HTMLResponse)
    def admin_name_exclusion_add(
        scope: str = Form(""),
        match_mode: str = Form(""),
        pattern: str = Form(""),
        rule_group: str = Form(""),
        comment: str = Form(""),
    ):
        connection = connect(default_database_path())
        try:
            init_database(connection)
            try:
                upsert_name_exclusion_rule(
                    connection,
                    scope=scope,
                    match_mode=match_mode,
                    pattern=pattern,
                    rule_group=rule_group,
                    comment=comment,
                    enabled=True,
                )
            except ValueError as error:
                rules = list_name_exclusion_rules(connection)
                return HTMLResponse(
                    render_admin_name_exclusions(
                        rules,
                        error=_name_exclusion_error_message(error),
                    ),
                    status_code=400,
                )
        finally:
            connection.close()
        return RedirectResponse("/admin/name-exclusions", status_code=303)

    @app.post("/admin/name-exclusions/toggle", response_class=HTMLResponse)
    def admin_name_exclusion_toggle(
        scope: str = Form(""),
        match_mode: str = Form(""),
        pattern: str = Form(""),
        enabled: str = Form("0"),
    ):
        connection = connect(default_database_path())
        try:
            init_database(connection)
            try:
                changed = set_name_exclusion_rule_enabled(
                    connection,
                    scope=scope,
                    match_mode=match_mode,
                    pattern=pattern,
                    enabled=enabled == "1",
                )
            except ValueError as error:
                rules = list_name_exclusion_rules(connection)
                return HTMLResponse(
                    render_admin_name_exclusions(
                        rules,
                        error=_name_exclusion_error_message(error),
                    ),
                    status_code=400,
                )
            if not changed:
                rules = list_name_exclusion_rules(connection)
                return HTMLResponse(
                    render_admin_name_exclusions(
                        rules,
                        error="Правило для изменения не найдено.",
                    ),
                    status_code=404,
                )
        finally:
            connection.close()
        return RedirectResponse("/admin/name-exclusions", status_code=303)

    @app.post("/admin/section-mappings/add", response_class=HTMLResponse)
    def admin_section_mapping_add(
        code: str = Form(""),
        section_code: str = Form(""),
        comment: str = Form(""),
    ):
        connection = connect(default_database_path())
        try:
            init_database(connection)
            try:
                mapping = upsert_manual_section_mapping(
                    connection,
                    code=code,
                    section_code=section_code,
                    comment=comment,
                    enabled=True,
                )
            except ValueError as error:
                settings_rows = _admin_settings_rows(connection)
                catalog_rows = connection.execute(
                    "SELECT COUNT(*) AS count FROM catalog_items"
                ).fetchone()["count"]
                section_mappings = list_manual_section_mappings(connection)
                return HTMLResponse(
                    render_admin_settings(
                        settings_rows,
                        catalog_rows=catalog_rows,
                        section_mappings=section_mappings,
                        error=_section_mapping_error_message(error),
                    ),
                    status_code=400,
                )
        finally:
            connection.close()
        message = f"Соответствие сохранено: {mapping.code_norm} → {mapping.section_code}."
        return RedirectResponse(
            "/admin/settings?message=" + quote(message),
            status_code=303,
        )

    @app.post("/admin/section-mappings/toggle", response_class=HTMLResponse)
    def admin_section_mapping_toggle(
        code: str = Form(""),
        enabled: str = Form("0"),
    ):
        connection = connect(default_database_path())
        try:
            init_database(connection)
            try:
                changed = set_manual_section_mapping_enabled(
                    connection,
                    code=code,
                    enabled=enabled == "1",
                )
            except ValueError as error:
                settings_rows = _admin_settings_rows(connection)
                catalog_rows = connection.execute(
                    "SELECT COUNT(*) AS count FROM catalog_items"
                ).fetchone()["count"]
                section_mappings = list_manual_section_mappings(connection)
                return HTMLResponse(
                    render_admin_settings(
                        settings_rows,
                        catalog_rows=catalog_rows,
                        section_mappings=section_mappings,
                        error=_section_mapping_error_message(error),
                    ),
                    status_code=400,
                )
            if not changed:
                settings_rows = _admin_settings_rows(connection)
                catalog_rows = connection.execute(
                    "SELECT COUNT(*) AS count FROM catalog_items"
                ).fetchone()["count"]
                section_mappings = list_manual_section_mappings(connection)
                return HTMLResponse(
                    render_admin_settings(
                        settings_rows,
                        catalog_rows=catalog_rows,
                        section_mappings=section_mappings,
                        error="Соответствие для изменения не найдено.",
                    ),
                    status_code=404,
                )
        finally:
            connection.close()
        message = "Соответствие включено." if enabled == "1" else "Соответствие выключено."
        return RedirectResponse(
            "/admin/settings?message=" + quote(message),
            status_code=303,
        )

    @app.post("/admin/task-colors/add", response_class=HTMLResponse)
    def admin_task_color_add(
        task_number: str = Form(""),
        reason: str = Form(""),
        comment: str = Form(""),
    ):
        connection = connect(default_database_path())
        try:
            init_database(connection)
            try:
                upsert_task_color_entry(
                    connection,
                    task_number=task_number,
                    reason=reason,
                    comment=comment,
                    enabled=True,
                )
            except ValueError:
                entries = list_task_color_entries(connection)
                reasons = list_task_highlight_reasons(connection)
                return HTMLResponse(
                    render_admin_task_colors(
                        entries,
                        reasons,
                        error="Номер задачи обязателен.",
                    ),
                    status_code=400,
                )
        finally:
            connection.close()
        return RedirectResponse("/admin/task-colors", status_code=303)

    @app.post("/admin/task-colors/toggle", response_class=HTMLResponse)
    def admin_task_color_toggle(
        task_number: str = Form(""),
        enabled: str = Form("0"),
    ):
        connection = connect(default_database_path())
        try:
            init_database(connection)
            changed = set_task_color_enabled(
                connection,
                task_number=task_number,
                enabled=enabled == "1",
            )
            if not changed:
                entries = list_task_color_entries(connection)
                reasons = list_task_highlight_reasons(connection)
                return HTMLResponse(
                    render_admin_task_colors(
                        entries,
                        reasons,
                        error="Задача для изменения не найдена.",
                    ),
                    status_code=404,
                )
        finally:
            connection.close()
        return RedirectResponse("/admin/task-colors", status_code=303)

    @app.post("/admin/task-colors/reasons/add", response_class=HTMLResponse)
    def admin_task_reason_add(
        key: str = Form(""),
        label: str = Form(""),
        color_hex: str = Form(""),
    ):
        connection = connect(default_database_path())
        try:
            init_database(connection)
            try:
                upsert_task_highlight_reason(
                    connection,
                    key=key,
                    label=label,
                    color_hex=color_hex,
                    enabled=True,
                )
            except ValueError as exc:
                entries = list_task_color_entries(connection)
                reasons = list_task_highlight_reasons(connection)
                return HTMLResponse(
                    render_admin_task_colors(
                        entries,
                        reasons,
                        error=f"Причина не сохранена: {exc}",
                    ),
                    status_code=400,
                )
        finally:
            connection.close()
        return RedirectResponse("/admin/task-colors", status_code=303)

    @app.post("/admin/task-colors/reasons/toggle", response_class=HTMLResponse)
    def admin_task_reason_toggle(
        key: str = Form(""),
        enabled: str = Form("0"),
    ):
        connection = connect(default_database_path())
        try:
            init_database(connection)
            changed = set_task_highlight_reason_enabled(
                connection,
                key=key,
                enabled=enabled == "1",
            )
            if not changed:
                entries = list_task_color_entries(connection)
                reasons = list_task_highlight_reasons(connection)
                return HTMLResponse(
                    render_admin_task_colors(
                        entries,
                        reasons,
                        error="Причина для изменения не найдена.",
                    ),
                    status_code=404,
                )
        finally:
            connection.close()
        return RedirectResponse("/admin/task-colors", status_code=303)

    @app.post("/run", response_class=HTMLResponse)
    async def run(
        request: Request,
        catalog: UploadFile | None = File(None),
        estimate: UploadFile | None = File(None),
        lsr: list[UploadFile] | None = File(None),
    ) -> HTMLResponse:
        state: AppState = app.state.app_state
        current_user = getattr(request.state, "user", None)

        if estimate is None:
            return HTMLResponse(
                render_index("\u041d\u0443\u0436\u043d\u043e \u0432\u044b\u0431\u0440\u0430\u0442\u044c \u0444\u0430\u0439\u043b \u0441\u043c\u0435\u0442\u044b."),
                status_code=400,
            )

        estimate_bytes = await estimate.read()
        if not estimate_bytes:
            return HTMLResponse(
                render_index("\u041d\u0443\u0436\u043d\u043e \u0432\u044b\u0431\u0440\u0430\u0442\u044c \u0444\u0430\u0439\u043b \u0441\u043c\u0435\u0442\u044b."),
                status_code=400,
            )

        catalog_bytes = b""
        if catalog is not None:
            catalog_bytes = await catalog.read()

        lsr_uploads = [item for item in (lsr or []) if item.filename]
        if lsr_uploads:
            if current_user is None:
                return HTMLResponse(render_index("Для сохранения обучающих примеров войдите под своей учётной записью."), status_code=403)
            if len(lsr_uploads) > 20:
                return HTMLResponse(render_index('Можно приложить не более 20 ЛСР.'), status_code=400)
        lsr_inputs: list[tuple[str, bytes]] = []
        lsr_total_bytes = 0
        for upload in lsr_uploads:
            if not upload.filename.lower().endswith('.gsfx'):
                return HTMLResponse(render_index('Все дополнительные ЛСР должны иметь расширение .gsfx.'), status_code=400)
            content = await upload.read(12 * 1024 * 1024 + 1)
            if not content or len(content) > 12 * 1024 * 1024:
                return HTMLResponse(render_index('ЛСР пустая или больше 12 МБ.'), status_code=400)
            lsr_total_bytes += len(content)
            if lsr_total_bytes > 64 * 1024 * 1024:
                return HTMLResponse(render_index('Общий размер ЛСР превышает 64 МБ.'), status_code=400)
            lsr_inputs.append((_safe_name(upload.filename), content))

        use_database_catalog = False
        catalog_path: Path | None = None
        if catalog_bytes:
            pass
        elif database_has_catalog():
            use_database_catalog = True
        else:
            return HTMLResponse(
                render_index(
                    "\u0417\u0430\u0433\u0440\u0443\u0437\u0438\u0442\u0435 \u0431\u0430\u0437\u0443 \u0430\u043d\u0430\u043b\u043e\u0433\u043e\u0432 "
                    "(\u0438\u043b\u0438 \u0432\u044b\u043f\u043e\u043b\u043d\u0438\u0442\u0435 import-catalog)."
                ),
                status_code=400,
            )

        token = uuid.uuid4().hex
        directory = state.base_dir / token
        directory.mkdir(parents=True, exist_ok=True)
        if catalog_bytes:
            catalog_path = _save(directory, "catalog.xlsx", catalog_bytes)
        estimate_name = _safe_name(estimate.filename) or "estimate.xlsx"
        estimate_path = _save(directory, estimate_name, estimate_bytes)
        lsr_paths: list[Path] = []
        for index, (_, content) in enumerate(lsr_inputs, 1):
            lsr_paths.append(_save(directory, f'evidence_{index:02}.gsfx', content))
        if lsr_paths:
            try:
                total_positions = 0
                for index, source_path in enumerate(lsr_paths):
                    try:
                        total_positions += len(read_gsfx(source_path).positions)
                    except GrandSmetaFormatError as error:
                        raise GrandSmetaFormatError(f'{lsr_inputs[index][0]}: {error}') from error
                if total_positions > 10000:
                    raise GrandSmetaFormatError('Слишком много позиций во всех ЛСР (более 10000)')
            except GrandSmetaFormatError as error:
                for source_path in lsr_paths:
                    source_path.unlink(missing_ok=True)
                return HTMLResponse(render_index('Ошибка дополнительной ЛСР: ' + str(error)), status_code=422)

        state.store[token] = UploadRecord(
            directory=directory,
            catalog_path=catalog_path,
            estimate_path=estimate_path,
            estimate_name=estimate_name,
            use_database_catalog=use_database_catalog,
            owner_user_id=(int(current_user.id) if current_user is not None else None),
            lsr_paths=tuple(lsr_paths),
            lsr_names=tuple(name for name, _ in lsr_inputs),
        )
        return _preview(state, token, selected_sheet=None)

    @app.get("/run", response_class=HTMLResponse)
    def run_sheet(request: Request, token: str, sheet: str | None = None) -> HTMLResponse:
        state: AppState = app.state.app_state
        if token not in state.store:
            return HTMLResponse(
                render_error(
                    "\u0421\u0435\u0441\u0441\u0438\u044f \u043d\u0435 \u043d\u0430\u0439\u0434\u0435\u043d\u0430",
                    "\u0417\u0430\u0433\u0440\u0443\u0437\u0438\u0442\u0435 \u0444\u0430\u0439\u043b\u044b \u0437\u0430\u043d\u043e\u0432\u043e.",
                ),
                status_code=404,
            )
        if not _upload_record_access_allowed(
            state.store[token],
            getattr(request.state, "user", None),
        ):
            return HTMLResponse(render_error("Access denied", "This processing session belongs to another user."), status_code=403)
        return _preview(state, token, selected_sheet=sheet)

    @app.post("/confirm", response_class=HTMLResponse)
    def confirm(
        request: Request,
        token: str = Form(...),
        sheet: str = Form(...),
        region: str = Form(""),
        coefficient: str = Form(""),
        use_tkp_analogs: str | None = Form(None),
        match_code_families: str | None = Form(None),
        ignore_unit: str | None = Form(None),
        ignore_demolition: str | None = Form(None),
    ) -> HTMLResponse:
        state: AppState = app.state.app_state
        if token not in state.store:
            return HTMLResponse(
                render_error(
                    "\u0421\u0435\u0441\u0441\u0438\u044f \u043d\u0435 \u043d\u0430\u0439\u0434\u0435\u043d\u0430",
                    "\u0417\u0430\u0433\u0440\u0443\u0437\u0438\u0442\u0435 \u0444\u0430\u0439\u043b\u044b \u0437\u0430\u043d\u043e\u0432\u043e.",
                ),
                status_code=404,
            )
        if not _upload_record_access_allowed(
            state.store[token],
            getattr(request.state, "user", None),
        ):
            return HTMLResponse(render_error("Access denied", "This processing session belongs to another user."), status_code=403)

        coef = _parse_coefficient(coefficient)
        if coef is _INVALID or coef is None:
            return HTMLResponse(
                render_confirm(
                    token,
                    sheet,
                    region_value=region,
                    region_method=None,
                    coefficient_value=coefficient,
                    coefficient_method="explicit",
                    use_tkp_analogs=use_tkp_analogs is not None,
                    compatible_code_families_enabled=match_code_families is not None,
                    unit_filter_enabled=ignore_unit is None,
                    demontazh_filter_enabled=ignore_demolition is None,
                    error="\u041a\u043e\u044d\u0444\u0444\u0438\u0446\u0438\u0435\u043d\u0442 \u0434\u043e\u043b\u0436\u0435\u043d \u0431\u044b\u0442\u044c \u0447\u0438\u0441\u043b\u043e\u043c, \u043d\u0430\u043f\u0440\u0438\u043c\u0435\u0440 1.15.",
                ),
                status_code=400,
            )

        record = state.store[token]
        record.coefficient = coef  # type: ignore[assignment]
        record.target_region = region.strip() or None
        record.use_tkp_analogs = use_tkp_analogs is not None
        record.compatible_code_families_enabled = match_code_families is not None
        record.unit_filter_enabled = ignore_unit is None
        record.demontazh_filter_enabled = ignore_demolition is None
        return _process(state, token, selected_sheet=sheet)

    @app.get("/download")
    def download(request: Request, token: str):
        state: AppState = app.state.app_state
        record = state.store.get(token)
        if record is not None and not _upload_record_access_allowed(
            record,
            getattr(request.state, "user", None),
        ):
            return HTMLResponse(render_error("Access denied", "This processing session belongs to another user."), status_code=403)
        if record is None or record.output_path is None or not record.output_path.exists():
            return HTMLResponse(
                render_error(
                    "\u0424\u0430\u0439\u043b \u043d\u0435 \u043d\u0430\u0439\u0434\u0435\u043d",
                    "\u0420\u0435\u0437\u0443\u043b\u044c\u0442\u0430\u0442 \u043d\u0435\u0434\u043e\u0441\u0442\u0443\u043f\u0435\u043d, \u043f\u043e\u0432\u0442\u043e\u0440\u0438\u0442\u0435 \u043e\u0431\u0440\u0430\u0431\u043e\u0442\u043a\u0443.",
                ),
                status_code=404,
            )
        return FileResponse(
            record.output_path,
            media_type=XLSX_MIME,
            filename=record.output_name,
        )

    return app


def _request_path_with_query(request: Request) -> str:
    query = str(request.url.query)
    return str(request.url.path) + (f"?{query}" if query else "")


def _safe_admin_catalog_return_url(value: str) -> str:
    text = str(value or "").strip()
    if not text.startswith("/admin/catalog"):
        return "/admin/catalog"
    return text


def _append_message(return_url: str, key: str, value: str) -> str:
    if "?" in return_url:
        path, query = return_url.split("?", 1)
    else:
        path, query = return_url, ""
    pairs = [(name, item) for name, item in parse_qsl(query, keep_blank_values=True) if name not in {"message", "error"}]
    pairs.append((key, value))
    return f"{path}?{urlencode(pairs)}"


def _form_positive_ids(form, field_name: str) -> list[int]:
    ids: set[int] = set()
    for value in form.getlist(field_name):
        text = str(value).strip()
        if not text.isdigit():
            continue
        parsed = int(text)
        if parsed > 0:
            ids.add(parsed)
    return sorted(ids)


def _catalog_row_form_values(form, item_id: int) -> dict[str, object]:
    fields = [
        "task_id",
        "region",
        "code",
        "unit",
        "quantity",
        "work_name",
        "price",
        "price_original",
        "price_zlvl",
        "total_price",
        "labor_unit",
        "labor_total",
        "machine_labor_unit",
        "machine_labor_total",
        "regional_coefficient",
        "lsr_quarter",
        "planned_start",
        "planned_finish",
        "source_region_folder",
        "source_filename",
        "source_row_number",
    ]
    return {field: form.get(f"{field}_{item_id}") for field in fields}



def _preview(state: AppState, token: str, selected_sheet: str | None) -> HTMLResponse:
    record = state.store[token]
    try:
        preview = preview_estimate_context(
            record.estimate_path,
            selected_sheet_title=selected_sheet,
        )
    except MultipleSheetsError as error:
        return HTMLResponse(render_choice(token, error.candidates))
    except KeyDataNotFoundError as error:
        return HTMLResponse(
            render_error(
                "\u041a\u043b\u044e\u0447\u0435\u0432\u044b\u0435 \u0434\u0430\u043d\u043d\u044b\u0435 \u043d\u0435 \u043d\u0430\u0439\u0434\u0435\u043d\u044b",
                f"\u041d\u0430 \u043b\u0438\u0441\u0442\u0435 \u00ab{error.sheet_title}\u00bb \u043d\u0435 \u0443\u0434\u0430\u043b\u043e\u0441\u044c \u043e\u043f\u0440\u0435\u0434\u0435\u043b\u0438\u0442\u044c \u043e\u0431\u044f\u0437\u0430\u0442\u0435\u043b\u044c\u043d\u044b\u0435 \u043f\u043e\u043b\u044f (\u043a\u043e\u0434, \u0435\u0434\u0438\u043d\u0438\u0446\u0430 \u0438\u0437\u043c\u0435\u0440\u0435\u043d\u0438\u044f, \u0431\u0430\u0437\u043e\u0432\u0430\u044f \u0446\u0435\u043d\u0430).",
                detail=error.report,
            ),
            status_code=422,
        )
    except EstimateReadError as error:
        return HTMLResponse(
            render_error("\u041d\u0435 \u0443\u0434\u0430\u043b\u043e\u0441\u044c \u043f\u0440\u043e\u0447\u0438\u0442\u0430\u0442\u044c \u0441\u043c\u0435\u0442\u0443", str(error)),
            status_code=400,
        )

    evidence_message = _evidence_report_message(record, preview.sheet_title)
    return HTMLResponse(
        render_confirm(
            token,
            preview.sheet_title,
            region_value=preview.region_text or "",
            region_method=preview.region_text,
            coefficient_value=preview.coefficient_value,
            coefficient_method=preview.coefficient_method,
            evidence_message=evidence_message,
        )
    )


def _evidence_report_message(record: UploadRecord, sheet_title: str) -> str:
    if not record.lsr_paths:
        return ''
    if record.evidence_sheet == sheet_title:
        return record.evidence_message
    record.evidence_sheet = sheet_title
    record.evidence_report = None
    try:
        report = evaluate_lsr_sources(record.estimate_path, record.lsr_paths,
                                      sheet_title=sheet_title,
                                      source_filenames=record.lsr_names)
    except (ValueError, OSError, KeyError, EstimateReadError, GrandSmetaFormatError) as error:
        record.evidence_message = 'Сверка ЛСР не выполнена; пример не будет сохранён: ' + str(error)
    else:
        record.evidence_report = report
        record.evidence_message = (report.message if report.matched else
            report.message + ' Нет общих позиций: пример не будет сохранён.')
    return record.evidence_message


def _process(state: AppState, token: str, selected_sheet: str | None) -> HTMLResponse:
    record = state.store[token]
    connection = connect(default_database_path())
    try:
        init_database(connection)
        db_task_colors = list_task_color_entries(connection)
        db_name_rules = list_name_exclusion_rules(connection)
        task_highlight_reasons = list_task_highlight_reasons(connection)
    finally:
        connection.close()
    # An empty DB list means the admin section has never been used on this
    # install -- fall back to the macro workbook (run_and_write's default)
    # instead of silently switching every task's highlighting/exclusions off.
    task_color_entries = db_task_colors or None
    name_exclusion_rules = db_name_rules or None
    tkp_semantic_backend = None
    if record.use_tkp_analogs:
        models_dir = Path(__file__).resolve().parents[2] / "data" / "models"
        try:
            tkp_semantic_backend = load_qwen_semantic_backend(models_dir)
        except SemanticModelUnavailableError as error:
            return HTMLResponse(
                render_error(
                    "Qwen недоступен",
                    "Подбор аналогов ТКП включён, но Qwen3-Embedding-0.6B не удалось запустить.",
                    detail=str(error),
                ),
                status_code=503,
            )

    try:
        outcome = run_and_write(
            record.catalog_path,
            record.estimate_path,
            record.directory / _wa_name(record.estimate_name),
            database_path=default_database_path(),
            selected_sheet_title=selected_sheet,
            regional_coefficient=record.coefficient,
            target_region=record.target_region,
            name_exclusion_rules=name_exclusion_rules,
            task_color_entries=task_color_entries,
            task_highlight_reasons=task_highlight_reasons,
            demontazh_filter_enabled=record.demontazh_filter_enabled,
            compatible_code_families_enabled=record.compatible_code_families_enabled,
            unit_filter_enabled=record.unit_filter_enabled,
            use_tkp_analogs=record.use_tkp_analogs,
            tkp_semantic_scorer=(
                tkp_semantic_backend.score if tkp_semantic_backend is not None else None
            ),
            tkp_semantic_model_name=(
                tkp_semantic_backend.display_name if tkp_semantic_backend is not None else ""
            ),
        )
    except MultipleSheetsError as error:
        return HTMLResponse(render_choice(token, error.candidates))
    except KeyDataNotFoundError as error:
        return HTMLResponse(
            render_error(
                "\u041a\u043b\u044e\u0447\u0435\u0432\u044b\u0435 \u0434\u0430\u043d\u043d\u044b\u0435 \u043d\u0435 \u043d\u0430\u0439\u0434\u0435\u043d\u044b",
                f"\u041d\u0430 \u043b\u0438\u0441\u0442\u0435 \u00ab{error.sheet_title}\u00bb \u043d\u0435 \u0443\u0434\u0430\u043b\u043e\u0441\u044c \u043e\u043f\u0440\u0435\u0434\u0435\u043b\u0438\u0442\u044c \u043e\u0431\u044f\u0437\u0430\u0442\u0435\u043b\u044c\u043d\u044b\u0435 \u043f\u043e\u043b\u044f (\u043a\u043e\u0434, \u0435\u0434\u0438\u043d\u0438\u0446\u0430 \u0438\u0437\u043c\u0435\u0440\u0435\u043d\u0438\u044f, \u0431\u0430\u0437\u043e\u0432\u0430\u044f \u0446\u0435\u043d\u0430).",
                detail=error.report,
            ),
            status_code=422,
        )
    except EstimateReadError as error:
        return HTMLResponse(
            render_error("\u041d\u0435 \u0443\u0434\u0430\u043b\u043e\u0441\u044c \u043f\u0440\u043e\u0447\u0438\u0442\u0430\u0442\u044c \u0441\u043c\u0435\u0442\u0443", str(error)),
            status_code=400,
        )
    except TkpSemanticScoringError as error:
        return HTMLResponse(
            render_error(
                "Ошибка Qwen",
                "Qwen3-Embedding-0.6B запустился, но не смог оценить кандидатов ТКП.",
                detail=str(error),
            ),
            status_code=500,
        )
    except CatalogNotAvailableError as error:
        return HTMLResponse(
            render_error(
                "\u0411\u0430\u0437\u0430 \u0430\u043d\u0430\u043b\u043e\u0433\u043e\u0432 \u043d\u0435\u0434\u043e\u0441\u0442\u0443\u043f\u043d\u0430",
                str(error),
            ),
            status_code=400,
        )

    record.output_path = outcome.output_path
    record.output_name = _wa_name(record.estimate_name)

    _evidence_report_message(record, selected_sheet or outcome.sheet_title)

    if record.owner_user_id is not None:
        connection = connect(default_database_path())
        try:
            init_database(connection)
            persist_processing_job(
                connection,
                job_id=token,
                owner_user_id=record.owner_user_id,
                estimate_filename=record.estimate_name,
                source_path=record.estimate_path,
                outcome=outcome,
                region=record.target_region or "",
                use_tkp_analogs=record.use_tkp_analogs,
            )
            if record.lsr_paths and record.evidence_report is not None and record.evidence_report.matched:
                try:
                    case_id, created = save_learning_case(
                        connection, gsfx_paths=record.lsr_paths, os_path=record.estimate_path,
                        gsfx_filenames=record.lsr_names, os_filename=record.estimate_name,
                        sheet_title=record.evidence_sheet, author_user_id=record.owner_user_id,
                        job_token=token, report=record.evidence_report,
                    )
                    record.evidence_message += (f' Пример № {case_id} '
                                                + ('сохранён на проверку.' if created else 'уже был загружен.'))
                except (sqlite3.DatabaseError, OSError, ValueError) as error:
                    record.evidence_message += ' Не удалось сохранить пример: ' + str(error)
        except (OSError, ValueError) as error:
            return HTMLResponse(
                render_error(
                    "Could not save processing workspace",
                    str(error),
                ),
                status_code=500,
            )
        finally:
            connection.close()
        return RedirectResponse(f"/jobs/{token}", status_code=303)

    result_html = render_result(token, record.output_name, outcome)
    if record.evidence_message:
        result_html = result_html.replace('</main>',
            '<p class="notice">' + escape(record.evidence_message) + '</p></main>')
    return HTMLResponse(result_html)



def _upload_record_access_allowed(record: UploadRecord, user) -> bool:
    if record.owner_user_id is None:
        return True
    if user is None:
        return False
    return str(getattr(user, "role", "")) == "admin" or int(user.id) == int(record.owner_user_id)



def _admin_settings_rows(connection) -> list[tuple[str, str]]:
    database_path = default_database_path()
    sources = list_catalog_sources(connection)
    imports = list_imported_files(connection)
    risks = list_price_risks(connection)
    exceptions = list_gesn_exceptions(connection)
    task_colors = list_task_color_entries(connection)
    name_rules = list_name_exclusion_rules(connection)
    section_mappings = list_manual_section_mappings(connection)
    return [
        ("Database path", str(database_path)),
        ("Database exists", "yes" if database_path.is_file() else "no"),
        ("Catalog rows", str(count_catalog_rows(connection))),
        ("Sources", str(len(sources))),
        ("Imported files", str(len(imports))),
        ("Open risks", str(len([risk for risk in risks if risk.status == "open"]))),
        ("Approved risks", str(len([risk for risk in risks if risk.status == "approved"]))),
        ("GESN exceptions", str(len(exceptions))),
        ("Task color entries", str(len(task_colors))),
        ("Name exclusion rules", str(len(name_rules))),
        ("Manual section mappings", str(len(section_mappings))),
    ]


def _name_exclusion_error_message(error: ValueError) -> str:
    message = str(error)
    if message == "pattern is required":
        return "Pattern обязателен."
    if message == "invalid scope":
        return "Scope должен быть SMETA, CATALOG или BOTH."
    if message == "invalid match_mode":
        return "Match mode должен быть CONTAINS или ALL_WORDS."
    return "Правило исключения заполнено некорректно."

def _section_mapping_error_message(error: ValueError) -> str:
    message = str(error)
    if message == "code is required":
        return "Код ГЭСН / ФЕР / ТЕР обязателен."
    if message == "code must be GESN, FER, or TER":
        return "Код должен быть ГЭСН, ФЕР или ТЕР."
    if message == "section_code must be 01-99":
        return "Раздел ЕКР должен быть числом от 01 до 99."
    return "Соответствие заполнено некорректно."


def _today_vba_date_serial() -> float:
    return float((date.today() - VBA_DATE_BASE).days)



def _parse_coefficient_overrides(form) -> tuple[dict[str, float], str]:
    overrides: dict[str, float] = {}
    prefix = "coefficient_override__"
    for key, raw_value in form.items():
        if not str(key).startswith(prefix):
            continue
        filename_key = str(key)[len(prefix):]
        parsed = _parse_coefficient(str(raw_value))
        if parsed is _INVALID:
            return {}, f"Некорректный региональный коэффициент для {filename_key}: {raw_value}"
        if parsed is None:
            continue
        coefficient = float(parsed)
        if coefficient <= 0:
            return {}, f"Региональный коэффициент для {filename_key} должен быть больше 0."
        overrides[normalize_import_filename(filename_key)] = coefficient
    return overrides, ""


def _parse_import_exclusions(
    form,
) -> tuple[set[str], dict[str, set[int]], str]:
    excluded_files = {
        normalize_import_filename(str(value))
        for value in form.getlist("exclude_file")
        if normalize_import_filename(str(value))
    }
    rows_by_file: dict[str, set[int]] = {}
    checkbox_prefix = "exclude_row__"
    manual_prefix = "exclude_rows__"

    for key, raw_value in form.multi_items():
        field_name = str(key)
        if field_name.startswith(checkbox_prefix):
            filename_key = normalize_import_filename(
                field_name[len(checkbox_prefix):]
            )
            if not filename_key:
                continue
            row_number = _parse_positive_row_number(raw_value)
            if row_number is None:
                return set(), {}, (
                    f"Некорректный номер исключаемой строки для {filename_key}: "
                    f"{raw_value}"
                )
            rows_by_file.setdefault(filename_key, set()).add(row_number)

    for key, raw_value in form.items():
        field_name = str(key)
        if not field_name.startswith(manual_prefix):
            continue
        filename_key = normalize_import_filename(field_name[len(manual_prefix):])
        if not filename_key:
            continue
        parsed_rows, error = _parse_row_number_ranges(str(raw_value))
        if error:
            return set(), {}, f"{error} Файл: {filename_key}."
        rows_by_file.setdefault(filename_key, set()).update(parsed_rows)

    if sum(len(rows) for rows in rows_by_file.values()) > 10_000:
        return set(), {}, "За один импорт можно исключить не более 10 000 строк."
    return excluded_files, rows_by_file, ""


def _parse_positive_row_number(value: object) -> int | None:
    try:
        row_number = int(str(value).strip())
    except (TypeError, ValueError):
        return None
    if row_number <= 0 or row_number > 1_048_576:
        return None
    return row_number


def _parse_row_number_ranges(text: str) -> tuple[set[int], str]:
    value = (text or "").strip()
    if not value:
        return set(), ""
    rows: set[int] = set()
    for part in value.replace(";", ",").split(","):
        token = part.strip()
        if not token:
            continue
        if "-" not in token:
            row_number = _parse_positive_row_number(token)
            if row_number is None:
                return set(), "Укажите номера строк как 4, 7, 10-15."
            rows.add(row_number)
            continue
        bounds = [piece.strip() for piece in token.split("-", 1)]
        start = _parse_positive_row_number(bounds[0])
        finish = _parse_positive_row_number(bounds[1])
        if start is None or finish is None or finish < start:
            return set(), "Укажите диапазоны строк как 10-15, от меньшего к большему."
        if finish - start > 10_000:
            return set(), "Один диапазон не может содержать более 10 001 строки."
        rows.update(range(start, finish + 1))
    return rows, ""


def _parse_coefficient(text: str) -> float | None | object:
    value = (text or "").strip()
    if not value:
        return None
    try:
        return float(value.replace(",", "."))
    except ValueError:
        return _INVALID


def _delete_temp_file(path: Path) -> None:
    """Best-effort cleanup for the export route's temp .xlsx after it's sent."""
    try:
        path.unlink(missing_ok=True)
    except OSError:
        pass


def _save(directory: Path, name: str, content: bytes) -> Path:
    path = directory / name
    path.write_bytes(content)
    return path


def _safe_name(filename: str | None) -> str:
    if not filename:
        return ""
    return Path(filename.replace("\\", "/")).name


def _wa_name(estimate_name: str) -> str:
    source = Path(estimate_name)
    suffix = source.suffix or ".xlsx"
    return f"{source.stem} WA{suffix}"
