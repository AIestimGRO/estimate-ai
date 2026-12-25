"""HTML rendering for the web UI (pure, framework-agnostic).

Kept separate from the FastAPI wiring so the presentation (templates, styles,
result formatting) has no web-framework dependency and stays easy to test.
Russian UI wording lives in the HTML templates and small label maps here, not
in the pipeline logic (AGENTS.md rule 3 is about business logic; these are
presentation strings for the local tool).
"""

import html
from datetime import datetime, timezone
from pathlib import Path
from string import Template
from urllib.parse import quote, urlencode

from app.services.write_result import RunAndWriteResult
from app.services.catalog_source import catalog_status_label, database_has_catalog
from app.services.rnmc_zip import RnmcZipDryRunResult
from app.services.rnmc_excel import (
    DEFAULT_ROW_PREVIEW_LIMIT,
    RnmcZipCatalogImportResult,
    RnmcZipRowPreviewResult,
)
from app.services.tkp_shadow import ShadowCandidate, ShadowComparison
from app.web.brand import BRAND_HEAD, HOME_LINK, MARK, PRODUCT_NAME
from core.macro_workbook import load_default_macro_settings
from core.risk import DEFAULT_PRICE_SPREAD_LIMIT, GesnException
from core.storage.catalog import CatalogEditorPage, CatalogEditorRow, CatalogItemRecord, CatalogSource, ImportedFileRecord, ImportRowLogRecord, normalize_import_filename
from core.storage.risk_log import PriceRiskLogEntry
from core.storage.section_mappings import ManualSectionMapping
from core.storage.tkp import TkpCatalogPage, TkpItemRecord, TkpSourceRecord
from core.tkp_ingest import (
    TkpCatalogParseResult,
    TkpSourceDiagnostics,
    tkp_item_has_usable_unit_price,
    tkp_item_price_status,
)
from core.storage.corrections import (
    ACTION_DELETE,
    STATUS_APPROVED,
    STATUS_PENDING,
    STATUS_REJECTED,
    CatalogCorrectionRecord,
)
from core.exclusions import (
    LEGACY_REASON_COLOR,
    NameExclusionRule,
    TaskColorEntry,
    TaskHighlightReason,
    normalize_reason_key,
)

_WRITER_MODULE = Path(__file__).resolve().parents[2] / "core" / "excel_writer.py"

TEMPLATES_DIR = Path(__file__).parent / "templates"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

READ_METHOD_LABELS = {
    "template": "\u043f\u043e \u0448\u0430\u0431\u043b\u043e\u043d\u0443",
    "detected": "\u043f\u043e \u0440\u0430\u0441\u043f\u043e\u0437\u043d\u0430\u043d\u043d\u044b\u043c \u0441\u0442\u043e\u043b\u0431\u0446\u0430\u043c",
}

COEFFICIENT_METHOD_LABELS = {
    "explicit": "\u0432\u0432\u0435\u0434\u0451\u043d \u0432\u0440\u0443\u0447\u043d\u0443\u044e",
    "configured_cell": "\u0438\u0437 \u044f\u0447\u0435\u0439\u043a\u0438 \u0448\u0430\u0431\u043b\u043e\u043d\u0430",
    "labeled_region": "\u043d\u0430\u0439\u0434\u0435\u043d \u043f\u043e \u043f\u043e\u0434\u043f\u0438\u0441\u044f\u043c \u00ab\u0420\u0435\u0433\u0438\u043e\u043d:\u00bb/\u00ab\u041a\u043e\u044d\u0444\u0444\u0438\u0446\u0438\u0435\u043d\u0442:\u00bb",
    "labeled_coefficient": "\u043d\u0430\u0439\u0434\u0435\u043d \u043f\u043e \u043f\u043e\u0434\u043f\u0438\u0441\u0438 \u00ab\u041a\u043e\u044d\u0444\u0444\u0438\u0446\u0438\u0435\u043d\u0442:\u00bb",
    "default": "\u041d\u0415 \u041d\u0410\u0419\u0414\u0415\u041d \u0432 \u0444\u0430\u0439\u043b\u0435, \u043f\u0440\u0438\u043c\u0435\u043d\u0451\u043d 1.0 \u043f\u043e \u0443\u043c\u043e\u043b\u0447\u0430\u043d\u0438\u044e",
}

ADMIN_SECTIONS = [
    {
        "slug": "lsr-learning",
        "title": "ЛСР ↔ ОС: проверенные пары",
        "description": "Сверка исходных GSFX и ОС специалистов, очередь на проверку и выгрузка утверждённых пар для анализа.",
        "status": "Сервис не обучается автоматически; материалы не влияют на базу аналогов.",
    },
    {
        "slug": "users",
        "title": "Пользователи",
        "description": "Учетные записи специалистов и администраторов: ФИО, логин, роль, блокировка и сброс пароля.",
        "status": "Создание и управление доступом выполняется только администратором.",
    },
    {
        "slug": "change-requests",
        "title": "Запросы специалистов",
        "description": "Запросы на синие задачи и другие изменения из постобработки файлов с указанием автора, строки и комментария.",
        "status": "Администратор одобряет или отклоняет запрос; синяя задача при одобрении добавляется автоматически.",
    },
    {
        "slug": "audit",
        "title": "Журнал действий",
        "description": "История обработок, ручных правок, запросов, решений администратора и скачиваний итоговых Excel.",
        "status": "Администратор видит пользователя, файл, действие, время и детали изменения.",
    },
    {
        "slug": "sources",
        "title": "\u0418\u0441\u0442\u043e\u0447\u043d\u0438\u043a\u0438 \u0431\u0430\u0437\u044b",
        "description": "\u0420\u0430\u0437\u0434\u0435\u043b\u0435\u043d\u0438\u0435 \u0434\u0430\u043d\u043d\u044b\u0445 \u043f\u043e \u043f\u0440\u043e\u0438\u0441\u0445\u043e\u0436\u0434\u0435\u043d\u0438\u044e: \u0420\u041d\u041c\u0426, \u0422\u041a\u041f, \u0440\u0443\u0447\u043d\u044b\u0435 \u0430\u043d\u0430\u043b\u043e\u0433\u0438, \u043f\u0440\u0430\u0439\u0441\u044b \u0438 \u0434\u0440\u0443\u0433\u0438\u0435 \u0438\u0441\u0442\u043e\u0447\u043d\u0438\u043a\u0438.",
        "status": "\u0421\u043f\u0438\u0441\u043e\u043a \u0438\u0441\u0442\u043e\u0447\u043d\u0438\u043a\u043e\u0432 \u0438\u0437 catalog_sources \u043f\u043e\u043a\u0430\u0437\u044b\u0432\u0430\u0435\u0442\u0441\u044f \u0432 read-only \u0440\u0435\u0436\u0438\u043c\u0435.",
    },
    {
        "slug": "imports",
        "title": "\u0418\u043c\u043f\u043e\u0440\u0442\u044b \u0444\u0430\u0439\u043b\u043e\u0432",
        "description": "\u0418\u0441\u0442\u043e\u0440\u0438\u044f \u0437\u0430\u0433\u0440\u0443\u0437\u043e\u043a, \u043f\u0440\u0438\u043d\u044f\u0442\u044b\u0435 \u0438 \u043e\u0442\u043a\u043b\u043e\u043d\u0435\u043d\u043d\u044b\u0435 \u0441\u0442\u0440\u043e\u043a\u0438, \u0440\u0435\u0433\u0438\u043e\u043d, \u0444\u0430\u0439\u043b \u0438 \u0438\u0441\u0442\u043e\u0447\u043d\u0438\u043a.",
        "status": "\u0418\u0441\u0442\u043e\u0440\u0438\u044f \u0438\u043c\u043f\u043e\u0440\u0442\u043e\u0432 \u0438\u0437 imported_files \u043f\u043e\u043a\u0430\u0437\u044b\u0432\u0430\u0435\u0442\u0441\u044f \u0432 read-only \u0440\u0435\u0436\u0438\u043c\u0435.",
    },
    {
        "slug": "catalog",
        "title": "Каталог аналогов",
        "description": "Просмотр, фильтрация и ручная корректировка строк catalog_items после загрузки РНМЦ и других источников.",
        "status": "Правки создают заявки и применяются только после согласования.",
    },
    {
        "slug": "corrections",
        "title": "Журнал корректировок",
        "description": "Заявки специалистов, согласование старшим специалистом и полная история действий.",
        "status": "Все изменения каталога логируются; одобренные правки повторно накладываются после пересборки.",
    },
    {
        "slug": "risks",
        "title": "\u0420\u0438\u0441\u043a-\u043b\u043e\u0433",
        "description": "\u0421\u0442\u0440\u043e\u043a\u0438, \u0433\u0434\u0435 \u043d\u0430\u0439\u0434\u0435\u043d \u0441\u0438\u043b\u044c\u043d\u044b\u0439 \u0440\u0430\u0437\u0431\u0440\u043e\u0441 \u0446\u0435\u043d \u0438 \u0442\u0440\u0435\u0431\u0443\u0435\u0442\u0441\u044f \u043f\u0440\u043e\u0432\u0435\u0440\u043a\u0430 \u0447\u0435\u043b\u043e\u0432\u0435\u043a\u043e\u043c.",
        "status": "Риск-лог из price_risk_log показывается в read-only режиме.",
    },
    {
        "slug": "approvals",
        "title": "\u041e\u0434\u043e\u0431\u0440\u0435\u043d\u0438\u0435 \u0434\u0438\u0430\u043f\u0430\u0437\u043e\u043d\u043e\u0432",
        "description": "\u041f\u043e\u0434\u0442\u0432\u0435\u0440\u0436\u0434\u0435\u043d\u0438\u0435 \u0434\u043e\u043f\u0443\u0441\u0442\u0438\u043c\u044b\u0445 \u0434\u0438\u0430\u043f\u0430\u0437\u043e\u043d\u043e\u0432 min/max \u0434\u043b\u044f \u0441\u043f\u043e\u0440\u043d\u044b\u0445 \u0413\u042d\u0421\u041d \u0438 \u0435\u0434\u0438\u043d\u0438\u0446 \u0438\u0437\u043c\u0435\u0440\u0435\u043d\u0438\u044f.",
        "status": "Открытые риски из price_risk_log показываются в read-only режиме. Approve workflow подключим отдельным write-этапом.",
    },
    {
        "slug": "task-colors",
        "title": "\u0421\u0438\u043d\u0438\u0435 \u0437\u0430\u0434\u0430\u0447\u0438",
        "description": "\u041d\u043e\u043c\u0435\u0440\u0430 \u0437\u0430\u0434\u0430\u0447, \u0430\u043d\u0430\u043b\u043e\u0433\u0438 \u0438\u0437 \u043a\u043e\u0442\u043e\u0440\u044b\u0445 \u043d\u0435 \u0431\u043b\u043e\u043a\u0438\u0440\u0443\u044e\u0442\u0441\u044f, \u0430 \u043f\u043e\u0434\u0441\u0432\u0435\u0447\u0438\u0432\u0430\u044e\u0442\u0441\u044f \u0441\u0438\u043d\u0438\u043c.",
        "status": "Список задач из task_color_entries показывается в read-only режиме.",
    },
    {
        "slug": "name-exclusions",
        "title": "\u0418\u0441\u043a\u043b\u044e\u0447\u0435\u043d\u0438\u044f \u043f\u043e \u043d\u0430\u0438\u043c\u0435\u043d\u043e\u0432\u0430\u043d\u0438\u044f\u043c",
        "description": "\u041f\u0440\u0430\u0432\u0438\u043b\u0430 \u043f\u043e \u0442\u0435\u043a\u0441\u0442\u0443 \u0440\u0430\u0431\u043e\u0442 \u0438 \u043d\u0430\u0438\u043c\u0435\u043d\u043e\u0432\u0430\u043d\u0438\u0439, \u043e\u0442\u0434\u0435\u043b\u044c\u043d\u043e \u043e\u0442 \u043f\u043e\u0434\u0441\u0432\u0435\u0442\u043a\u0438 \u0437\u0430\u0434\u0430\u0447.",
        "status": "Правила из name_exclusion_rules показываются в read-only режиме.",
    },
    {
        "slug": "gesn-exceptions",
        "title": "GESN exceptions",
        "description": "\u041e\u0434\u043e\u0431\u0440\u0435\u043d\u043d\u044b\u0435 \u0434\u0438\u0430\u043f\u0430\u0437\u043e\u043d\u044b \u0446\u0435\u043d \u043f\u043e \u0441\u0432\u044f\u0437\u043a\u0435 \u043a\u043e\u0434 + \u0435\u0434\u0438\u043d\u0438\u0446\u0430 + \u043f\u0440\u0438\u0437\u043d\u0430\u043a \u0434\u0435\u043c\u043e\u043d\u0442\u0430\u0436\u0430.",
        "status": "Одобренные диапазоны из gesn_exceptions показываются в read-only режиме.",
    },
    {
        "slug": "tkp",
        "title": "Каталог ТКП",
        "description": "Каталог цен победителей закупок (КЛ 2.0), который приложение собирает напрямую из выбранной папки с исходными КЛ.",
        "status": "Выбор папки, обновление каталога и просмотр импортированных позиций подключены.",
    },
    {
        "slug": "settings",
        "title": "\u041d\u0430\u0441\u0442\u0440\u043e\u0439\u043a\u0438",
        "description": "\u0422\u0435\u0445\u043d\u0438\u0447\u0435\u0441\u043a\u0438\u0435 \u043f\u0430\u0440\u0430\u043c\u0435\u0442\u0440\u044b \u043f\u0440\u043e\u0435\u043a\u0442\u0430: \u0431\u0430\u0437\u0430, \u043a\u043e\u043d\u0444\u0438\u0433\u0438, \u0441\u0442\u0430\u0442\u0443\u0441 \u0441\u043b\u043e\u0432\u0430\u0440\u0435\u0439 \u0438 \u0432\u0435\u0440\u0441\u0438\u044f writer.",
        "status": "Read-only диагностика путей, базы и счетчиков подключена.",
    },
]

ADMIN_SECTION_SLUGS = {section["slug"] for section in ADMIN_SECTIONS}

STYLES = """
* { box-sizing: border-box; }
body {
  margin: 0; min-height: 100vh; display: flex; align-items: center;
  justify-content: center; padding: 24px;
  font-family: -apple-system, Segoe UI, Roboto, Arial, sans-serif;
  background: linear-gradient(135deg, #eef2ff, #f8fafc); color: #0f172a;
}
.card {
  width: 100%; max-width: 520px; background: #fff; border-radius: 16px;
  padding: 32px; box-shadow: 0 20px 50px rgba(15, 23, 42, 0.12);
}
.card.wide { max-width: 900px; }
h1 { margin: 0 0 4px; font-size: 24px; }
h2.section { margin: 0 0 10px; font-size: 16px; color: #334155; }
.sub { margin: 0 0 24px; color: #64748b; }
label { display: block; margin-bottom: 16px; font-weight: 600; font-size: 14px; }
.option-toggle { display: flex; align-items: center; gap: 10px; margin-bottom: 6px; }
.option-toggle input[type=checkbox] { width: 18px; height: 18px; margin: 0; }
input[type=file], input[type=text], select, textarea {
  display: block; width: 100%; margin-top: 6px; padding: 10px 12px;
  border: 1px solid #cbd5e1; border-radius: 10px; font-size: 14px; font-weight: 400;
}
textarea { min-height: 70px; resize: vertical; font-family: inherit; }
button {
  width: 100%; margin-top: 8px; padding: 12px 16px; border: 0; border-radius: 10px;
  background: #4f46e5; color: #fff; font-size: 15px; font-weight: 600; cursor: pointer;
}
button:hover { background: #4338ca; }
.stats { margin: 0 0 24px; }
.stats div { display: flex; justify-content: space-between; padding: 8px 0;
  border-bottom: 1px solid #f1f5f9; font-size: 14px; }
.stats dt { color: #64748b; }
.stats dd { margin: 0; font-weight: 600; }
.download {
  display: block; text-align: center; padding: 12px 16px; border-radius: 10px;
  background: #16a34a; color: #fff; text-decoration: none; font-weight: 600;
}
.download:hover { background: #15803d; }
.choices { display: flex; flex-direction: column; gap: 10px; margin-bottom: 20px; }
.choice {
  display: block; padding: 12px 16px; border-radius: 10px; text-decoration: none;
  background: #eef2ff; color: #3730a3; font-weight: 600; text-align: center;
}
.choice:hover { background: #e0e7ff; }
.back { display: inline-block; margin-top: 16px; color: #4f46e5; text-decoration: none; }
.err-title { color: #b91c1c; }
.err { color: #b91c1c; font-weight: 600; }
.report {
  background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 10px; padding: 12px;
  white-space: pre-wrap; word-break: break-word; font-size: 13px; color: #334155;
}
.notice { margin-top: 16px; padding: 12px; border-radius: 10px;
  background: #fef2f2; color: #b91c1c; font-size: 14px; }
.preview-wrap { max-height: 380px; overflow: auto; border: 1px solid #e2e8f0;
  border-radius: 10px; margin-bottom: 20px; }
table.preview { border-collapse: collapse; width: 100%; font-size: 13px; }
table.preview th, table.preview td {
  padding: 7px 10px; border-bottom: 1px solid #f1f5f9; text-align: left;
  white-space: nowrap; vertical-align: top; }
table.preview th { position: sticky; top: 0; background: #f8fafc; color: #475569;
  font-weight: 600; z-index: 1; }
table.preview[data-rnmc-table] { table-layout: fixed; width: max-content; min-width: 100%; }
table.preview[data-rnmc-table] th { position: sticky; top: 0; padding-right: 16px; }
.rnmc-preview-shell table.preview[data-rnmc-table] td.path { max-width: none; }
.rnmc-col-resizer {
  position: absolute; top: 0; right: -6px; width: 12px; height: 100%;
  cursor: col-resize; user-select: none; z-index: 6; touch-action: none;
}
.rnmc-col-resizer::after {
  content: ""; position: absolute; top: 5px; bottom: 5px; left: 5px;
  width: 2px; border-radius: 999px; background: #93c5fd;
}
.rnmc-col-resizer:hover::after, .rnmc-col-resizer.active::after { background: #2563eb; width: 3px; }
body.rnmc-resizing, body.rnmc-resizing * { cursor: col-resize !important; user-select: none !important; }
table.preview td.risk { color: #b91c1c; text-align: center; font-weight: 700; }
table.preview td.wrap, table.preview th.wrap {
  white-space: normal; min-width: 260px; max-width: 520px; line-height: 1.35;
}
table.preview td.path {
  max-width: 340px; overflow: hidden; text-overflow: ellipsis;
}
.preview-wide { max-height: 560px; overflow: auto; border: 1px solid #e2e8f0;
  border-radius: 10px; margin-bottom: 16px; background: #fff; }
.tkp-grid-shell { --tkp-scale: 1; }
.tkp-table { table-layout: fixed; width: max-content; min-width: 100%; font-size: calc(13px * var(--tkp-scale)); }
.tkp-table tbody tr:nth-child(even) { background: #f8fafc; }
.tkp-table tbody tr:hover { background: #eef2ff; }
.tkp-table th { padding-right: 18px; }
.tkp-table th a { color: #334155; text-decoration: none; }
.tkp-table th a:hover { color: #4f46e5; }
.tkp-table td.tkp-name, .tkp-table td.tkp-wrap { white-space: normal; line-height: 1.4; overflow-wrap: anywhere; }
.tkp-table td.tkp-number { text-align: right; font-variant-numeric: tabular-nums; }
.tkp-column-hidden { display: none; }
.tkp-toolbar {
  display: flex; flex-wrap: wrap; gap: 8px; align-items: center; margin: 10px 0 12px;
  padding: 10px; border: 1px solid #e2e8f0; border-radius: 10px; background: #f8fafc;
}
.tkp-toolbar button { width: auto; margin: 0; padding: 8px 10px; border-radius: 8px; font-size: 13px; }
.tkp-toolbar label { width: auto; margin: 0; font-size: 12px; color: #475569; }
.tkp-toolbar select { width: auto; min-width: 120px; margin: 4px 0 0; padding: 7px 9px; border-radius: 8px; }
.tkp-columns { position: relative; }
.tkp-columns summary {
  list-style: none; padding: 8px 10px; border-radius: 8px; background: #e0e7ff;
  color: #3730a3; font-size: 13px; font-weight: 600; cursor: pointer;
}
.tkp-columns summary::-webkit-details-marker { display: none; }
.tkp-column-menu {
  position: absolute; z-index: 20; top: calc(100% + 6px); left: 0; width: min(720px, 88vw);
  max-height: 360px; overflow: auto; display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
  gap: 7px 12px; padding: 14px; border: 1px solid #cbd5e1; border-radius: 10px;
  background: #fff; box-shadow: 0 16px 36px rgba(15, 23, 42, 0.18);
}
.tkp-column-menu label { display: flex; gap: 7px; align-items: flex-start; margin: 0; font-weight: 500; }
.tkp-column-menu input { margin: 2px 0 0; }
.tkp-col-resizer {
  position: absolute; top: 0; right: -6px; width: 12px; height: 100%;
  cursor: col-resize; user-select: none; z-index: 6; touch-action: none;
}
.tkp-col-resizer::after {
  content: ""; position: absolute; top: 5px; bottom: 5px; left: 5px;
  width: 2px; border-radius: 999px; background: #93c5fd;
}
.tkp-col-resizer:hover::after, .tkp-col-resizer.active::after { background: #2563eb; width: 3px; }
body.tkp-resizing, body.tkp-resizing * { cursor: col-resize !important; user-select: none !important; }
.rnmc-preview-shell { --rnmc-preview-scale: 1; --rnmc-preview-padding: 7px 10px; }
.rnmc-preview-shell table.preview { font-size: calc(13px * var(--rnmc-preview-scale)); }
.rnmc-preview-shell table.preview th, .rnmc-preview-shell table.preview td {
  padding: var(--rnmc-preview-padding);
}
.rnmc-preview-shell.compact { --rnmc-preview-padding: 4px 7px; }
.rnmc-preview-shell.large { --rnmc-preview-padding: 10px 13px; }
.rnmc-preview-toolbar {
  display: flex; flex-wrap: wrap; gap: 8px; align-items: end; margin: 8px 0 12px;
  padding: 10px; border: 1px solid #e2e8f0; border-radius: 10px; background: #f8fafc;
}
.rnmc-preview-toolbar label { margin: 0; font-size: 12px; color: #475569; font-weight: 600; }
.rnmc-preview-toolbar input[type=search], .rnmc-preview-toolbar select {
  display: block; width: auto; min-width: 170px; margin-top: 4px; padding: 7px 9px;
  border-radius: 8px; font-size: 13px;
}
.rnmc-preview-toolbar button {
  width: auto; margin: 0; padding: 8px 10px; border-radius: 8px; font-size: 13px;
  background: #e0e7ff; color: #3730a3;
}
.rnmc-preview-toolbar button:hover { background: #c7d2fe; }
.rnmc-preview-toolbar .rnmc-toggle { display: flex; gap: 6px; align-items: center; padding: 7px 0; }
.rnmc-preview-toolbar input[type=checkbox] { margin: 0; }
.rnmc-filter-count { color: #64748b; font-size: 12px; padding: 8px 0 0; }
.rnmc-coef-input {
  width: 96px; min-width: 84px; padding: 5px 7px; border: 1px solid #cbd5e1;
  border-radius: 7px; font-size: 13px; background: #fff;
}
.rnmc-coef-input:focus { outline: 2px solid #c7d2fe; border-color: #818cf8; }
.rnmc-hidden-row { display: none; }
.card.wide { max-width: min(1600px, 98vw); }
.rnmc-tabs { margin-top: 14px; }
.rnmc-tab-input { position: absolute; opacity: 0; pointer-events: none; }
.rnmc-tab-labels { display: flex; flex-wrap: wrap; gap: 8px; margin: 0 0 12px; }
.rnmc-tab-labels label {
  width: auto; margin: 0; padding: 8px 12px; border-radius: 999px;
  background: #eef2ff; color: #3730a3; font-size: 13px; cursor: pointer;
}
.rnmc-tab-panel { display: none; }
#rnmc-preview-tab-summary:checked ~ .rnmc-tab-labels label[for=rnmc-preview-tab-summary],
#rnmc-preview-tab-files:checked ~ .rnmc-tab-labels label[for=rnmc-preview-tab-files],
#rnmc-preview-tab-metadata:checked ~ .rnmc-tab-labels label[for=rnmc-preview-tab-metadata],
#rnmc-preview-tab-headers:checked ~ .rnmc-tab-labels label[for=rnmc-preview-tab-headers],
#rnmc-preview-tab-rows:checked ~ .rnmc-tab-labels label[for=rnmc-preview-tab-rows] {
  background: #4f46e5; color: #fff;
}
#rnmc-preview-tab-summary:checked ~ .rnmc-tab-panels #rnmc-preview-panel-summary,
#rnmc-preview-tab-files:checked ~ .rnmc-tab-panels #rnmc-preview-panel-files,
#rnmc-preview-tab-metadata:checked ~ .rnmc-tab-panels #rnmc-preview-panel-metadata,
#rnmc-preview-tab-headers:checked ~ .rnmc-tab-panels #rnmc-preview-panel-headers,
#rnmc-preview-tab-rows:checked ~ .rnmc-tab-panels #rnmc-preview-panel-rows {
  display: block;
}
.status-pill { display: inline-block; padding: 3px 7px; border-radius: 999px;
  background: #f1f5f9; color: #334155; font-size: 12px; font-weight: 600; }
.status-pill.ok { background: #ecfdf5; color: #047857; }
.status-pill.warn { background: #fff7ed; color: #c2410c; }
.catalog-editor-form { margin: 0; }
.catalog-filter-grid {
  display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
  gap: 10px; align-items: end; margin-bottom: 12px;
}
.catalog-filter-grid label { margin: 0; }
.catalog-actions {
  display: flex; flex-wrap: wrap; gap: 8px; align-items: end; margin: 10px 0 12px;
  padding: 10px; border: 1px solid #e2e8f0; border-radius: 10px; background: #f8fafc;
}
.catalog-actions label { width: auto; margin: 0; min-width: 150px; font-size: 12px; color: #475569; }
.catalog-actions select, .catalog-actions input[type=text] { margin-top: 4px; padding: 7px 9px; border-radius: 8px; }
.catalog-actions button { width: auto; margin: 0; padding: 8px 10px; border-radius: 8px; font-size: 13px; }
.catalog-table input[type=text], .catalog-table input[type=number] {
  min-width: 86px; width: 100%; margin: 0; padding: 5px 6px; border-radius: 6px; font-size: 12px;
}
.catalog-table textarea { min-width: 260px; min-height: 42px; margin: 0; padding: 5px 6px; border-radius: 6px; font-size: 12px; }
.catalog-table .short-cell { min-width: 84px; }
.catalog-table .number-cell { min-width: 96px; }
.catalog-table .work-cell { min-width: 320px; }
.catalog-table .file-cell { min-width: 220px; }
.catalog-table button { width: auto; margin: 2px 0; padding: 6px 8px; font-size: 12px; border-radius: 7px; }
.catalog-table button.danger { background: #dc2626; }
.catalog-table button.danger:hover { background: #b91c1c; }
.catalog-table[data-catalog-table] { table-layout: fixed; width: max-content; min-width: 100%; }
.catalog-table[data-catalog-table] th { position: sticky; padding-right: 16px; }
.catalog-table[data-catalog-table] td { overflow: hidden; }
.catalog-table[data-catalog-table] input[type=text],
.catalog-table[data-catalog-table] input[type=number],
.catalog-table[data-catalog-table] textarea { min-width: 0; width: 100%; }
.catalog-table[data-catalog-table] .short-cell,
.catalog-table[data-catalog-table] .number-cell,
.catalog-table[data-catalog-table] .work-cell,
.catalog-table[data-catalog-table] .file-cell { min-width: 0; }
.catalog-col-resizer {
  position: absolute; top: 0; right: -6px; width: 12px; height: 100%;
  cursor: col-resize; user-select: none; z-index: 6; touch-action: none;
}
.catalog-col-resizer::after {
  content: ""; position: absolute; top: 5px; bottom: 5px; left: 5px;
  width: 2px; border-radius: 999px; background: #93c5fd;
}
.catalog-col-resizer:hover::after, .catalog-col-resizer.active::after {
  background: #2563eb; width: 3px;
}
body.catalog-resizing, body.catalog-resizing * {
  cursor: col-resize !important; user-select: none !important;
}
.rnmc-exclusion-check { width: 18px; height: 18px; margin: 0; }
.rnmc-row-range { min-width: 150px; margin: 0 !important; padding: 6px 8px !important; }
.rnmc-exclusion-summary {
  margin: 10px 0; padding: 10px 12px; border-radius: 10px;
  background: #eff6ff; color: #1e40af; font-size: 13px;
}
.catalog-pager { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; margin: 10px 0; color: #475569; }
.catalog-pager a { padding: 7px 10px; border-radius: 8px; background: #eef2ff; color: #3730a3; text-decoration: none; font-weight: 600; }
.catalog-warning { padding: 10px; margin: 10px 0; background: #fffbeb; color: #92400e; border-radius: 10px; }
.correction-status { display: inline-block; padding: 4px 8px; border-radius: 999px;
  font-size: 12px; font-weight: 700; white-space: nowrap; }
.correction-status.pending { background: #fff7ed; color: #c2410c; }
.correction-status.approved { background: #ecfdf5; color: #047857; }
.correction-status.rejected { background: #fef2f2; color: #b91c1c; }
.correction-change { margin: 0 0 5px; line-height: 1.35; }
.correction-change strong { color: #334155; }
.correction-events { min-width: 260px; }
.correction-events summary { cursor: pointer; color: #4f46e5; font-weight: 600; }
.correction-event { padding: 5px 0; border-bottom: 1px solid #f1f5f9; white-space: normal; }
.correction-review-form { min-width: 260px; }
.correction-review-form input { margin: 0 0 5px; min-width: 240px; }
.correction-review-form .review-comment-help { display: block; margin: 0 0 5px; color: #64748b; font-size: 12px; }
.correction-review-form button { width: auto; display: inline-block; margin: 2px; padding: 6px 9px; }
.correction-review-form button.reject { background: #dc2626; }
.correction-bulk-review {
  display: flex; flex-wrap: wrap; gap: 8px; align-items: end; margin: 10px 0 12px;
  padding: 10px; border: 1px solid #e2e8f0; border-radius: 10px; background: #f8fafc;
}
.correction-bulk-copy { margin-right: auto; min-width: 190px; }
.correction-bulk-copy strong { display: block; font-size: 13px; color: #334155; }
.correction-bulk-copy span { display: block; margin-top: 2px; font-size: 12px; color: #64748b; }
.correction-bulk-comment { width: min(320px, 100%); margin: 0; font-size: 12px; color: #475569; }
.correction-bulk-comment input[type=text] { width: 100%; margin: 4px 0 0; padding: 7px 9px; border-radius: 8px; }
.correction-bulk-review button { width: auto; margin: 0; padding: 8px 11px; border-radius: 8px; font-size: 13px; }
.correction-bulk-review button.reject { background: #dc2626; }
.correction-bulk-review button.reject:hover { background: #b91c1c; }
.correction-select-col { width: 42px; min-width: 42px; text-align: center !important; }
.correction-select { width: 18px; height: 18px; margin: 0; cursor: pointer; }
.muted { color: #94a3b8; font-size: 12px; padding: 8px 10px; margin: 0; }
.maintenance-tools { margin-top: 18px; border-top: 1px solid #e2e8f0; padding-top: 12px; }
.maintenance-tools summary { cursor: pointer; color: #64748b; font-size: 13px; font-weight: 600; }
.maintenance-tools-body { margin-top: 10px; padding: 10px; border: 1px solid #fee2e2; border-radius: 10px; background: #fffafa; }
button.danger-small { width: auto; margin: 0; padding: 6px 9px; border-radius: 7px; font-size: 12px; background: #b91c1c; }
button.danger-small:hover { background: #991b1b; }
.build { margin-top: 20px; font-size: 12px; color: #94a3b8; text-align: center; }
.admin-nav {
  display: flex;
  flex-wrap: wrap;
  gap: 8px;
  margin: 0 0 24px;
}
.admin-nav-link {
  display: inline-block;
  padding: 8px 10px;
  border-radius: 999px;
  background: #eef2ff;
  color: #3730a3;
  text-decoration: none;
  font-size: 13px;
  font-weight: 600;
}
.admin-nav-link:hover { background: #e0e7ff; }
.admin-nav-link.active { background: #4f46e5; color: #fff; }
.admin-grid {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 12px;
}
.admin-card {
  display: block;
  padding: 16px;
  border: 1px solid #e2e8f0;
  border-radius: 14px;
  background: #f8fafc;
  color: #0f172a;
  text-decoration: none;
}
.admin-card:hover { border-color: #c7d2fe; background: #eef2ff; }
.admin-card strong { display: block; margin-bottom: 8px; color: #1e293b; }
.admin-card span {
  display: block;
  color: #64748b;
  font-size: 13px;
  line-height: 1.35;
}
.admin-panel {
  padding: 16px;
  border: 1px solid #e2e8f0;
  border-radius: 14px;
  background: #f8fafc;
}
.admin-form {
  margin: 16px 0 20px; padding: 14px; border: 1px solid #e2e8f0;
  border-radius: 12px; background: #fff;
}
.admin-section-head { margin-bottom: 14px; }
.admin-section-head p { margin: 4px 0 0; }
.admin-action-grid {
  display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 12px;
  align-items: start;
}
.admin-action-card { margin: 0; height: 100%; }
.admin-step-list { margin: 0; padding-left: 20px; color: #475569; font-size: 14px; line-height: 1.55; }
.admin-primary-action { margin-top: 12px; }
.admin-confirm-box {
  margin: 12px 0 20px; padding: 14px; border: 1px solid #bbf7d0;
  border-radius: 12px; background: #f0fdf4;
}
.admin-confirm-box form { margin: 0; }
.admin-confirm-box button { width: auto; min-width: 220px; }
@media (max-width: 760px) {
  .admin-grid, .admin-action-grid { grid-template-columns: 1fr; }
}
.admin-section-head { margin-bottom: 14px; }
.admin-section-head p { margin: 4px 0 0; }
.admin-action-grid {
  display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 12px;
  align-items: start;
}
.admin-action-card { margin: 0; height: 100%; }
.admin-step-list { margin: 0; padding-left: 20px; color: #475569; font-size: 14px; line-height: 1.55; }
.admin-primary-action { margin-top: 12px; }
.admin-confirm-box {
  margin: 12px 0 20px; padding: 14px; border: 1px solid #bbf7d0;
  border-radius: 12px; background: #f0fdf4;
}
.admin-confirm-box form { margin: 0; }
.admin-confirm-box button { width: auto; min-width: 220px; }
@media (max-width: 760px) {
  .admin-grid, .admin-action-grid { grid-template-columns: 1fr; }
}
.table-action { margin: 0; }
.table-action button { width: auto; margin: 0; padding: 7px 10px; font-size: 12px; }
.notice-ok {
  margin-top: 14px; padding: 12px; border-radius: 10px;
  background: #ecfdf5; color: #047857; font-size: 14px;
}
.notice-soft {
  margin-top: 14px;
  padding: 12px;
  border-radius: 10px;
  background: #eef2ff;
  color: #3730a3;
  font-size: 14px;
}

"""


def writer_build_stamp() -> str:
    """Human-readable stamp so the UI shows whether the server picked up new code."""
    modified = datetime.fromtimestamp(_WRITER_MODULE.stat().st_mtime, tz=timezone.utc)
    return modified.strftime("%Y-%m-%d %H:%M UTC")


def macro_status_label() -> str:
    """Show whether Name_Exclusions from the autopodbor workbook is loaded."""
    settings = load_default_macro_settings()
    if settings.workbook_path is None:
        return "\u043d\u0435 \u043d\u0430\u0439\u0434\u0435\u043d (\u043f\u0440\u043e\u0432\u0435\u0440\u044c\u0442\u0435 data/config/macro.json)"
    count = len(settings.name_exclusion_rules)
    return f"{count} \u043f\u0440\u0430\u0432\u0438\u043b ({html.escape(settings.workbook_path.name)})"


def _macro_exclusion_label(outcome: RunAndWriteResult) -> str:
    if outcome.name_exclusion_rule_count <= 0 and outcome.macro_workbook is None:
        return ""
    if outcome.macro_workbook is None:
        return str(outcome.name_exclusion_rule_count)
    return f"{outcome.name_exclusion_rule_count} ({outcome.macro_workbook.name})"


def _catalog_source_label(outcome: RunAndWriteResult) -> str:
    if not outcome.catalog_source:
        return ""
    if outcome.catalog_source.startswith("database:"):
        source_name = outcome.catalog_source.split(":", 1)[1]
        return f"{outcome.catalog_row_count} \u0441\u0442\u0440\u043e\u043a \u0438\u0437 \u0411\u0414 ({source_name})"
    if outcome.catalog_source.startswith("file:"):
        file_name = outcome.catalog_source.split(":", 1)[1]
        return f"{outcome.catalog_row_count} \u0441\u0442\u0440\u043e\u043a \u0438\u0437 \u0444\u0430\u0439\u043b\u0430 ({file_name})"
    return f"{outcome.catalog_row_count} ({outcome.catalog_source})"


def render(template_name: str, **context: str) -> str:
    text = (TEMPLATES_DIR / template_name).read_text(encoding="utf-8")
    context.update(product_name=PRODUCT_NAME, brand_head=BRAND_HEAD, brand_home=HOME_LINK, brand_mark=MARK)
    context.setdefault("styles", STYLES)
    context.setdefault("message", "")
    context.setdefault("detail", "")
    context.setdefault("preview", "")
    context.setdefault("build_stamp", writer_build_stamp())
    context.setdefault("macro_status", macro_status_label())
    context.setdefault("catalog_status", html.escape(catalog_status_label()))
    context.setdefault("catalog_required", "" if database_has_catalog() else "required")
    return Template(text).safe_substitute(context)


def render_index(notice: str | None = None) -> str:
    message = "" if not notice else f'<p class="notice">{html.escape(notice)}</p>'
    return render("index.html", message=message)


def render_error(title: str, message: str, detail: str = "") -> str:
    return render(
        "error.html",
        title=html.escape(title),
        message=html.escape(message),
        detail=html.escape(detail),
    )


def render_choice(token: str, candidates: list[str]) -> str:
    buttons = "\n".join(
        f'<a class="choice" href="/run?token={quote(token)}&sheet={quote(title)}">'
        f"{html.escape(title)}</a>"
        for title in candidates
    )
    return render("choose_sheet.html", sheet_buttons=buttons)


def render_confirm(
    token: str,
    sheet_title: str,
    *,
    region_value: str,
    region_method: str | None,
    coefficient_value: float | str,
    coefficient_method: str,
    use_tkp_analogs: bool = False,
    compatible_code_families_enabled: bool = False,
    unit_filter_enabled: bool = True,
    demontazh_filter_enabled: bool = True,
    error: str | None = None,
    evidence_message: str | None = None,
) -> str:
    """Region/coefficient confirmation screen shown before the real run."""
    region_source = (
        "\u043d\u0435 \u043d\u0430\u0439\u0434\u0435\u043d \u0432 \u0444\u0430\u0439\u043b\u0435, \u0432\u0432\u0435\u0434\u0438\u0442\u0435 \u0432\u0440\u0443\u0447\u043d\u0443\u044e"
        if not region_method
        else "\u043d\u0430\u0439\u0434\u0435\u043d \u0430\u0432\u0442\u043e\u043c\u0430\u0442\u0438\u0447\u0435\u0441\u043a\u0438"
    )
    coefficient_source = COEFFICIENT_METHOD_LABELS.get(coefficient_method, coefficient_method)

    warning = ""
    if coefficient_method == "default":
        warning = (
            '<p class="notice">\u26a0 \u041a\u043e\u044d\u0444\u0444\u0438\u0446\u0438\u0435\u043d\u0442 '
            '\u043d\u0435 \u043d\u0430\u0439\u0434\u0435\u043d \u0432 \u0444\u0430\u0439\u043b\u0435 '
            '(\u043d\u0435\u0442 \u043f\u043e\u0434\u043f\u0438\u0441\u0438 \u00ab\u0420\u0435\u0433\u0438\u043e\u043d:\u00bb/'
            '\u00ab\u041a\u043e\u044d\u0444\u0444\u0438\u0446\u0438\u0435\u043d\u0442:\u00bb \u0438\u043b\u0438 '
            '\u043e\u043d\u0430 \u043d\u0435 \u0440\u0430\u0441\u043f\u043e\u0437\u043d\u0430\u043d\u0430). '
            '\u041f\u0440\u0438\u043c\u0435\u043d\u0451\u043d 1.0 \u043f\u043e \u0443\u043c\u043e\u043b\u0447\u0430\u043d\u0438\u044e '
            '\u2014 \u043f\u0440\u043e\u0432\u0435\u0440\u044c\u0442\u0435 \u0438 \u0432\u0432\u0435\u0434\u0438\u0442\u0435 '
            '\u043f\u0440\u0430\u0432\u0438\u043b\u044c\u043d\u043e\u0435 \u0437\u043d\u0430\u0447\u0435\u043d\u0438\u0435 \u043d\u0438\u0436\u0435.</p>'
        )
    if error:
        warning += f'<p class="notice">{html.escape(error)}</p>'
    if evidence_message:
        warning += f'<p class="notice">{html.escape(evidence_message)}</p>'

    return render(
        "confirm.html",
        token=html.escape(token),
        sheet=html.escape(sheet_title),
        sheet_display=html.escape(sheet_title),
        region_value=html.escape(region_value),
        region_source=region_source,
        coefficient_value=html.escape(
            coefficient_value if isinstance(coefficient_value, str) else f"{coefficient_value:g}"
        ),
        coefficient_source=coefficient_source,
        warning=warning,
        tkp_checked="checked" if use_tkp_analogs else "",
        code_families_checked=(
            "checked" if compatible_code_families_enabled else ""
        ),
        ignore_unit_checked="checked" if not unit_filter_enabled else "",
        ignore_demolition_checked=(
            "checked" if not demontazh_filter_enabled else ""
        ),
    )


PREVIEW_ROW_LIMIT = 200


def _fmt_number(value: object) -> str:
    if isinstance(value, bool):
        return html.escape(str(value))
    if isinstance(value, (int, float)):
        return f"{value:g}"
    return html.escape("" if value is None else str(value))


def _render_preview(rows: list) -> str:
    header = (
        "<tr><th>#</th><th>\u041a\u043e\u0434</th><th>\u0415\u0434.</th>"
        "<th>\u0411\u0430\u0437. \u0446\u0435\u043d\u0430</th>"
        "<th>\u0420\u0435\u043a\u043e\u043c. \u0446\u0435\u043d\u0430</th>"
        "<th>\u0410\u043d\u0430\u043b\u043e\u0433\u043e\u0432</th>"
        "<th>\u0420\u0438\u0441\u043a</th></tr>"
    )
    body = []
    for row in rows[:PREVIEW_ROW_LIMIT]:
        estimate_row = row.estimate_row
        risk_mark = "\u26a0" if row.risk_result.is_flagged else ""
        body.append(
            "<tr>"
            f"<td>{row.row_index}</td>"
            f"<td>{html.escape('' if estimate_row.code is None else str(estimate_row.code))}</td>"
            f"<td>{html.escape('' if estimate_row.unit is None else str(estimate_row.unit))}</td>"
            f"<td>{_fmt_number(estimate_row.base_price)}</td>"
            f"<td>{_fmt_number(row.recommended_price)}</td>"
            f"<td>{len(row.analogs)}</td>"
            f'<td class="risk">{risk_mark}</td>'
            "</tr>"
        )

    table = f'<table class="preview">{header}{"".join(body)}</table>'
    if len(rows) > PREVIEW_ROW_LIMIT:
        table += (
            f'<p class="muted">\u043f\u043e\u043a\u0430\u0437\u0430\u043d\u044b '
            f"\u043f\u0435\u0440\u0432\u044b\u0435 {PREVIEW_ROW_LIMIT} \u0438\u0437 {len(rows)} "
            "\u0441\u0442\u0440\u043e\u043a</p>"
        )
    return table


def render_result(token: str, output_name: str, outcome: RunAndWriteResult) -> str:
    result = outcome.result
    method_label = READ_METHOD_LABELS.get(outcome.read_method, outcome.read_method)
    exclusion_label = _macro_exclusion_label(outcome)
    catalog_label = _catalog_source_label(outcome)
    rows = [
        ("\u041b\u0438\u0441\u0442", outcome.sheet_title),
        ("\u0421\u043f\u043e\u0441\u043e\u0431 \u0447\u0442\u0435\u043d\u0438\u044f", method_label),
        ("\u0421\u0442\u0440\u043e\u043a \u0441\u043c\u0435\u0442\u044b \u043e\u0431\u0440\u0430\u0431\u043e\u0442\u0430\u043d\u043e", str(len(result.rows))),
        ("\u0421 \u043f\u043e\u0434\u043e\u0431\u0440\u0430\u043d\u043d\u044b\u043c\u0438 \u0430\u043d\u0430\u043b\u043e\u0433\u0430\u043c\u0438", str(result.matched_row_count)),
        ("\u041e\u0442\u043c\u0435\u0447\u0435\u043d\u043e \u043d\u0430 \u043f\u0440\u043e\u0432\u0435\u0440\u043a\u0443 (\u0440\u0438\u0441\u043a)", str(result.flagged_row_count)),
        ("\u0420\u0435\u0433\u0438\u043e\u043d\u0430\u043b\u044c\u043d\u044b\u0439 \u043a\u043e\u044d\u0444\u0444\u0438\u0446\u0438\u0435\u043d\u0442", f"{outcome.regional_coefficient:g}"),
        (
            "\u041f\u043e\u0440\u043e\u0433 ratio (max/min)",
            f"{DEFAULT_PRICE_SPREAD_LIMIT:g} (\u043a\u0440\u0430\u0441\u043d\u044b\u0439 \u043f\u0440\u0438 ratio \u2265 \u044d\u0442\u043e\u0433\u043e)",
        ),
        ("\u0417\u0430\u043f\u0438\u0441\u0430\u043d\u043e \u0441\u0442\u0440\u043e\u043a \u0432 \u0444\u0430\u0439\u043b", str(outcome.write_report.written_rows)),
        (
            "\u041a\u043e\u043b\u043e\u043d\u043a\u0438 \u0432\u044b\u0432\u043e\u0434\u0430",
            f"/\u041a\u0420={outcome.write_report.code_kr_column}, "
            f"\u0440\u0430\u0437\u0434\u0435\u043b={outcome.write_report.section_column}, "
            f"\u043e\u0442\u043a\u043b\u043e\u043d\u0435\u043d\u0438\u0435={outcome.write_report.deviation_column}, "
            f"min={outcome.write_report.min_price_column}, "
            f"max={outcome.write_report.max_price_column}, "
            f"\u0430\u043d\u0430\u043b\u043e\u0433\u0438={outcome.write_report.analog_start_column}",
        ),
        (
            "\u0412\u0435\u0440\u0441\u0438\u044f writer",
            writer_build_stamp(),
        ),
    ]
    if outcome.tkp_enabled:
        rows.insert(6, (
            "\u0410\u043d\u0430\u043b\u043e\u0433\u0438 \u0438\u0437 \u0422\u041a\u041f",
            f"\u0432\u043a\u043b\u044e\u0447\u0435\u043d\u044b, \u043f\u043e\u0434\u043e\u0431\u0440\u0430\u043d\u043e {result.tkp_matched_analog_count} "
            f"\u043f\u0430\u0440 \u0420\u041d\u041c\u0426/\u0422\u041a\u041f \u0432 {result.tkp_matched_row_count} \u0441\u0442\u0440\u043e\u043a\u0430\u0445; "
            f"\u043a\u0430\u0442\u0430\u043b\u043e\u0433 \u0422\u041a\u041f: {outcome.tkp_catalog_row_count}; "
            f"\u043c\u043e\u0434\u0435\u043b\u044c: {outcome.tkp_semantic_model or 'lexical fallback'}",
        ))
    if catalog_label:
        rows.insert(1, ("\u0411\u0430\u0437\u0430 \u0430\u043d\u0430\u043b\u043e\u0433\u043e\u0432", catalog_label))
    if exclusion_label:
        rows.insert(3, (
            "Name_Exclusions",
            exclusion_label,
        ))
    stats = "\n".join(
        f"<div><dt>{html.escape(label)}</dt><dd>{html.escape(value)}</dd></div>"
        for label, value in rows
    )
    return render(
        "result.html",
        stats=stats,
        preview=_render_preview(result.rows),
        download_url=f"/download?token={quote(token)}",
        filename=html.escape(output_name),
    )


def render_admin_index() -> str:
    cards = "\n".join(_render_admin_card(section) for section in ADMIN_SECTIONS)
    return render(
        "admin.html",
        title="\u0410\u0434\u043c\u0438\u043d\u043a\u0430",
        subtitle="\u0423\u043f\u0440\u0430\u0432\u043b\u0435\u043d\u0438\u0435 \u0438\u0441\u0442\u043e\u0447\u043d\u0438\u043a\u0430\u043c\u0438, \u043f\u0440\u043e\u0432\u0435\u0440\u043a\u0430\u043c\u0438 \u0438 \u043d\u0430\u0441\u0442\u0440\u043e\u0439\u043a\u0430\u043c\u0438 \u0430\u0432\u0442\u043e\u043f\u043e\u0434\u0431\u043e\u0440\u0449\u0438\u043a\u0430.",
        admin_nav=_render_admin_nav(active_slug=""),
        content=f'<div class="admin-grid">{cards}</div>',
    )



def render_admin_sources(sources: list[CatalogSource]) -> str:
    content = (
        '<section class="admin-panel">'
        '<h2 class="section">\u0418\u0441\u0442\u043e\u0447\u043d\u0438\u043a\u0438 \u0431\u0430\u0437\u044b</h2>'
        '<p>\u0418\u0441\u0442\u043e\u0447\u043d\u0438\u043a\u0438 \u043d\u0443\u0436\u043d\u044b, \u0447\u0442\u043e\u0431\u044b \u043d\u0435 \u0441\u043c\u0435\u0448\u0438\u0432\u0430\u0442\u044c \u0434\u0430\u043d\u043d\u044b\u0435 \u0420\u041d\u041c\u0426, \u0422\u041a\u041f, \u0440\u0443\u0447\u043d\u044b\u0435 \u0430\u043d\u0430\u043b\u043e\u0433\u0438, \u043f\u0440\u0430\u0439\u0441\u044b \u0438 \u0434\u0440\u0443\u0433\u0438\u0435 \u0438\u0441\u0442\u043e\u0447\u043d\u0438\u043a\u0438.</p>'
        f'{_render_catalog_source_table(sources)}'
        '</section>'
    )
    return render(
        "admin.html",
        title="\u0418\u0441\u0442\u043e\u0447\u043d\u0438\u043a\u0438 \u0431\u0430\u0437\u044b",
        subtitle="\u0420\u0430\u0437\u0434\u0435\u043b \u0430\u0434\u043c\u0438\u043d\u0438\u0441\u0442\u0440\u0438\u0440\u043e\u0432\u0430\u043d\u0438\u044f \u0430\u0432\u0442\u043e\u043f\u043e\u0434\u0431\u043e\u0440\u0449\u0438\u043a\u0430.",
        admin_nav=_render_admin_nav(active_slug="sources"),
        content=content,
    )


def _render_catalog_source_table(sources: list[CatalogSource]) -> str:
    if not sources:
        return '<p class="muted">\u0418\u0441\u0442\u043e\u0447\u043d\u0438\u043a\u0438 \u043f\u043e\u043a\u0430 \u043d\u0435 \u0434\u043e\u0431\u0430\u0432\u043b\u0435\u043d\u044b.</p>'

    header = (
        '<table class="preview"><thead><tr>'
        '<th>ID</th>'
        '<th>\u041d\u0430\u0437\u0432\u0430\u043d\u0438\u0435</th>'
        '<th>\u0422\u0438\u043f</th>'
        '<th>\u0421\u0442\u0440\u043e\u043a</th>'
        '<th>\u0421\u043e\u0437\u0434\u0430\u043d</th>'
        '</tr></thead><tbody>'
    )
    rows = []
    for source in sources:
        rows.append(
            '<tr>'
            f'<td>{source.id}</td>'
            f'<td>{html.escape(source.name)}</td>'
            f'<td>{html.escape(source.kind)}</td>'
            f'<td>{source.item_count}</td>'
            f'<td>{html.escape(source.created_at)}</td>'
            '</tr>'
        )
    return header + ''.join(rows) + '</tbody></table>'

def render_admin_catalog(
    catalog_page: CatalogEditorPage,
    *,
    notice: str = "",
    error: str = "",
    return_url: str = "/admin/catalog",
) -> str:
    notice_html = f'<p class="notice-ok">{html.escape(notice)}</p>' if notice else ""
    error_html = f'<p class="notice">{html.escape(error)}</p>' if error else ""
    content = (
        '<section class="admin-panel">'
        '<h2 class="section">Каталог аналогов</h2>'
        '<p>Здесь можно смотреть строки каталога и готовить экспертные корректировки.</p>'
        '<p class="catalog-warning">Сохранение, групповое изменение и удаление создают заявку в журнале. '
        'До согласования старшим специалистом данные базы не меняются.</p>'
        f'{notice_html}'
        f'{error_html}'
        f'{_render_catalog_editor_filters(catalog_page)}'
        f'{_render_catalog_editor_pager(catalog_page)}'
        f'{_render_catalog_editor_table(catalog_page, return_url)}'
        f'{_render_catalog_editor_pager(catalog_page)}'
        '</section>'
    )
    return render(
        "admin.html",
        title="Каталог аналогов",
        subtitle="Редактор строк базы аналогов.",
        admin_nav=_render_admin_nav(active_slug="catalog"),
        content=content,
    )


def _render_catalog_clear_form(total_rows: int) -> str:
    return (
        '<details class="maintenance-tools">'
        '<summary>Служебные действия</summary>'
        '<div class="maintenance-tools-body">'
        '<p class="muted">Полная очистка нужна только перед пересборкой каталога. '
        f'Сейчас строк: {total_rows}.</p>'
        '<form action="/admin/catalog/clear" method="post" '
        'onsubmit="return prompt(\'Для подтверждения введите ОЧИСТИТЬ\') === \'ОЧИСТИТЬ\';">'
        '<input type="hidden" name="confirmation" value="clear_catalog">'
        '<button class="danger-small" type="submit">Очистить каталог</button>'
        '</form>'
        '</div>'
        '</details>'
    )


def _render_catalog_editor_filters(catalog_page: CatalogEditorPage) -> str:
    filters = catalog_page.filters
    def val(name: str) -> str:
        return html.escape(filters.get(name, ""), quote=True)

    return (
        '<form class="admin-form" action="/admin/catalog" method="get">'
        '<h2 class="section">Фильтры</h2>'
        '<div class="catalog-filter-grid">'
        f'<label>Общий поиск<input type="text" name="q" value="{val("q")}" placeholder="работа, код, файл, регион"></label>'
        f'<label>Источник<input type="text" name="source" value="{val("source")}" placeholder="rnmc_zip_upload"></label>'
        f'<label>Регион<input type="text" name="region" value="{val("region")}"></label>'
        f'<label>Задача<input type="text" name="task_id" value="{val("task_id")}"></label>'
        f'<label>Код<input type="text" name="code" value="{val("code")}"></label>'
        f'<label>Ед.<input type="text" name="unit" value="{val("unit")}"></label>'
        f'<label>Файл<input type="text" name="filename" value="{val("filename")}"></label>'
        f'<label>Строк на странице<select name="page_size">{_catalog_page_size_options(catalog_page.page_size)}</select></label>'
        '</div>'
        '<button type="submit">Применить фильтры</button>'
        '<a class="back" href="/admin/catalog">Очистить фильтры</a>'
        f'<a class="back" href="{html.escape(_catalog_export_url(filters))}">⬇ Экспорт в Excel (с текущими фильтрами)</a>'
        '</form>'
    )


def _catalog_export_url(filters: dict[str, str]) -> str:
    params = {key: value for key, value in filters.items() if value}
    return "/admin/catalog/export" + (f"?{urlencode(params)}" if params else "")


def _catalog_page_size_options(current: int) -> str:
    options = []
    for value in [50, 100, 200, 500]:
        selected = " selected" if int(current) == value else ""
        options.append(f'<option value="{value}"{selected}>{value}</option>')
    return "".join(options)


def _render_catalog_editor_pager(catalog_page: CatalogEditorPage) -> str:
    parts = [
        f'<strong>Всего строк: {catalog_page.total_rows}</strong>',
        f'<span>Страница {catalog_page.page} из {catalog_page.total_pages}</span>',
    ]
    if catalog_page.page > 1:
        parts.append(f'<a href="{html.escape(_catalog_editor_url(catalog_page, catalog_page.page - 1))}">← Назад</a>')
    if catalog_page.page < catalog_page.total_pages:
        parts.append(f'<a href="{html.escape(_catalog_editor_url(catalog_page, catalog_page.page + 1))}">Вперед →</a>')
    return '<div class="catalog-pager">' + "".join(parts) + '</div>'


def _catalog_editor_url(catalog_page: CatalogEditorPage, page: int) -> str:
    params = {key: value for key, value in catalog_page.filters.items() if value}
    params["page"] = str(page)
    params["page_size"] = str(catalog_page.page_size)
    return "/admin/catalog?" + urlencode(params)


def _render_catalog_editor_table(catalog_page: CatalogEditorPage, return_url: str) -> str:
    if not catalog_page.rows:
        return '<p class="muted">Строки каталога по заданным фильтрам не найдены.</p>'

    escaped_return_url = html.escape(return_url, quote=True)
    row_forms = "".join(
        (
            f'<form id="catalog-row-form-{row.id}" method="post">'
            f'<input type="hidden" name="return_url" value="{escaped_return_url}">'
            '</form>'
        )
        for row in catalog_page.rows
    )
    header = (
        f'{row_forms}'
        '<form id="catalog-bulk-form" class="catalog-editor-form" method="post">'
        f'<input type="hidden" name="return_url" value="{escaped_return_url}">'
        '<div class="catalog-actions">'
        '<label><input type="checkbox" onclick="document.querySelectorAll(\'.catalog-row-check\').forEach(cb => cb.checked = this.checked)"> Выделить все на странице</label>'
        '<label>Действие<select name="bulk_action"><option value="update">Изменить поле</option><option value="delete">Удалить выделенные</option></select></label>'
        f'<label>Поле<select name="bulk_field">{_catalog_bulk_field_options()}</select></label>'
        '<label>Операция<select name="bulk_operation"><option value="set">Заменить</option><option value="add">Прибавить</option><option value="multiply">Умножить</option></select></label>'
        '<label>Значение<input type="text" name="bulk_value" placeholder="например 1,2"></label>'
        '<label>Обоснование<input type="text" name="bulk_reason" placeholder="обязательное обоснование" required></label>'
        '<button type="submit" formaction="/admin/catalog/bulk" onclick="return prepareCatalogBulkAction(this.form)">Отправить на согласование</button>'
        '<button type="button" data-catalog-reset-widths>Сбросить ширины</button>'
        '</div>'
        f'{_render_catalog_bulk_confirm_script()}'
        '<div class="preview-wide">'
        '<table class="preview catalog-table" data-catalog-table="analogs"><thead><tr>'
        '<th></th><th>ID</th><th>Источник</th><th>Регион</th><th>Задача</th><th>Код</th><th>Ед.</th>'
        '<th>Кол-во</th><th>Цена раб.</th><th>Цена ориг.</th><th>Цена ZLVL</th><th>Итого</th><th>ТЗ ед.</th><th>ТЗ всего</th>'
        '<th>ТЗм ед.</th><th>ТЗм всего</th><th>Коэф.</th><th>ЛСР</th><th>Начало</th><th>Окончание</th><th class="wrap">Работа</th>'
        '<th>Папка</th><th>Файл</th><th>Excel row</th><th>Обоснование</th><th>Действия</th>'
        '</tr></thead><tbody>'
    )
    rows = "".join(_render_catalog_editor_row(row) for row in catalog_page.rows)
    return (
        header
        + rows
        + '</tbody></table></div></form>'
        + _render_catalog_column_width_script()
    )



def _render_catalog_bulk_confirm_script() -> str:
    return """
<script>
function prepareCatalogBulkAction(form) {
  if (!confirmCatalogBulkAction(form)) {
    return false;
  }
  form.querySelectorAll('tbody input:not(.catalog-row-check), tbody textarea').forEach(field => {
    field.disabled = true;
  });
  return true;
}

function confirmCatalogBulkAction(form) {
  const checked = Array.from(form.querySelectorAll('.catalog-row-check:checked'));
  if (checked.length === 0) {
    alert('Выберите хотя бы одну строку каталога.');
    return false;
  }
  if (checked.length < 2) {
    return true;
  }
  const actionSelect = form.querySelector('[name="bulk_action"]');
  const fieldSelect = form.querySelector('[name="bulk_field"]');
  const operationSelect = form.querySelector('[name="bulk_operation"]');
  const valueInput = form.querySelector('[name="bulk_value"]');
  const action = actionSelect ? actionSelect.value : '';
  const actionText = action === 'delete' ? 'удалить' : 'изменить';
  const fieldText = fieldSelect && fieldSelect.selectedOptions.length ? fieldSelect.selectedOptions[0].text : '';
  const operationText = operationSelect && operationSelect.selectedOptions.length ? operationSelect.selectedOptions[0].text : '';
  const valueText = valueInput && valueInput.value ? valueInput.value : '';
  let message = 'Вы уверены, что хотите ' + actionText + ' ' + checked.length + ' строк каталога?';
  if (action !== 'delete') {
    message += '\\nПоле: ' + fieldText + '\\nОперация: ' + operationText + '\\nЗначение: ' + valueText;
  }
  message += '\\n\\nПосле подтверждения изменения попадут в журнал и будут ждать согласования.';
  return confirm(message);
}
</script>
    """


def _render_catalog_column_width_script() -> str:
    return """
<script>
(function () {
  var table = document.querySelector('[data-catalog-table="analogs"]');
  if (!table) return;
  var storageKey = 'estimate-ai:catalog-widths:analogs';
  var defaults = [
    48, 64, 120, 120, 110, 130, 80, 90, 100, 100, 100, 100, 90,
    90, 90, 90, 90, 100, 110, 110, 360, 220, 220, 90, 220, 160
  ];
  var headers = Array.prototype.slice.call(table.querySelectorAll('thead th'));
  var stored = [];
  try {
    stored = JSON.parse(window.localStorage.getItem(storageKey) || '[]') || [];
  } catch (error) {
    stored = [];
  }
  var group = document.createElement('colgroup');
  headers.forEach(function (header, index) {
    var col = document.createElement('col');
    var width = parseInt(stored[index] || defaults[index] || 120, 10);
    col.style.width = Math.max(48, width) + 'px';
    group.appendChild(col);
    var handle = document.createElement('span');
    handle.className = 'catalog-col-resizer';
    handle.dataset.catalogResize = String(index);
    handle.title = 'Потяните, чтобы изменить ширину столбца';
    header.appendChild(handle);
  });
  table.insertBefore(group, table.firstChild);
  function columns() {
    return Array.prototype.slice.call(group.querySelectorAll('col'));
  }
  function updateTableWidth() {
    var width = columns().reduce(function (total, col) {
      return total + (parseInt(col.style.width || '0', 10) || 120);
    }, 0);
    table.style.width = Math.max(width, table.parentElement.clientWidth || 0) + 'px';
  }
  function saveWidths() {
    var widths = columns().map(function (col) {
      return parseInt(col.style.width || '0', 10) || 120;
    });
    try {
      window.localStorage.setItem(storageKey, JSON.stringify(widths));
    } catch (error) {}
  }
  var resize = null;
  document.addEventListener('pointerdown', function (event) {
    var handle = event.target.closest
      ? event.target.closest('[data-catalog-resize]')
      : null;
    if (!handle) return;
    var col = columns()[parseInt(handle.dataset.catalogResize || '0', 10)];
    if (!col) return;
    resize = {
      col: col,
      handle: handle,
      startX: event.clientX,
      startWidth: parseInt(col.style.width || '0', 10) || 120
    };
    handle.classList.add('active');
    document.body.classList.add('catalog-resizing');
    event.preventDefault();
  });
  document.addEventListener('pointermove', function (event) {
    if (!resize) return;
    resize.col.style.width = Math.max(
      48,
      resize.startWidth + event.clientX - resize.startX
    ) + 'px';
    updateTableWidth();
    event.preventDefault();
  });
  document.addEventListener('pointerup', function () {
    if (!resize) return;
    resize.handle.classList.remove('active');
    document.body.classList.remove('catalog-resizing');
    resize = null;
    saveWidths();
  });
  var reset = document.querySelector('[data-catalog-reset-widths]');
  if (reset) {
    reset.addEventListener('click', function () {
      try {
        window.localStorage.removeItem(storageKey);
      } catch (error) {}
      window.location.reload();
    });
  }
  updateTableWidth();
  window.addEventListener('resize', updateTableWidth);
})();
</script>
"""


def _catalog_bulk_field_options() -> str:
    options = [
        ("region", "Регион"),
        ("task_id", "Задача"),
        ("code", "Код"),
        ("unit", "Ед."),
        ("work_name", "Работа"),
        ("quantity", "Кол-во"),
        ("price", "Цена рабочая"),
        ("price_original", "Цена оригинал"),
        ("price_zlvl", "Цена ZLVL"),
        ("total_price", "Итого"),
        ("labor_unit", "ТЗ ед."),
        ("labor_total", "ТЗ всего"),
        ("machine_labor_unit", "ТЗм ед."),
        ("machine_labor_total", "ТЗм всего"),
        ("regional_coefficient", "Коэф."),
        ("lsr_quarter", "ЛСР"),
        ("planned_start", "Начало"),
        ("planned_finish", "Окончание"),
    ]
    return "".join(f'<option value="{html.escape(value)}">{html.escape(label)}</option>' for value, label in options)


def _render_catalog_editor_row(row: CatalogEditorRow) -> str:
    item_id = row.id
    row_form_id = f"catalog-row-form-{item_id}"
    return (
        '<tr>'
        f'<td><input class="catalog-row-check" type="checkbox" name="selected_ids" value="{item_id}"></td>'
        f'<td>{item_id}</td>'
        f'<td title="{html.escape(row.source_kind)}">{html.escape(row.source_name)}</td>'
        f'<td class="short-cell">{_catalog_text_input("region", item_id, row.region, row_form_id)}</td>'
        f'<td class="short-cell">{_catalog_text_input("task_id", item_id, row.task_id, row_form_id)}</td>'
        f'<td class="short-cell">{_catalog_text_input("code", item_id, row.code, row_form_id)}</td>'
        f'<td class="short-cell">{_catalog_text_input("unit", item_id, row.unit, row_form_id)}</td>'
        f'<td class="number-cell">{_catalog_text_input("quantity", item_id, _format_optional_number(row.quantity), row_form_id)}</td>'
        f'<td class="number-cell">{_catalog_text_input("price", item_id, _format_optional_number(row.price), row_form_id)}</td>'
        f'<td class="number-cell">{_catalog_text_input("price_original", item_id, _format_optional_number(row.price_original), row_form_id)}</td>'
        f'<td class="number-cell">{_catalog_text_input("price_zlvl", item_id, _format_optional_number(row.price_zlvl), row_form_id)}</td>'
        f'<td class="number-cell">{_catalog_text_input("total_price", item_id, _format_optional_number(row.total_price), row_form_id)}</td>'
        f'<td class="number-cell">{_catalog_text_input("labor_unit", item_id, _format_optional_number(row.labor_unit), row_form_id)}</td>'
        f'<td class="number-cell">{_catalog_text_input("labor_total", item_id, _format_optional_number(row.labor_total), row_form_id)}</td>'
        f'<td class="number-cell">{_catalog_text_input("machine_labor_unit", item_id, _format_optional_number(row.machine_labor_unit), row_form_id)}</td>'
        f'<td class="number-cell">{_catalog_text_input("machine_labor_total", item_id, _format_optional_number(row.machine_labor_total), row_form_id)}</td>'
        f'<td class="number-cell">{_catalog_text_input("regional_coefficient", item_id, _format_optional_number(row.regional_coefficient), row_form_id)}</td>'
        f'<td class="short-cell">{_catalog_text_input("lsr_quarter", item_id, row.lsr_quarter, row_form_id)}</td>'
        f'<td class="short-cell">{_catalog_text_input("planned_start", item_id, row.planned_start, row_form_id)}</td>'
        f'<td class="short-cell">{_catalog_text_input("planned_finish", item_id, row.planned_finish, row_form_id)}</td>'
        f'<td class="work-cell"><textarea name="work_name_{item_id}" form="{row_form_id}">{html.escape(row.work_name)}</textarea></td>'
        f'<td class="file-cell">{_catalog_text_input("source_region_folder", item_id, row.source_region_folder, row_form_id)}</td>'
        f'<td class="file-cell">{_catalog_text_input("source_filename", item_id, row.source_filename, row_form_id)}</td>'
        f'<td class="number-cell">{_catalog_text_input("source_row_number", item_id, str(row.source_row_number), row_form_id)}</td>'
        f'<td class="file-cell"><input type="text" name="correction_reason_{item_id}" placeholder="обязательное обоснование" required form="{row_form_id}"></td>'
        '<td>'
        f'<button type="submit" name="row_id" value="{item_id}" form="{row_form_id}" formaction="/admin/catalog/update-row">На согласование</button>'
        f'<button class="danger" type="submit" name="row_id" value="{item_id}" form="{row_form_id}" formaction="/admin/catalog/delete-row" onclick="return confirm(\'Отправить удаление строки на согласование?\')">Запросить удаление</button>'
        '</td>'
        '</tr>'
    )


def render_admin_corrections(
    corrections: list[CatalogCorrectionRecord],
    *,
    status_filter: str = "",
    notice: str = "",
    error: str = "",
) -> str:
    notice_html = f'<p class="notice-ok">{html.escape(notice)}</p>' if notice else ""
    error_html = f'<p class="notice">{html.escape(error)}</p>' if error else ""
    counts = {
        STATUS_PENDING: sum(row.status == STATUS_PENDING for row in corrections),
        STATUS_APPROVED: sum(row.status == STATUS_APPROVED for row in corrections),
        STATUS_REJECTED: sum(row.status == STATUS_REJECTED for row in corrections),
    }
    content = (
        '<section class="admin-panel">'
        '<h2 class="section">Журнал экспертных корректировок</h2>'
        '<p>Специалист создаёт заявку, старший специалист проверяет её. '
        'Только согласованная корректировка накладывается на каталог и сохраняется для повторного применения после пересборки.</p>'
        '<p class="catalog-warning">Авторизация будет подключена следующим этапом. '
        'Сейчас заявки записываются от local.specialist, решения — от local.senior.</p>'
        f'{notice_html}{error_html}'
        f'<div class="stats"><div><dt>Ожидают согласования</dt><dd>{counts[STATUS_PENDING]}</dd></div>'
        f'<div><dt>Согласованы</dt><dd>{counts[STATUS_APPROVED]}</dd></div>'
        f'<div><dt>Отклонены</dt><dd>{counts[STATUS_REJECTED]}</dd></div></div>'
        f'{_render_correction_filter(status_filter)}'
        f'{_render_correction_bulk_actions(corrections)}'
        f'{_render_correction_table(corrections)}'
        '</section>'
    )
    return render(
        "admin.html",
        title="Журнал корректировок",
        subtitle="Согласование и история ручных изменений каталога.",
        admin_nav=_render_admin_nav(active_slug="corrections"),
        content=content,
    )


def _render_correction_filter(status_filter: str) -> str:
    options = [
        ("", "Все статусы"),
        (STATUS_PENDING, "Ожидают"),
        (STATUS_APPROVED, "Согласованы"),
        (STATUS_REJECTED, "Отклонены"),
    ]
    rendered = []
    for value, label in options:
        selected = " selected" if value == status_filter else ""
        rendered.append(
            f'<option value="{html.escape(value)}"{selected}>{html.escape(label)}</option>'
        )
    return (
        '<form class="admin-form" method="get" action="/admin/corrections">'
        '<label>Статус<select name="status">'
        + "".join(rendered)
        + '</select></label><button type="submit">Показать</button></form>'
    )


def _render_correction_bulk_actions(
    corrections: list[CatalogCorrectionRecord],
) -> str:
    pending_count = sum(row.status == STATUS_PENDING for row in corrections)
    if pending_count == 0:
        return ""
    return (
        '<form id="correction-bulk-review-form" class="correction-bulk-review" method="post">'
        '<div class="correction-bulk-copy"><strong>Массовое решение</strong>'
        f'<span>Ожидают на текущем экране: {pending_count}</span></div>'
        '<label class="correction-bulk-comment">Комментарий для отклонения'
        '<input type="text" name="comment" required '
        'placeholder="обязателен только при отклонении"></label>'
        '<button type="submit" formnovalidate '
        'formaction="/admin/corrections/bulk-approve" '
        'onclick="return confirm(\'Согласовать и применить выбранные заявки?\')">'
        'Согласовать выбранные</button>'
        '<button class="reject" type="submit" '
        'formaction="/admin/corrections/bulk-reject" '
        'onclick="return confirm(\'Отклонить выбранные заявки?\')">'
        'Отклонить выбранные</button>'
        '</form>'
    )


def _render_correction_table(
    corrections: list[CatalogCorrectionRecord],
) -> str:
    if not corrections:
        return '<p class="muted">Записей с выбранным статусом нет.</p>'
    rows = "".join(_render_correction_row(row) for row in corrections)
    has_pending = any(row.status == STATUS_PENDING for row in corrections)
    select_all = (
        '<input class="correction-select" type="checkbox" '
        'data-correction-select-all aria-label="Выбрать все ожидающие заявки">'
        if has_pending
        else ""
    )
    script = (
        '<script>'
        'document.querySelector("[data-correction-select-all]")?.addEventListener("change", function () {'
        'document.querySelectorAll(".correction-row-check").forEach((item) => { item.checked = this.checked; });'
        '});'
        '</script>'
        if has_pending
        else ""
    )
    return (
        '<div class="preview-wide"><table class="preview"><thead><tr>'
        f'<th class="correction-select-col">{select_all}</th>'
        '<th>ID / статус</th><th>Целевая строка</th><th>Изменения</th>'
        '<th>Причина и автор</th><th>Решение</th><th>История</th>'
        '</tr></thead><tbody>'
        + rows
        + '</tbody></table></div>'
        + script
    )


def _render_correction_row(row: CatalogCorrectionRecord) -> str:
    status_label = {
        STATUS_PENDING: "Ожидает",
        STATUS_APPROVED: "Согласована",
        STATUS_REJECTED: "Отклонена",
    }.get(row.status, row.status)
    action_label = "Удаление строки" if row.action == ACTION_DELETE else "Изменение строки"
    target = (
        f'<strong>{html.escape(row.target_code)}</strong><br>'
        f'{html.escape(row.target_task_id)} · {html.escape(row.target_unit)}<br>'
        f'{html.escape(row.target_source_filename)} · Excel row {row.target_source_row_number}<br>'
        f'<span class="muted">{html.escape(row.target_work_name)}</span>'
    )
    if row.action == ACTION_DELETE:
        changes = '<span class="err">Строка будет удалена после согласования.</span>'
    else:
        changes = "".join(
            '<div class="correction-change">'
            f'<strong>{html.escape(_correction_field_label(change.field_name))}</strong>: '
            f'{html.escape(_correction_value(change.old_value))} → '
            f'{html.escape(_correction_value(change.new_value))}</div>'
            for change in row.changes
        )
    submitted = (
        f'<strong>{html.escape(row.reason)}</strong><br>'
        f'{html.escape(row.submitted_by)} ({html.escape(row.submitted_role)})<br>'
        f'{html.escape(row.submitted_at)}'
    )
    if row.status == STATUS_PENDING:
        decision = (
            '<form class="correction-review-form" method="post">'
            f'<input type="hidden" name="correction_id" value="{row.id}">'
            '<input type="text" name="comment" required '
            'placeholder="комментарий при отклонении" '
            'title="Для отклонения укажите причину">'
            '<small class="review-comment-help">Комментарий обязателен при отклонении.</small>'
            '<button type="submit" formnovalidate '
            'formaction="/admin/corrections/approve">Согласовать и применить</button>'
            '<button class="reject" type="submit" formaction="/admin/corrections/reject">Отклонить</button>'
            '</form>'
        )
    else:
        decision = (
            f'{html.escape(row.reviewed_by)} ({html.escape(row.reviewed_role)})<br>'
            f'{html.escape(row.reviewed_at)}<br>{html.escape(row.review_comment)}'
        )
    events = (
        '<details class="correction-events"><summary>Показать события</summary>'
        + "".join(
            '<div class="correction-event">'
            f'<strong>{html.escape(_correction_event_label(event.event_type))}</strong> · '
            f'{html.escape(event.created_at)}<br>'
            f'{html.escape(event.actor)} ({html.escape(event.actor_role)})'
            + (f'<br>{html.escape(event.details)}' if event.details else "")
            + '</div>'
            for event in row.events
        )
        + '</details>'
    )
    select_cell = (
        '<td class="correction-select-col">'
        f'<input class="correction-select correction-row-check" type="checkbox" '
        f'name="correction_ids" value="{row.id}" form="correction-bulk-review-form" '
        f'aria-label="Выбрать заявку #{row.id}"></td>'
        if row.status == STATUS_PENDING
        else '<td class="correction-select-col"></td>'
    )
    return (
        '<tr>'
        f'{select_cell}'
        f'<td><strong>#{row.id}</strong><br><span class="correction-status {html.escape(row.status)}">'
        f'{html.escape(status_label)}</span><br>{html.escape(action_label)}</td>'
        f'<td class="wrap">{target}</td><td class="wrap">{changes}</td>'
        f'<td class="wrap">{submitted}</td><td class="wrap">{decision}</td>'
        f'<td>{events}</td></tr>'
    )


def _correction_field_label(field_name: str) -> str:
    return {
        "task_id": "Задача",
        "region": "Регион",
        "code": "Код",
        "unit": "Единица",
        "quantity": "Количество",
        "work_name": "Наименование",
        "price": "Рабочая цена",
        "price_original": "Цена оригинал",
        "price_zlvl": "Цена ZLVL",
        "total_price": "Итого",
        "labor_unit": "ТЗ на единицу",
        "labor_total": "ТЗ всего",
        "machine_labor_unit": "ТЗм на единицу",
        "machine_labor_total": "ТЗм всего",
        "regional_coefficient": "Региональный коэффициент",
        "source_filename": "Исходный файл",
        "source_row_number": "Строка источника",
    }.get(field_name, field_name)


def _correction_value(value: object) -> str:
    if value is None:
        return "пусто"
    if isinstance(value, float):
        return _format_optional_number(value)
    return str(value)


def _correction_event_label(event_type: str) -> str:
    return {
        "submitted": "Создана заявка",
        "approved": "Согласована",
        "rejected": "Отклонена",
        "applied": "Применена",
        "reapplied": "Повторно применена после пересборки",
    }.get(event_type, event_type)


def _catalog_text_input(
    name: str,
    item_id: int,
    value: object,
    form_id: str,
) -> str:
    return (
        f'<input type="text" name="{html.escape(name)}_{item_id}" '
        f'value="{html.escape(str(value), quote=True)}" '
        f'form="{html.escape(form_id, quote=True)}">'
    )


def _format_optional_number(value: float | None) -> str:
    if value is None:
        return ""
    text = f"{float(value):.10f}".rstrip("0").rstrip(".")
    return text if text else "0"


def render_admin_imports(
    imports: list[ImportedFileRecord],
    *,
    notice: str = "",
    error: str = "",
    dry_run_result: RnmcZipDryRunResult | None = None,
    row_preview_result: RnmcZipRowPreviewResult | None = None,
    catalog_import_result: RnmcZipCatalogImportResult | None = None,
    status_filter: str = "",
    stage_token: str = "",
    stage_filename: str = "",
    stage_mode: str = "",
    legacy_catalog_preview: dict | None = None,
) -> str:
    notice_html = f'<p class="notice-ok">{html.escape(notice)}</p>' if notice else ""
    error_html = f'<p class="notice">{html.escape(error)}</p>' if error else ""
    content = (
        '<section class="admin-panel">'
        '<div class="admin-section-head">'
        '<h2 class="section">Загрузка новых РНМЦ</h2>'
        '<p class="muted">Один сценарий: выберите ZIP, проверьте найденные данные и подтвердите сохранение.</p>'
        '</div>'
        f'{notice_html}{error_html}'
        '<div class="admin-action-grid">'
        f'{_render_rnmc_zip_row_preview_form()}'
        f'{_render_rnmc_single_file_preview_form()}'
        '<div class="admin-form admin-action-card">'
        '<h2 class="section">Как проходит импорт</h2>'
        '<ol class="admin-step-list">'
        '<li>Система проверяет файлы, дубликаты и метаданные.</li>'
        '<li>Показывает сводку, статусы, заголовки и реальные строки.</li>'
        '<li>После подтверждения сохраняет каталог и автоматически обновляет журнал.</li>'
        '</ol>'
        '</div></div>'
        f'{_render_rnmc_zip_dry_run_result(dry_run_result)}'
        f'{_render_rnmc_zip_row_preview_result(row_preview_result)}'
        f'{_render_legacy_catalog_preview(legacy_catalog_preview)}'
        f'{_render_rnmc_stage_commit(stage_token, stage_filename, stage_mode, row_preview_result)}'
        f'{_render_rnmc_zip_catalog_import_result(catalog_import_result)}'
        '<div class="admin-section-head"><h2 class="section">История импортов</h2>'
        '<p class="muted">Журнал обновляется автоматически после сохранения ZIP.</p></div>'
        f'{_render_import_status_filters(status_filter)}'
        f'{_render_imported_file_table(imports)}'
        '</section>'
    )
    return render(
        "admin.html",
        title="Импорты файлов",
        subtitle="Проверка, предпросмотр и сохранение новых РНМЦ.",
        admin_nav=_render_admin_nav(active_slug="imports"),
        content=content,
    )



def _render_legacy_catalog_preview(preview: dict | None) -> str:
    if preview is None:
        return ""
    total_rows = int(preview.get("total_rows", 0))
    positioned_rows = preview.get("rows", [])
    rows_html = []
    for row_number, row in positioned_rows:
        rows_html.append(
            '<tr>'
            f'<td>{row_number}</td>'
            f'<td>{html.escape(str(row.task_id or ""))}</td>'
            f'<td>{html.escape(str(row.region or ""))}</td>'
            f'<td>{html.escape(str(row.code or ""))}</td>'
            f'<td>{html.escape(str(row.work_name or ""))}</td>'
            f'<td>{html.escape(str(row.unit or ""))}</td>'
            f'<td>{html.escape(str(row.quantity or ""))}</td>'
            f'<td>{html.escape(str(row.price_original or ""))}</td>'
            f'<td>{html.escape(str(row.price_zlvl or row.price or ""))}</td>'
            f'<td>{html.escape(str(row.source_filename or ""))}</td>'
            '</tr>'
        )
    table = (
        '<div class="preview-wide"><table class="preview"><thead><tr>'
        '<th>Строка</th><th>Задача</th><th>Регион</th><th>Код</th><th>Наименование</th>'
        '<th>Ед.</th><th>Кол-во</th><th>Цена исходная</th><th>Цена ZLVL</th><th>source_file</th>'
        '</tr></thead><tbody>' + ''.join(rows_html) + '</tbody></table></div>'
    )
    return (
        '<div class="admin-form">'
        '<h2 class="section">Предпросмотр полного каталога</h2>'
        f'<dl class="stats"><div><dt>Строк распознано</dt><dd>{total_rows}</dd></div>'
        f'<div><dt>Показано в предпросмотре</dt><dd>{len(positioned_rows)}</dd></div></dl>'
        '<p class="muted">Показаны первые 30 строк. После подтверждения импортируются все распознанные строки файла.</p>'
        f'{table}</div>'
    )

def _render_rnmc_stage_commit(
    stage_token: str,
    stage_filename: str,
    stage_mode: str = "",
    row_preview_result: RnmcZipRowPreviewResult | None = None,
) -> str:
    if not stage_token:
        return ""
    object_label = 'Файл' if stage_mode else 'Архив'
    mode_note = (
        ' Будет выполнена полная загрузка старого ZLVL-каталога.'
        if stage_mode == 'legacy_catalog'
        else ''
    )
    coefficient_note = ""
    if stage_mode != "legacy_catalog" and row_preview_result is not None:
        editable_count = sum(
            1 for entry in row_preview_result.entries
            if _rnmc_coefficient_is_editable(entry)
        )
        if editable_count:
            coefficient_note = (
                '<p class="muted">Перед сохранением проверьте колонку <strong>Коэф.</strong> '
                'на вкладке <strong>Метаданные</strong>. Значение из этой колонки будет применено '
                'к строкам файла: price_zlvl = price_original / коэффициент.</p>'
            )
    exclusion_note = ""
    if stage_mode != "legacy_catalog" and row_preview_result is not None:
        exclusion_note = (
            '<div class="rnmc-exclusion-summary">'
            '<strong>Исключение перед импортом.</strong> На вкладке «Файлы и статусы» '
            'можно исключить задачу целиком или указать дополнительные номера строк. '
            'На вкладке «Строки предпросмотра» можно отметить видимые строки. '
            'Они не попадут в каталог, но останутся в журнале как «Исключено пользователем».'
            '</div>'
        )
    return (
        '<div class="admin-confirm-box">'
        '<h2 class="section">Предпросмотр готов</h2>'
        f'<p>{object_label} <strong>{html.escape(stage_filename)}</strong> проверен.{mode_note} Сохраните данные, если всё верно.</p>'
        f'{coefficient_note}'
        f'{exclusion_note}'
        '<form id="rnmc-stage-commit-form" action="/admin/imports/rnmc-stage-commit" method="post">'
        f'<input type="hidden" name="stage_token" value="{html.escape(stage_token, quote=True)}">'
        '<button type="submit">Сохранить в каталог</button>'
        '</form></div>'
    )


def _render_file_log_import_form() -> str:
    return (
        '<form class="admin-form" action="/admin/imports/file-log" method="post" enctype="multipart/form-data">'
        '<h2 class="section">Импорт старого File_Log.xlsx</h2>'
        '<p class="muted">Файлы из старого лога будут считаться уже обработанными. Повтор имени файла будет отмечен как duplicate_name.</p>'
        '<label>File_Log.xlsx<input type="file" name="file_log" accept=".xlsx,.xlsm" required></label>'
        '<button type="submit">Импортировать FileLog</button>'
        '</form>'
    )



def _render_rnmc_zip_dry_run_form() -> str:
    return (
        '<form class="admin-form" action="/admin/imports/rnmc-dry-run" method="post" enctype="multipart/form-data">'
        '<h2 class="section">Проверка ZIP с новыми РНМЦ</h2>'
        '<p class="muted">Dry-run ничего не пишет в каталог. Он только показывает, какие Excel-файлы будут обработаны, пропущены или отмечены как дубликаты имени.</p>'
        '<label>ZIP-архив РНМЦ<input type="file" name="rnmc_zip" accept=".zip" required></label>'
        '<label>Регион вручную, если нужно<input type="text" name="region_override" placeholder="Оставьте пустым, чтобы взять регион из папки"></label>'
        '<button type="submit">Проверить ZIP без импорта</button>'
        '</form>'
    )


def _render_rnmc_zip_import_log_form() -> str:
    return (
        '<form class="admin-form" action="/admin/imports/rnmc-log" method="post" enctype="multipart/form-data">'
        '<h2 class="section">Зафиксировать ZIP в журнале</h2>'
        '<p class="muted">Эта кнопка записывает только журнал imported_files: новые файлы станут pending, уже обработанные будут skipped, дубликаты имени — duplicate_name. Строки каталога пока не добавляются.</p>'
        '<label>ZIP-архив РНМЦ<input type="file" name="rnmc_zip" accept=".zip" required></label>'
        '<label>Регион вручную, если нужно<input type="text" name="region_override" placeholder="Оставьте пустым, чтобы взять регион из папки"></label>'
        '<button type="submit">Записать ZIP в журнал без каталога</button>'
        '</form>'
    )


def _render_rnmc_zip_row_preview_form() -> str:
    return (
        '<form class="admin-form admin-action-card" action="/admin/imports/rnmc-row-preview" method="post" enctype="multipart/form-data">'
        '<h2 class="section">Выбрать ZIP</h2>'
        '<p class="muted">На этом шаге данные только проверяются. Запись в каталог начнется после отдельного подтверждения.</p>'
        '<label>ZIP-архив РНМЦ<input type="file" name="rnmc_zip" accept=".zip" required></label>'
        '<label>Регион вручную, если нужно<input type="text" name="region_override" placeholder="Оставьте пустым, чтобы взять регион из папки"></label>'
        '<button class="admin-primary-action" type="submit">Загрузить и проверить</button>'
        '</form>'
    )



def _render_rnmc_zip_catalog_import_form() -> str:
    return (
        '<form class="admin-form" action="/admin/imports/rnmc-import" method="post" enctype="multipart/form-data">'
        '<h2 class="section">Импорт строк РНМЦ из ZIP в каталог</h2>'
        '<p class="muted">Этот режим пишет валидные строки в catalog_items и обновляет imported_files. Уже обработанные имена файлов пропускаются, повторы внутри ZIP получают duplicate_name.</p>'
        '<label>ZIP-архив РНМЦ<input type="file" name="rnmc_zip" accept=".zip" required></label>'
        '<label>Регион вручную, если нужно<input type="text" name="region_override" placeholder="Оставьте пустым, чтобы взять регион из папки"></label>'
        '<button type="submit">Импортировать строки в каталог</button>'
        '</form>'
    )


def _render_rnmc_single_file_preview_form() -> str:
    return (
        '<form class="admin-form admin-action-card" action="/admin/imports/rnmc-file-preview" method="post" enctype="multipart/form-data">'
        '<h2 class="section">Выбрать Excel-файл</h2>'
        '<p class="muted">Одиночная новая РНМЦ обрабатывается по обычным правилам. Файл РНМЦ_КА_ЖО_ZLVL_V3.xlsx распознается как полный старый каталог.</p>'
        '<label>Excel-файл РНМЦ<input type="file" name="rnmc_file" accept=".xlsx,.xlsm" required></label>'
        '<label>Регион вручную, если нужно<input type="text" name="region_override" placeholder="Для новой РНМЦ; каталог берет регион из строк"></label>'
        '<button class="admin-primary-action" type="submit">Загрузить и проверить</button>'
        '</form>'
    )


def _render_rnmc_zip_dry_run_result(result: RnmcZipDryRunResult | None) -> str:
    if result is None:
        return ""

    summary = (
        '<div class="admin-form">'
        '<h2 class="section">Результат dry-run ZIP</h2>'
        '<dl class="stats">'
        f'<div><dt>Excel-файлов найдено</dt><dd>{result.total_excel_files}</dd></div>'
        f'<div><dt>Будет обработано</dt><dd>{result.will_process_count}</dd></div>'
        f'<div><dt>Уже было обработано</dt><dd>{result.skipped_processed_count}</dd></div>'
        f'<div><dt>Дубликаты имени в ZIP</dt><dd>{result.duplicate_name_count}</dd></div>'
        f'<div><dt>Прочих файлов проигнорировано</dt><dd>{result.ignored_files}</dd></div>'
        '</dl>'
    )
    summary += (
        f'<p class="muted">Предпросмотр читает не больше {DEFAULT_ROW_PREVIEW_LIMIT} строк на один Excel-файл. '
        'Реальный импорт по-прежнему читает все строки файла.</p>'
    )
    if not result.entries:
        return summary + '<p class="muted">В ZIP не найдено Excel-файлов РНМЦ.</p></div>'

    header = (
        '<table class="preview"><thead><tr>'
        '<th>Путь в ZIP</th>'
        '<th>Файл</th>'
        '<th>Регион</th>'
        '<th>Статус</th>'
        '<th>Причина</th>'
        '</tr></thead><tbody>'
    )
    rows = []
    for entry in result.entries:
        rows.append(
            '<tr>'
            f'<td>{html.escape(entry.archive_path)}</td>'
            f'<td>{html.escape(entry.filename)}</td>'
            f'<td>{html.escape(entry.region_folder)}</td>'
            f'<td>{html.escape(entry.status)}</td>'
            f'<td>{html.escape(entry.reason)}</td>'
            '</tr>'
        )
    return summary + header + ''.join(rows) + '</tbody></table></div>'


def _attr(value: object) -> str:
    return html.escape(str(value or ""), quote=True)


def _flag(value: bool) -> str:
    return "1" if value else "0"


def _rnmc_filter_toolbar(table_id: str, *, status_filter: bool = True, empty_filter: bool = True) -> str:
    status = (
        f'<label>Статус<select data-rnmc-filter-status="{table_id}">'
        '<option value="">Все статусы</option>'
        '</select></label>'
        if status_filter else ""
    )
    hide_empty = (
        f'<label class="rnmc-toggle"><input type="checkbox" data-rnmc-hide-empty="{table_id}"> Скрыть пустые строки</label>'
        if empty_filter else ""
    )
    return (
        f'<div class="rnmc-preview-toolbar" data-rnmc-toolbar="{table_id}">'
        f'<label>Поиск<input type="search" data-rnmc-search="{table_id}" placeholder="Файл, код, регион, причина..."></label>'
        f'{status}'
        f'<label class="rnmc-toggle"><input type="checkbox" data-rnmc-hide-processed="{table_id}"> Скрыть ранее загруженные</label>'
        f'<label class="rnmc-toggle"><input type="checkbox" data-rnmc-only-problems="{table_id}"> Только проблемные</label>'
        f'{hide_empty}'
        f'<button type="button" data-rnmc-clear="{table_id}">Очистить фильтры</button>'
        f'<span class="rnmc-filter-count" data-rnmc-count="{table_id}"></span>'
        '</div>'
    )


def _rnmc_zoom_toolbar() -> str:
    return (
        '<div class="rnmc-preview-toolbar">'
        '<label>Масштаб таблиц<select data-rnmc-zoom>'
        '<option value="0.85">85%</option>'
        '<option value="1" selected>100%</option>'
        '<option value="1.15">115%</option>'
        '<option value="1.3">130%</option>'
        '</select></label>'
        '<label>Плотность<select data-rnmc-density>'
        '<option value="compact">Компактно</option>'
        '<option value="normal" selected>Обычно</option>'
        '<option value="large">Крупно</option>'
        '</select></label>'
        '<button type="button" data-rnmc-reset-widths>Сбросить ширины</button>'
        '<span class="muted">Масштаб меняет только таблицы предпросмотра. Ширину столбцов можно менять за синюю границу заголовка.</span>'
        '</div>'
    )


def _rnmc_preview_script() -> str:
    return """
<script>
(function () {
  function text(row) { return (row.textContent || '').toLowerCase(); }
  function tableById(id) { return document.querySelector('[data-rnmc-table="' + id + '"]'); }
  function rowsFor(id) {
    var table = tableById(id);
    if (!table) return [];
    return Array.prototype.slice.call(table.querySelectorAll('tbody tr[data-rnmc-row="1"]'));
  }
  function fillStatuses(id) {
    var select = document.querySelector('[data-rnmc-filter-status="' + id + '"]');
    if (!select || select.dataset.ready === '1') return;
    var values = [];
    rowsFor(id).forEach(function (row) {
      var status = row.dataset.status || '';
      if (status && values.indexOf(status) === -1) values.push(status);
    });
    values.sort().forEach(function (status) {
      var option = document.createElement('option');
      option.value = status;
      option.textContent = status;
      select.appendChild(option);
    });
    select.dataset.ready = '1';
  }
  function applyFilter(id) {
    fillStatuses(id);
    var query = (document.querySelector('[data-rnmc-search="' + id + '"]') || {}).value || '';
    query = query.toLowerCase().trim();
    var status = (document.querySelector('[data-rnmc-filter-status="' + id + '"]') || {}).value || '';
    var hideProcessed = !!(document.querySelector('[data-rnmc-hide-processed="' + id + '"]') || {}).checked;
    var onlyProblems = !!(document.querySelector('[data-rnmc-only-problems="' + id + '"]') || {}).checked;
    var hideEmpty = !!(document.querySelector('[data-rnmc-hide-empty="' + id + '"]') || {}).checked;
    var shown = 0;
    var total = 0;
    rowsFor(id).forEach(function (row) {
      total += 1;
      var ok = true;
      if (query && text(row).indexOf(query) === -1) ok = false;
      if (status && row.dataset.status !== status) ok = false;
      if (hideProcessed && row.dataset.processed === '1') ok = false;
      if (onlyProblems && row.dataset.problem !== '1') ok = false;
      if (hideEmpty && row.dataset.empty === '1') ok = false;
      row.classList.toggle('rnmc-hidden-row', !ok);
      if (ok) shown += 1;
    });
    var count = document.querySelector('[data-rnmc-count="' + id + '"]');
    if (count) count.textContent = 'Показано: ' + shown + ' из ' + total;
  }
  function clearFilter(id) {
    var search = document.querySelector('[data-rnmc-search="' + id + '"]');
    var status = document.querySelector('[data-rnmc-filter-status="' + id + '"]');
    var hideProcessed = document.querySelector('[data-rnmc-hide-processed="' + id + '"]');
    var onlyProblems = document.querySelector('[data-rnmc-only-problems="' + id + '"]');
    var hideEmpty = document.querySelector('[data-rnmc-hide-empty="' + id + '"]');
    if (search) search.value = '';
    if (status) status.value = '';
    if (hideProcessed) hideProcessed.checked = false;
    if (onlyProblems) onlyProblems.checked = false;
    if (hideEmpty) hideEmpty.checked = false;
    applyFilter(id);
  }
  function setZoom() {
    var shell = document.querySelector('.rnmc-preview-shell');
    if (!shell) return;
    var zoom = (document.querySelector('[data-rnmc-zoom]') || {}).value || '1';
    var density = (document.querySelector('[data-rnmc-density]') || {}).value || 'normal';
    shell.style.setProperty('--rnmc-preview-scale', zoom);
    shell.classList.toggle('compact', density === 'compact');
    shell.classList.toggle('large', density === 'large');
    window.setTimeout(initResizableTables, 0);
  }
  function widthKey(table) {
    return 'estimate-ai:rnmc-preview-widths:' + (table.getAttribute('data-rnmc-table') || 'table');
  }
  function tableColumns(table) {
    return Array.prototype.slice.call(table.querySelectorAll('colgroup.rnmc-colgroup col'));
  }
  function saveWidths(table) {
    var widths = tableColumns(table).map(function (col) { return parseInt(col.style.width || '0', 10) || 0; });
    try { window.localStorage.setItem(widthKey(table), JSON.stringify(widths)); } catch (error) {}
  }
  function setTableWidth(table) {
    var sum = tableColumns(table).reduce(function (total, col) {
      return total + (parseInt(col.style.width || '0', 10) || 0);
    }, 0);
    if (sum > 0) table.style.width = sum + 'px';
  }
  function initResizableTable(table) {
    if (!table || table.dataset.resizableReady === '1') return;
    var headers = Array.prototype.slice.call(table.querySelectorAll('thead th'));
    if (!headers.length) return;
    var stored = [];
    try { stored = JSON.parse(window.localStorage.getItem(widthKey(table)) || '[]') || []; } catch (error) { stored = []; }
    var group = document.createElement('colgroup');
    group.className = 'rnmc-colgroup';
    table.insertBefore(group, table.firstChild);
    headers.forEach(function (header, index) {
      var width = parseInt(stored[index] || '0', 10);
      if (!width) width = Math.max(70, Math.ceil(header.getBoundingClientRect().width || header.scrollWidth || 120));
      var col = document.createElement('col');
      col.style.width = width + 'px';
      group.appendChild(col);
      var handle = document.createElement('span');
      handle.className = 'rnmc-col-resizer';
      handle.setAttribute('title', 'Потяните, чтобы изменить ширину столбца');
      handle.setAttribute('data-rnmc-col-index', String(index));
      header.appendChild(handle);
    });
    setTableWidth(table);
    table.dataset.resizableReady = '1';
  }
  function initResizableTables() {
    document.querySelectorAll('table[data-rnmc-table]').forEach(initResizableTable);
  }
  function resetResizableTables() {
    document.querySelectorAll('table[data-rnmc-table]').forEach(function (table) {
      try { window.localStorage.removeItem(widthKey(table)); } catch (error) {}
      table.dataset.resizableReady = '0';
      var group = table.querySelector('colgroup.rnmc-colgroup');
      if (group) group.remove();
      table.querySelectorAll('.rnmc-col-resizer').forEach(function (handle) { handle.remove(); });
      table.style.width = '';
      initResizableTable(table);
    });
  }
  var resizeState = null;
  document.addEventListener('pointerdown', function (event) {
    var handle = event.target.closest ? event.target.closest('.rnmc-col-resizer') : null;
    if (!handle) return;
    var table = handle.closest('table[data-rnmc-table]');
    if (!table) return;
    var col = tableColumns(table)[parseInt(handle.getAttribute('data-rnmc-col-index') || '0', 10)];
    if (!col) return;
    resizeState = {
      table: table,
      col: col,
      handle: handle,
      startX: event.clientX,
      startWidth: parseInt(col.style.width || '0', 10) || handle.parentElement.getBoundingClientRect().width
    };
    handle.classList.add('active');
    document.body.classList.add('rnmc-resizing');
    if (handle.setPointerCapture) handle.setPointerCapture(event.pointerId);
    event.preventDefault();
  });
  document.addEventListener('pointermove', function (event) {
    if (!resizeState) return;
    var next = Math.max(60, Math.round(resizeState.startWidth + event.clientX - resizeState.startX));
    resizeState.col.style.width = next + 'px';
    setTableWidth(resizeState.table);
    event.preventDefault();
  });
  document.addEventListener('pointerup', function () {
    if (!resizeState) return;
    saveWidths(resizeState.table);
    resizeState.handle.classList.remove('active');
    document.body.classList.remove('rnmc-resizing');
    resizeState = null;
  });
  document.addEventListener('input', function (event) {
    var id = event.target.getAttribute('data-rnmc-search');
    if (id) applyFilter(id);
  });
  document.addEventListener('change', function (event) {
    var attrs = ['data-rnmc-filter-status', 'data-rnmc-hide-processed', 'data-rnmc-only-problems', 'data-rnmc-hide-empty'];
    for (var i = 0; i < attrs.length; i++) {
      var id = event.target.getAttribute(attrs[i]);
      if (id) { applyFilter(id); return; }
    }
    if (event.target.hasAttribute('data-rnmc-zoom') || event.target.hasAttribute('data-rnmc-density')) setZoom();
  });
  document.addEventListener('click', function (event) {
    var id = event.target.getAttribute('data-rnmc-clear');
    if (id) clearFilter(id);
    if (event.target.hasAttribute('data-rnmc-reset-widths')) resetResizableTables();
  });
  document.querySelectorAll('[data-rnmc-table]').forEach(function (table) {
    var id = table.getAttribute('data-rnmc-table');
    fillStatuses(id);
    applyFilter(id);
  });
  setZoom();
})();
</script>
"""

def _render_rnmc_zip_row_preview_result(result: RnmcZipRowPreviewResult | None) -> str:
    if result is None:
        return ""

    summary_stats = (
        '<dl class="stats">'
        f'<div><dt>Excel-файлов найдено</dt><dd>{result.total_excel_files}</dd></div>'
        f'<div><dt>Файлов с найденными строками</dt><dd>{result.preview_ok_count}</dd></div>'
        f'<div><dt>OK-строк в preview</dt><dd>{result.rows_ok_total}</dd></div>'
        f'<div><dt>Rejected-строк в preview</dt><dd>{result.rows_rejected_total}</dd></div>'
        f'<div><dt>Ограничено лимитом</dt><dd>{result.limited_count}</dd></div>'
        f'<div><dt>Уже обработано</dt><dd>{result.skipped_processed_count}</dd></div>'
        f'<div><dt>Дубликаты имени</dt><dd>{result.duplicate_name_count}</dd></div>'
        f'<div><dt>Без таблицы</dt><dd>{result.no_table_count}</dd></div>'
        f'<div><dt>Без строк</dt><dd>{result.no_rows_count}</dd></div>'
        f'<div><dt>Неподдерживаемый формат</dt><dd>{result.unsupported_format_count}</dd></div>'
        f'<div><dt>Ошибки чтения</dt><dd>{result.parse_error_count}</dd></div>'
        f'<div><dt>Прочих файлов проигнорировано</dt><dd>{result.ignored_files}</dd></div>'
        '</dl>'
    )
    note = (
        f'<p class="muted">Предпросмотр показывает заголовки и первые {DEFAULT_ROW_PREVIEW_LIMIT} '
        'реальных строк тела таблицы на один Excel-файл. Пустые технические строки до начала таблицы '
        'не расходуют лимит. Реальный импорт по-прежнему читает все строки файла.</p>'
    )
    if not result.entries:
        return (
            '<div class="admin-form">'
            '<h2 class="section">Предпросмотр строк РНМЦ</h2>'
            f'{summary_stats}{note}'
            '<p class="muted">В ZIP не найдено Excel-файлов РНМЦ.</p></div>'
        )

    tabs = (
        '<div class="rnmc-preview-shell">'
        f'{_rnmc_zoom_toolbar()}'
        '<div class="rnmc-tabs">'
        '<input class="rnmc-tab-input" type="radio" name="rnmc-preview-tabs" id="rnmc-preview-tab-summary" checked>'
        '<input class="rnmc-tab-input" type="radio" name="rnmc-preview-tabs" id="rnmc-preview-tab-files">'
        '<input class="rnmc-tab-input" type="radio" name="rnmc-preview-tabs" id="rnmc-preview-tab-metadata">'
        '<input class="rnmc-tab-input" type="radio" name="rnmc-preview-tabs" id="rnmc-preview-tab-headers">'
        '<input class="rnmc-tab-input" type="radio" name="rnmc-preview-tabs" id="rnmc-preview-tab-rows">'
        '<div class="rnmc-tab-labels">'
        '<label for="rnmc-preview-tab-summary">Сводка</label>'
        '<label for="rnmc-preview-tab-files">Файлы и статусы</label>'
        '<label for="rnmc-preview-tab-metadata">Метаданные</label>'
        '<label for="rnmc-preview-tab-headers">Заголовки</label>'
        '<label for="rnmc-preview-tab-rows">Строки предпросмотра</label>'
        '</div>'
        '<div class="rnmc-tab-panels">'
        f'<section class="rnmc-tab-panel" id="rnmc-preview-panel-summary">{summary_stats}{note}</section>'
        f'<section class="rnmc-tab-panel" id="rnmc-preview-panel-files">{_render_rnmc_preview_file_table(result.entries)}</section>'
        f'<section class="rnmc-tab-panel" id="rnmc-preview-panel-metadata">{_render_rnmc_preview_metadata_table(result.entries)}</section>'
        f'<section class="rnmc-tab-panel" id="rnmc-preview-panel-headers">{_render_rnmc_preview_header_table(result.entries)}</section>'
        f'<section class="rnmc-tab-panel" id="rnmc-preview-panel-rows">{_render_rnmc_preview_rows_table(result.entries)}</section>'
        '</div></div>'
        '</div>'
        f'{_rnmc_preview_script()}'
    )
    return (
        '<div class="admin-form">'
        '<h2 class="section">Предпросмотр строк РНМЦ</h2>'
        f'{tabs}'
        '</div>'
    )



def _render_rnmc_preview_file_table(entries) -> str:
    table_id = "rnmc-files"
    header = (
        f'{_rnmc_filter_toolbar(table_id)}'
        f'<div class="preview-wide"><table class="preview" data-rnmc-table="{table_id}"><thead><tr>'
        '<th>Файл</th><th>Регион</th><th>Статус</th><th>Причина</th>'
        '<th>Лист</th><th>Header row</th><th>Задача</th><th>OK</th><th>Rejected</th><th>Лимит</th>'
        '<th>Не сохранять задачу</th><th>Доп. строки Excel</th>'
        '</tr></thead><tbody>'
    )
    rows = []
    for entry in entries:
        status_class = _preview_status_class(entry.status)
        processed = entry.status == "skipped_processed"
        problem = entry.status != "preview_ok" or bool(entry.reason)
        empty = entry.rows_ok <= 0 and entry.rows_rejected <= 0
        editable = entry.status == "preview_ok"
        filename_key = normalize_import_filename(entry.filename)
        exclude_file = (
            f'<input class="rnmc-exclusion-check" type="checkbox" name="exclude_file" '
            f'value="{html.escape(filename_key, quote=True)}" form="rnmc-stage-commit-form" '
            'title="Не сохранять ни одной строки этой задачи">'
            if editable else ""
        )
        extra_rows = (
            f'<input class="rnmc-row-range" type="text" '
            f'name="exclude_rows__{html.escape(filename_key, quote=True)}" '
            'form="rnmc-stage-commit-form" placeholder="34, 40-45" '
            'title="Номера строк Excel, которых нет среди первых 30">'
            if editable else ""
        )
        rows.append(
            '<tr data-rnmc-row="1" '
            f'data-status="{_attr(entry.status)}" data-processed="{_flag(processed)}" '
            f'data-problem="{_flag(problem)}" data-empty="{_flag(empty)}">'
            f'<td class="path" title="{_attr(entry.archive_path)}">{html.escape(entry.filename)}</td>'
            f'<td>{html.escape(entry.region_folder)}</td>'
            f'<td><span class="status-pill {status_class}">{html.escape(entry.status)}</span></td>'
            f'<td class="wrap">{html.escape(entry.reason)}</td>'
            f'<td>{html.escape(entry.sheet_name)}</td>'
            f'<td>{entry.header_row or ""}</td>'
            f'<td>{html.escape(entry.task_number)}</td>'
            f'<td>{entry.rows_ok}</td>'
            f'<td>{entry.rows_rejected}</td>'
            f'<td>{"да" if entry.is_limited else ""}</td>'
            f'<td>{exclude_file}</td>'
            f'<td>{extra_rows}</td>'
            '</tr>'
        )
    return header + ''.join(rows) + '</tbody></table></div>'


def _render_rnmc_preview_metadata_table(entries) -> str:
    table_id = "rnmc-metadata"
    header = (
        f'{_rnmc_filter_toolbar(table_id)}'
        f'<div class="preview-wide"><table class="preview" data-rnmc-table="{table_id}"><thead><tr>'
        '<th>Файл</th><th>Регион</th><th>Коэф.</th><th>ЛСР</th><th>Начало</th><th>Окончание</th>'
        '</tr></thead><tbody>'
    )
    rows = []
    for entry in entries:
        empty = not any([entry.region_folder, entry.regional_coefficient, entry.lsr_quarter, entry.planned_start, entry.planned_finish])
        problem = entry.status != "preview_ok" or not entry.region_folder or not entry.lsr_quarter or not entry.planned_start or not entry.planned_finish
        rows.append(
            '<tr data-rnmc-row="1" '
            f'data-status="{_attr(entry.status)}" data-processed="{_flag(entry.status == "skipped_processed")}" '
            f'data-problem="{_flag(problem)}" data-empty="{_flag(empty)}">'
            f'<td class="path" title="{_attr(entry.archive_path)}">{html.escape(entry.filename)}</td>'
            f'<td>{html.escape(entry.region_folder)}</td>'
            f'<td>{_render_rnmc_coefficient_input(entry)}</td>'
            f'<td>{html.escape(entry.lsr_quarter)}</td>'
            f'<td>{html.escape(entry.planned_start)}</td>'
            f'<td>{html.escape(entry.planned_finish)}</td>'
            '</tr>'
        )
    return header + ''.join(rows) + '</tbody></table></div>'



def _rnmc_coefficient_is_editable(entry) -> bool:
    return entry.status not in {"skipped_processed", "duplicate_name", "unsupported_format", "parse_error"}


def _render_rnmc_coefficient_input(entry) -> str:
    value = _display_optional_number(entry.regional_coefficient)
    if not _rnmc_coefficient_is_editable(entry):
        return value
    key = normalize_import_filename(entry.filename)
    name = f"coefficient_override__{key}"
    placeholder = "например 1.2"
    return (
        f'<input class="rnmc-coef-input" type="text" inputmode="decimal" '
        f'name="{html.escape(name, quote=True)}" form="rnmc-stage-commit-form" '
        f'value="{html.escape(value, quote=True)}" placeholder="{placeholder}" '
        'title="Региональный коэффициент для пересчета price_original в price_zlvl">'
    )


def _render_rnmc_preview_header_table(entries) -> str:
    table_id = "rnmc-headers"
    header = (
        f'{_rnmc_filter_toolbar(table_id)}'
        f'<div class="preview-wide"><table class="preview" data-rnmc-table="{table_id}"><thead><tr>'
        '<th>Файл</th><th>Header row</th><th>Код</th><th class="wrap">Наименование</th>'
        '<th>Ед.</th><th>Кол-во</th><th class="wrap">Цена ед.</th><th class="wrap">Итого</th>'
        '<th>ТЗ ед.</th><th>ТЗ всего</th><th>ТЗм ед.</th><th>ТЗм всего</th>'
        '</tr></thead><tbody>'
    )
    rows = []
    for entry in entries:
        labels = entry.header_preview
        empty = not any([
            labels.code, labels.work_name, labels.unit, labels.quantity, labels.unit_price,
            labels.total_price, labels.labor_unit, labels.labor_total, labels.machine_labor_unit,
            labels.machine_labor_total,
        ])
        problem = entry.status != "preview_ok" or not labels.code or not labels.unit or not labels.quantity or not labels.unit_price
        rows.append(
            '<tr data-rnmc-row="1" '
            f'data-status="{_attr(entry.status)}" data-processed="{_flag(entry.status == "skipped_processed")}" '
            f'data-problem="{_flag(problem)}" data-empty="{_flag(empty)}">'
            f'<td class="path" title="{_attr(entry.archive_path)}">{html.escape(entry.filename)}</td>'
            f'<td>{entry.header_row or ""}</td>'
            f'<td>{html.escape(labels.code)}</td>'
            f'<td class="wrap">{html.escape(labels.work_name)}</td>'
            f'<td>{html.escape(labels.unit)}</td>'
            f'<td>{html.escape(labels.quantity)}</td>'
            f'<td class="wrap">{html.escape(labels.unit_price)}</td>'
            f'<td class="wrap">{html.escape(labels.total_price)}</td>'
            f'<td>{html.escape(labels.labor_unit)}</td>'
            f'<td>{html.escape(labels.labor_total)}</td>'
            f'<td>{html.escape(labels.machine_labor_unit)}</td>'
            f'<td>{html.escape(labels.machine_labor_total)}</td>'
            '</tr>'
        )
    return header + ''.join(rows) + '</tbody></table></div>'


def _render_rnmc_preview_rows_table(entries) -> str:
    table_id = "rnmc-rows"
    header = (
        f'{_rnmc_filter_toolbar(table_id)}'
        f'<div class="preview-wide"><table class="preview" data-rnmc-table="{table_id}"><thead><tr>'
        '<th>Не сохранять</th><th>Файл</th><th>Excel row</th><th>Код</th><th class="wrap">Работа</th><th>Ед.</th><th>Кол-во</th>'
        '<th>Цена ед. без НДС</th><th>Итого без НДС</th><th>ТЗ ед.</th><th>ТЗ всего</th>'
        '<th>ТЗм ед.</th><th>ТЗм всего</th><th>Проблема</th>'
        '</tr></thead><tbody>'
    )
    rows = []
    for entry in entries:
        if not entry.sample_rows:
            continue
        for sample in entry.sample_rows:
            problem = bool(sample.issue)
            empty = not any([sample.code, sample.work_name, sample.unit, sample.quantity, sample.unit_price, sample.total_price])
            filename_key = normalize_import_filename(entry.filename)
            exclude_checkbox = ""
            if entry.status == "preview_ok" and not sample.issue:
                exclude_checkbox = (
                    f'<input class="rnmc-exclusion-check" type="checkbox" '
                    f'name="exclude_row__{html.escape(filename_key, quote=True)}" '
                    f'value="{sample.row_number}" form="rnmc-stage-commit-form" '
                    'title="Не сохранять эту строку в каталог">'
                )
            rows.append(
                '<tr data-rnmc-row="1" '
                f'data-status="{_attr(entry.status)}" data-processed="{_flag(entry.status == "skipped_processed")}" '
                f'data-problem="{_flag(problem)}" data-empty="{_flag(empty)}">'
                f'<td>{exclude_checkbox}</td>'
                f'<td class="path" title="{_attr(entry.archive_path)}">{html.escape(entry.filename)}</td>'
                f'<td>{sample.row_number}</td>'
                f'<td>{html.escape(sample.code)}</td>'
                f'<td class="wrap">{html.escape(sample.work_name)}</td>'
                f'<td>{html.escape(sample.unit)}</td>'
                f'<td>{html.escape(sample.quantity)}</td>'
                f'<td>{html.escape(sample.unit_price)}</td>'
                f'<td>{html.escape(sample.total_price)}</td>'
                f'<td>{html.escape(sample.labor_unit)}</td>'
                f'<td>{html.escape(sample.labor_total)}</td>'
                f'<td>{html.escape(sample.machine_labor_unit)}</td>'
                f'<td>{html.escape(sample.machine_labor_total)}</td>'
                f'<td>{html.escape(sample.issue)}</td>'
                '</tr>'
            )
        if entry.is_limited:
            rows.append(
                '<tr data-rnmc-row="1" '
                f'data-status="{_attr(entry.status)}" data-processed="{_flag(entry.status == "skipped_processed")}" '
                'data-problem="0" data-empty="1">'
                '<td></td>'
                f'<td class="path" title="{_attr(entry.archive_path)}">{html.escape(entry.filename)}</td>'
                f'<td colspan="12" class="muted">Показаны первые {DEFAULT_ROW_PREVIEW_LIMIT} строк тела таблицы</td>'
                '</tr>'
            )
    if not rows:
        rows.append(
            '<tr><td colspan="14" class="muted">Нет строк для показа. Подробные причины смотрите во вкладке «Файлы и статусы».</td></tr>'
        )
    return header + ''.join(rows) + '</tbody></table></div>'

def _preview_status_class(status: str) -> str:
    if status == "preview_ok":
        return "ok"
    if status in {"skipped_processed", "duplicate_name", "no_table", "no_rows", "unsupported_format", "parse_error"}:
        return "warn"
    return ""


def _render_limited_marker(is_limited: bool) -> str:
    if not is_limited:
        return ''
    return '<br><span class="muted">Остановлено на лимите предпросмотра</span>'





def _render_rnmc_zip_catalog_import_result(result: RnmcZipCatalogImportResult | None) -> str:
    if result is None:
        return ""

    summary = (
        '<div class="admin-form">'
        '<h2 class="section">Результат импорта ZIP в каталог</h2>'
        '<dl class="stats">'
        f'<div><dt>Excel-файлов найдено</dt><dd>{result.total_excel_files}</dd></div>'
        f'<div><dt>Успешных файлов</dt><dd>{result.success_count}</dd></div>'
        f'<div><dt>Строк добавлено</dt><dd>{result.rows_imported_total}</dd></div>'
        f'<div><dt>Исключено пользователем</dt><dd>{result.rows_excluded_total}</dd></div>'
        f'<div><dt>Строк отклонено</dt><dd>{result.rows_rejected_total}</dd></div>'
        f'<div><dt>Без данных</dt><dd>{result.no_data_count}</dd></div>'
        f'<div><dt>Пропущено</dt><dd>{result.skipped_count}</dd></div>'
        f'<div><dt>Дубликаты имени</dt><dd>{result.duplicate_name_count}</dd></div>'
        f'<div><dt>Ошибки</dt><dd>{result.failed_count}</dd></div>'
        f'<div><dt>Прочих файлов проигнорировано</dt><dd>{result.ignored_files}</dd></div>'
        '</dl>'
    )
    summary += (
        f'<p class="muted">Предпросмотр читает не больше {DEFAULT_ROW_PREVIEW_LIMIT} строк на один Excel-файл. '
        'Реальный импорт по-прежнему читает все строки файла.</p>'
    )
    if not result.entries:
        return summary + '<p class="muted">В ZIP не найдено Excel-файлов РНМЦ.</p></div>'

    header = (
        '<table class="preview"><thead><tr>'
        '<th>Путь в ZIP</th>'
        '<th>Файл</th>'
        '<th>Регион</th>'
        '<th>Статус</th>'
        '<th>Причина</th>'
        '<th>Лист</th>'
        '<th>Header row</th>'
        '<th>Задача</th>'
        '<th>ЛСР</th>'
        '<th>Начало</th>'
        '<th>Окончание</th>'
        '<th>Коэф.</th>'
        '<th>Добавлено</th>'
        '<th>Исключено</th>'
        '<th>Отклонено</th>'
        '</tr></thead><tbody>'
    )
    rows = []
    for entry in result.entries:
        rows.append(
            '<tr>'
            f'<td>{html.escape(entry.archive_path)}</td>'
            f'<td>{html.escape(entry.filename)}</td>'
            f'<td>{html.escape(entry.region_folder)}</td>'
            f'<td>{html.escape(entry.status)}</td>'
            f'<td>{html.escape(entry.reason)}</td>'
            f'<td>{html.escape(entry.sheet_name)}</td>'
            f'<td>{entry.header_row}</td>'
            f'<td>{html.escape(entry.task_number)}</td>'
            f'<td>{html.escape(entry.lsr_quarter)}</td>'
            f'<td>{html.escape(entry.planned_start)}</td>'
            f'<td>{html.escape(entry.planned_finish)}</td>'
            f'<td>{_display_optional_number(entry.regional_coefficient)}</td>'
            f'<td>{entry.rows_imported}</td>'
            f'<td>{entry.rows_excluded}</td>'
            f'<td>{entry.rows_rejected}</td>'
            '</tr>'
        )
    return summary + header + ''.join(rows) + '</tbody></table></div>'

def _render_import_status_filters(active_status: str) -> str:
    statuses = [
        ("", "Все"),
        ("success", "success"),
        ("pending", "pending"),
        ("failed", "failed"),
        ("no_data", "no_data"),
        ("duplicate_name", "duplicate_name"),
        ("skipped", "skipped"),
        ("legacy_imported", "legacy_imported"),
    ]
    links = []
    for status, label in statuses:
        href = "/admin/imports" if status == "" else f"/admin/imports?status={quote(status)}"
        active = " active" if status == active_status else ""
        links.append(
            f'<a class="admin-nav-link{active}" href="{href}">{html.escape(label)}</a>'
        )
    return (
        '<div class="admin-form">'
        '<h2 class="section">Фильтры журнала</h2>'
        '<div class="admin-nav">' + ''.join(links) + '</div>'
        '</div>'
    )


def _render_imported_file_table(imports: list[ImportedFileRecord]) -> str:
    if not imports:
        return '<p class="muted">Импорты пока не записаны.</p>'

    header = (
        '<table class="preview"><thead><tr>'
        '<th>ID</th>'
        '<th>Файл</th>'
        '<th>Источник</th>'
        '<th>Тип</th>'
        '<th>Регион</th>'
        '<th>Задача</th>'
        '<th>Статус</th>'
        '<th>OK</th>'
        '<th>Rejected</th>'
        '<th>Исключено</th>'
        '<th>Legacy</th>'
        '<th>ЛСР</th>'
        '<th>Начало</th>'
        '<th>Окончание</th>'
        '<th>Импорт</th>'
        '<th>Ошибка</th>'
        '<th>Действия</th>'
        '</tr></thead><tbody>'
    )
    rows = []
    for item in imports:
        rows.append(
            '<tr>'
            f'<td>{item.id}</td>'
            f'<td>{html.escape(item.filename)}</td>'
            f'<td>{html.escape(item.source_name)}</td>'
            f'<td>{html.escape(item.source_kind)}</td>'
            f'<td>{html.escape(item.region_folder)}</td>'
            f'<td>{html.escape(item.task_number)}</td>'
            f'<td>{html.escape(item.status)}</td>'
            f'<td>{item.rows_ok}</td>'
            f'<td>{item.rows_rejected}</td>'
            f'<td>{item.rows_excluded}</td>'
            f'<td>{html.escape(item.legacy_note)}</td>'
            f'<td>{html.escape(item.lsr_quarter)}</td>'
            f'<td>{html.escape(item.planned_start)}</td>'
            f'<td>{html.escape(item.planned_finish)}</td>'
            f'<td>{html.escape(item.imported_at)}</td>'
            f'<td>{html.escape(item.failure_reason)}</td>'
            f'<td><a href="/admin/imports/{item.id}">Детали</a></td>'
            '</tr>'
        )
    return header + ''.join(rows) + '</tbody></table>'


def render_admin_import_detail(
    record: ImportedFileRecord,
    catalog_rows: list[CatalogItemRecord],
    row_logs: list[ImportRowLogRecord],
    *,
    notice: str = "",
    error: str = "",
) -> str:
    notice_html = f'<p class="notice-ok">{html.escape(notice)}</p>' if notice else ""
    error_html = f'<p class="notice">{html.escape(error)}</p>' if error else ""
    retry_form = ""
    if record.status in {"failed", "no_data"}:
        retry_form = (
            '<form class="admin-form" action="/admin/imports/allow-retry" method="post">'
            '<h2 class="section">Повторная обработка</h2>'
            '<p class="muted">Кнопка переводит файл в pending. После этого загрузите ZIP еще раз, и файл будет обработан повторно.</p>'
            f'<input type="hidden" name="import_id" value="{record.id}">'
            '<button type="submit">Разрешить повторную обработку</button>'
            '</form>'
        )
    content = (
        '<section class="admin-panel">'
        f'<p><a href="/admin/imports">← Назад к импортам</a></p>'
        '<h2 class="section">Детали импорта</h2>'
        f'{notice_html}{error_html}'
        f'{_render_import_detail_summary(record)}'
        f'{_render_import_metadata_form(record)}'
        f'{retry_form}'
        f'{_render_import_catalog_rows(catalog_rows)}'
        f'{_render_import_row_logs(row_logs)}'
        '</section>'
    )
    return render(
        "admin.html",
        title=f"Импорт #{record.id}",
        subtitle="Контроль конкретного файла РНМЦ.",
        admin_nav=_render_admin_nav(active_slug="imports"),
        content=content,
    )


def _render_import_detail_summary(record: ImportedFileRecord) -> str:
    rows = [
        ("ID", str(record.id)),
        ("Файл", record.filename),
        ("Регион", record.region_folder),
        ("Статус", record.status),
        ("Задача", record.task_number),
        ("OK-строки", str(record.rows_ok)),
        ("Rejected-строки", str(record.rows_rejected)),
        ("Исключено пользователем", str(record.rows_excluded)),
        ("ЛСР", record.lsr_quarter),
        ("Начало", record.planned_start),
        ("Окончание", record.planned_finish),
        ("Региональный коэффициент", _display_optional_number(record.regional_coefficient)),
        ("Ошибка", record.failure_reason),
    ]
    body = ''.join(
        f'<div><dt>{html.escape(label)}</dt><dd>{html.escape(value)}</dd></div>'
        for label, value in rows
    )
    return f'<dl class="stats">{body}</dl>'


def _render_import_metadata_form(record: ImportedFileRecord) -> str:
    return (
        '<form class="admin-form" action="/admin/imports/update" method="post">'
        '<h2 class="section">Ручная правка данных файла</h2>'
        f'<input type="hidden" name="import_id" value="{record.id}">'
        f'<label>Регион<input type="text" name="region_folder" value="{html.escape(record.region_folder)}"></label>'
        f'<label>Номер задачи<input type="text" name="task_number" value="{html.escape(record.task_number)}"></label>'
        f'<label>Год/квартал ЛСР<input type="text" name="lsr_quarter" value="{html.escape(record.lsr_quarter)}"></label>'
        f'<label>Планируемое начало<input type="text" name="planned_start" value="{html.escape(record.planned_start)}"></label>'
        f'<label>Планируемое окончание<input type="text" name="planned_finish" value="{html.escape(record.planned_finish)}"></label>'
        f'<label>Региональный коэффициент<input type="text" name="regional_coefficient" value="{_display_optional_number(record.regional_coefficient)}"></label>'
        '<button type="submit">Сохранить данные файла</button>'
        '</form>'
    )


def _render_import_catalog_rows(rows: list[CatalogItemRecord]) -> str:
    if not rows:
        return '<div class="admin-form"><h2 class="section">Импортированные строки</h2><p class="muted">Для этого файла строки catalog_items не найдены.</p></div>'
    header = (
        '<div class="admin-form"><h2 class="section">Импортированные строки</h2>'
        '<table class="preview"><thead><tr>'
        '<th>Excel row</th><th>Код</th><th>Ед.</th><th>Кол-во</th><th>Цена раб.</th><th>Цена ориг.</th><th>Цена ZLVL</th>'
        '<th>Итого</th><th>ТЗ ед.</th><th>ТЗ всего</th>'
        '<th>ТЗм ед.</th><th>ТЗм всего</th><th>Коэф.</th><th>ЛСР</th><th>Начало</th><th>Окончание</th><th>Работа</th>'
        '</tr></thead><tbody>'
    )
    body = []
    for row in rows[:200]:
        body.append(
            '<tr>'
            f'<td>{row.source_row_number}</td>'
            f'<td>{html.escape(row.code)}</td>'
            f'<td>{html.escape(row.unit)}</td>'
            f'<td>{_display_optional_number(row.quantity)}</td>'
            f'<td>{row.price:g}</td>'
            f'<td>{_display_optional_number(row.price_original)}</td>'
            f'<td>{_display_optional_number(row.price_zlvl)}</td>'
            f'<td>{_display_optional_number(row.total_price)}</td>'
            f'<td>{_display_optional_number(row.labor_unit)}</td>'
            f'<td>{_display_optional_number(row.labor_total)}</td>'
            f'<td>{_display_optional_number(row.machine_labor_unit)}</td>'
            f'<td>{_display_optional_number(row.machine_labor_total)}</td>'
            f'<td>{_display_optional_number(row.regional_coefficient)}</td>'
            f'<td>{html.escape(row.lsr_quarter)}</td>'
            f'<td>{html.escape(row.planned_start)}</td>'
            f'<td>{html.escape(row.planned_finish)}</td>'
            f'<td>{html.escape(row.work_name)}</td>'
            '</tr>'
        )
    tail = '</tbody></table>'
    if len(rows) > 200:
        tail += f'<p class="muted">Показаны первые 200 строк из {len(rows)}.</p>'
    return header + ''.join(body) + tail + '</div>'


def _display_optional_number(value: float | None) -> str:
    if value is None:
        return ''
    return f'{value:g}'


def _render_import_row_logs(rows: list[ImportRowLogRecord]) -> str:
    if not rows:
        return '<div class="admin-form"><h2 class="section">Журнал строк</h2><p class="muted">Отклонённые или исключённые строки по файлу не записаны.</p></div>'
    header = (
        '<div class="admin-form"><h2 class="section">Журнал строк</h2>'
        '<table class="preview"><thead><tr>'
        '<th>Excel row</th><th>Статус</th><th>Причина</th>'
        '</tr></thead><tbody>'
    )
    body = []
    for row in rows[:300]:
        body.append(
            '<tr>'
            f'<td>{row.row_number}</td>'
            f'<td>{html.escape(row.status)}</td>'
            f'<td>{html.escape(row.reason)}</td>'
            '</tr>'
        )
    tail = '</tbody></table>'
    if len(rows) > 300:
        tail += f'<p class="muted">Показаны первые 300 записей из {len(rows)}.</p>'
    return header + ''.join(body) + tail + '</div>'


def render_admin_risks(risks: list[PriceRiskLogEntry]) -> str:
    content = (
        '<section class="admin-panel">'
        '<h2 class="section">Риск-лог</h2>'
        '<p>Журнал показывает строки с сильным разбросом цен, которые требуют проверки и последующего одобрения диапазона.</p>'
        f'{_render_price_risk_table(risks)}'
        '</section>'
    )
    return render(
        "admin.html",
        title="Риск-лог",
        subtitle="Раздел администрирования автоподборщика.",
        admin_nav=_render_admin_nav(active_slug="risks"),
        content=content,
    )


def _render_price_risk_table(risks: list[PriceRiskLogEntry]) -> str:
    if not risks:
        return '<p class="muted">Риск-лог пока пуст.</p>'

    header = (
        '<table class="preview"><thead><tr>'
        '<th>ID</th>'
        '<th>Статус</th>'
        '<th>Ключ</th>'
        '<th>Причина</th>'
        '<th>Код</th>'
        '<th>Ед.</th>'
        '<th>Min</th>'
        '<th>Max</th>'
        '<th>Ratio</th>'
        '<th>Реком.</th>'
        '<th>Строка сметы</th>'
        '<th>Первое появление</th>'
        '<th>Последнее появление</th>'
        '</tr></thead><tbody>'
    )
    rows = []
    for risk in risks:
        rows.append(
            '<tr>'
            f'<td>{risk.id}</td>'
            f'<td>{html.escape(risk.status)}</td>'
            f'<td>{html.escape(risk.exception_key)}</td>'
            f'<td>{html.escape(risk.reason)}</td>'
            f'<td>{html.escape(risk.code)}</td>'
            f'<td>{html.escape(risk.unit)}</td>'
            f'<td>{_fmt_number(risk.min_price)}</td>'
            f'<td>{_fmt_number(risk.max_price)}</td>'
            f'<td>{_fmt_number(risk.ratio)}</td>'
            f'<td>{_fmt_number(risk.recommended_price)}</td>'
            f'<td>{_fmt_number(risk.estimate_row)}</td>'
            f'<td>{html.escape(risk.first_seen_at)}</td>'
            f'<td>{html.escape(risk.last_seen_at)}</td>'
            '</tr>'
        )
    return header + ''.join(rows) + '</tbody></table>'


def render_admin_gesn_exceptions(exceptions: list[GesnException]) -> str:
    content = (
        '<section class="admin-panel">'
        '<h2 class="section">GESN exceptions</h2>'
        '<p>Одобренные диапазоны показывают, какие min/max цены уже приняты человеком для связки код + единица + признак демонтажа.</p>'
        f'{_render_gesn_exceptions_table(exceptions)}'
        '</section>'
    )
    return render(
        "admin.html",
        title="GESN exceptions",
        subtitle="Раздел администрирования автоподборщика.",
        admin_nav=_render_admin_nav(active_slug="gesn-exceptions"),
        content=content,
    )


def _render_gesn_exceptions_table(exceptions: list[GesnException]) -> str:
    if not exceptions:
        return '<p class="muted">Одобренные диапазоны пока не записаны.</p>'

    header = (
        '<table class="preview"><thead><tr>'
        '<th>Ключ</th>'
        '<th>Код</th>'
        '<th>Ед.</th>'
        '<th>Демонтаж</th>'
        '<th>Approved min</th>'
        '<th>Approved max</th>'
        '<th>Дата обновления диапазона</th>'
        '</tr></thead><tbody>'
    )
    rows = []
    for item in exceptions:
        unit, code, dem_flag = _split_exception_key(item.exception_key)
        rows.append(
            '<tr>'
            f'<td>{html.escape(item.exception_key)}</td>'
            f'<td>{html.escape(code)}</td>'
            f'<td>{html.escape(unit)}</td>'
            f'<td>{html.escape(_dem_flag_label(dem_flag))}</td>'
            f'<td>{_fmt_number(item.approved_min)}</td>'
            f'<td>{_fmt_number(item.approved_max)}</td>'
            f'<td>{_fmt_number(item.last_range_update_date)}</td>'
            '</tr>'
        )
    return header + ''.join(rows) + '</tbody></table>'


def _split_exception_key(exception_key: str) -> tuple[str, str, str]:
    parts = exception_key.split("||")
    if len(parts) != 3:
        return "", "", ""
    return parts[0], parts[1], parts[2]



def render_admin_tkp_stage_macro(
    stage_id: str,
    result: TkpCatalogParseResult,
    *,
    ignored_files: int = 0,
    excluded_paths: set[str] | None = None,
    error: str = "",
) -> str:
    """Render the file-level TKP inspection step before any DB write."""
    diagnostics = {item.file_path: item for item in result.diagnostics}
    excluded = set(excluded_paths or ())
    total_rows = len(result.items)
    usable_rows = sum(tkp_item_has_usable_unit_price(item) for item in result.items)
    rejected_rows = total_rows - usable_rows
    usable_paths = {
        item.file_path
        for item in result.items
        if tkp_item_has_usable_unit_price(item)
    }
    not_kl_count = sum(source.parse_status == "Skipped" for source in result.files)
    missing_task_count = sum(
        source.parse_status != "Skipped"
        and source.file_path not in excluded
        and source.file_path in usable_paths
        and not source.task_no.strip()
        for source in result.files
    )

    summary = (
        '<dl class="stats">'
        f'<div><dt>Файлов разобрано</dt><dd>{len(result.files)}</dd></div>'
        f'<div><dt>Не являются КЛ</dt><dd>{not_kl_count}</dd></div>'
        f'<div><dt>Исключено вручную</dt><dd>{len(excluded)}</dd></div>'
        f'<div><dt>Строк ВОР найдено</dt><dd>{total_rows}</dd></div>'
        f'<div><dt>Строк с хотя бы одной ценой</dt><dd>{usable_rows}</dd></div>'
        f'<div><dt>Без обеих цен</dt><dd>{rejected_rows}</dd></div>'
        f'<div><dt>Файлов требуют № задачи</dt><dd>{missing_task_count}</dd></div>'
        f'<div><dt>Прочих файлов проигнорировано</dt><dd>{ignored_files}</dd></div>'
        '</dl>'
    )
    notice = (
        '<p class="catalog-warning"><strong>Предпросмотр:</strong> '
        'на этом шаге ничего не записано в базу ТКП. '
        'Файлы, не подтвержденные как КЛ, автоматически пропускаются. '
        'Строка КЛ будет допущена только если у победителя или резервного победителя '
        'есть явная положительная цена за единицу. Итоговая стоимость и количество '
        'не используются для восстановления отсутствующей цены.</p>'
    )

    ready_rows_html: list[str] = []
    review_rows_html: list[str] = []
    skipped_rows_html: list[str] = []
    details = []
    for index, source in enumerate(result.files):
        diag = diagnostics.get(source.file_path)
        rows_found = diag.rows_found if diag is not None else sum(
            item.file_path == source.file_path for item in result.items
        )
        ready_rows = diag.rows_with_usable_price if diag is not None else sum(
            item.file_path == source.file_path and tkp_item_has_usable_unit_price(item)
            for item in result.items
        )
        rejected = max(0, rows_found - ready_rows)

        if source.parse_status == "Skipped":
            category = "NOT_KL — SKIPPED"
            stage_status = "NOT_KL"
            status_class = "warn"
        elif source.file_path in excluded:
            category = "KL — EXCLUDED"
            stage_status = "EXCLUDED"
            status_class = "warn"
        elif ready_rows > 0 and not source.task_no.strip():
            category = "KL — NEEDS REVIEW"
            stage_status = "NEEDS_TASK_NUMBER"
            status_class = "warn"
        elif rows_found > 0 and ready_rows == 0:
            category = "KL — NEEDS REVIEW"
            stage_status = "NO_VALID_PRICE_ROWS"
            status_class = "warn"
        elif source.parse_status == "Needs review":
            category = "KL — NEEDS REVIEW"
            stage_status = source.parse_status
            status_class = "warn"
        else:
            category = "KL — READY"
            stage_status = source.parse_status
            status_class = "ok"

        task_value = html.escape(source.task_no, quote=True)
        if source.parse_status == "Skipped":
            task_control = '<span class="muted">не требуется</span>'
            exclude_control = '<span class="muted">авто</span>'
        else:
            checked = " checked" if source.file_path in excluded else ""
            task_control = (
                f'<input type="text" name="task_no__{index}" value="{task_value}" '
                'placeholder="введите № задачи" '
                'title="Можно исправить или вручную заполнить номер задачи перед импортом">'
            )
            exclude_control = (
                f'<input type="checkbox" name="exclude__{index}" value="1"{checked} '
                'title="Не записывать этот файл и его строки в базу">'
            )

        row_html = (
            '<tr>'
            f'<td>{html.escape(category)}</td>'
            f'<td class="path">{html.escape(source.file_name)}</td>'
            f'<td>{html.escape(source.sheet_name)}</td>'
            f'<td><span class="status-pill {status_class}">{html.escape(stage_status)}</span>'
            f'<br><span class="muted">{html.escape(source.parse_message)}</span></td>'
            f'<td>{task_control}</td>'
            f'<td>{exclude_control}</td>'
            f'<td>{rows_found}</td>'
            f'<td>{ready_rows}</td>'
            f'<td>{rejected}</td>'
            f'<td>{html.escape(source.winner_name)}</td>'
            f'<td>{html.escape(source.reserve_name)}</td>'
            f'<td><a target="_blank" rel="noopener" '
            f'href="/admin/tkp/stage/{html.escape(stage_id, quote=True)}/file/{index}">'
            'Открыть исходный файл</a></td>'
            '</tr>'
        )

        if source.parse_status == "Skipped":
            skipped_rows_html.append(row_html)
        elif category == "KL — READY":
            ready_rows_html.append(row_html)
        else:
            review_rows_html.append(row_html)
        details.append(_render_tkp_stage_file_diagnostics(index, source, diag))

    groups = (
        _render_tkp_stage_file_group(
            "КЛ — готовы",
            ready_rows_html,
            open_by_default=True,
        )
        + _render_tkp_stage_file_group(
            "КЛ — требуют проверки / исключены вручную",
            review_rows_html,
            open_by_default=True,
        )
        + _render_tkp_stage_file_group(
            "Не КЛ — автоматически пропущены",
            skipped_rows_html,
            open_by_default=False,
        )
    )

    content = (
        '<section class="admin-panel">'
        '<h2 class="section">Макропредпросмотр ТКП</h2>'
        '<p>Сначала приложение отделяет КЛ от посторонних РНМЦ/ОС и других Excel. '
        'Затем проверьте найденные блоки и метаданные КЛ. '
        'Если номер задачи не обнаружен, откройте исходный Excel, найдите номер '
        'и впишите его в поле перед подтверждением.</p>'
        f'{_render_admin_message(error, "")}'
        f'{notice}{summary}'
        f'<form id="tkp-stage-commit-form" method="post" '
        f'action="/admin/tkp/stage/{html.escape(stage_id, quote=True)}/commit">'
        f'{groups}'
        + "".join(details)
        + '<div class="choices">'
        f'<a class="choice" target="_blank" rel="noopener" '
        f'href="/admin/tkp/stage/{html.escape(stage_id, quote=True)}/rows">'
        'Открыть построчный предпросмотр</a>'
        '</div>'
        '<button type="submit">Подтвердить и записать допустимые строки в БД</button>'
        '</form>'
        f'<form method="post" action="/admin/tkp/stage/{html.escape(stage_id, quote=True)}/cancel">'
        '<button type="submit" class="danger">Отменить предпросмотр</button>'
        '</form>'
        '<a class="back" href="/admin/tkp">← Вернуться в каталог ТКП</a>'
        '</section>'
    )
    return render(
        "admin.html",
        title="Предпросмотр ТКП",
        subtitle="Контроль типа файла, метаданных и качества перед записью в базу.",
        admin_nav=_render_admin_nav(active_slug="tkp"),
        content=content,
    )


def _render_tkp_stage_file_group(
    title: str,
    rows: list[str],
    *,
    open_by_default: bool,
) -> str:
    open_attr = " open" if open_by_default else ""
    if not rows:
        body = '<p class="muted">Файлов в этой группе нет.</p>'
    else:
        body = (
            '<div class="preview-wide"><table class="preview"><thead><tr>'
            '<th>Категория</th><th>Файл</th><th>Лист КЛ</th><th>Статус</th>'
            '<th>№ задачи перед импортом</th><th>Исключить</th>'
            '<th>Строк найдено</th><th>Допущено по цене</th><th>Без обеих цен</th>'
            '<th>Победитель</th><th>Резервный</th><th>Исходник</th>'
            '</tr></thead><tbody>'
            + "".join(rows)
            + '</tbody></table></div>'
        )
    return (
        f'<details class="maintenance-tools"{open_attr}>'
        f'<summary>{html.escape(title)}: {len(rows)}</summary>'
        f'<div class="maintenance-tools-body">{body}</div>'
        '</details>'
    )


def _render_tkp_stage_file_diagnostics(
    index: int,
    source,
    diag: TkpSourceDiagnostics | None,
) -> str:
    if diag is None:
        return (
            '<details class="maintenance-tools">'
            f'<summary>{html.escape(source.file_name)} — макроданные недоступны</summary>'
            '<div class="maintenance-tools-body"><p class="muted">'
            'Для этого источника нет расширенной диагностики блоков.</p></div></details>'
        )

    rows = []
    for block in diag.blocks:
        status = "найден" if block.found else "не обнаружен"
        status_class = "ok" if block.found else "warn"
        value = block.value if block.value else "—"
        rows.append(
            '<tr>'
            f'<td>{html.escape(block.code)}</td>'
            f'<td>{html.escape(block.label)}</td>'
            f'<td><span class="status-pill {status_class}">{status}</span></td>'
            f'<td>{block.row or ""}</td>'
            f'<td class="wrap">{html.escape(value)}</td>'
            '</tr>'
        )
    technical = (
        '<dl class="stats">'
        f'<div><dt>Начало ВОР</dt><dd>{diag.wor_start_row or "не найдено"}</dd></div>'
        f'<div><dt>Конец ВОР</dt><dd>{diag.wor_end_row or "не найдено"}</dd></div>'
        f'<div><dt>Метод конца ВОР</dt><dd>{html.escape(diag.wor_end_method or "—")}</dd></div>'
        f'<div><dt>Схема ВОР</dt><dd>{html.escape(diag.wor_schema or "—")}</dd></div>'
        f'<div><dt>Групп участников</dt><dd>{diag.participant_count}</dd></div>'
        '</dl>'
    )
    table = (
        '<div class="preview-wide"><table class="preview"><thead><tr>'
        '<th>Блок</th><th>Смысл</th><th>Статус</th><th>Строка</th><th>Значение</th>'
        '</tr></thead><tbody>'
        + "".join(rows)
        + '</tbody></table></div>'
    )
    return (
        '<details class="maintenance-tools">'
        f'<summary>{html.escape(source.file_name)} — найденные блоки и значения</summary>'
        f'<div class="maintenance-tools-body">{technical}{table}</div>'
        '</details>'
    )


def render_admin_tkp_stage_rows(
    stage_id: str,
    result: TkpCatalogParseResult,
    *,
    show: str = "all",
    excluded_paths: set[str] | None = None,
) -> str:
    """Render row-level TKP preview with accepted/rejected price status."""
    normalized_show = show if show in {"all", "ready", "rejected"} else "all"
    excluded = set(excluded_paths or ())
    rows = []
    visible_count = 0
    for item in result.items:
        usable = tkp_item_has_usable_unit_price(item)
        if normalized_show == "ready" and not usable:
            continue
        if normalized_show == "rejected" and usable:
            continue
        visible_count += 1
        price_status = tkp_item_price_status(item)
        status_label = (
            "READY"
            if usable
            else "MISSING_BOTH_UNIT_PRICES"
        )
        status_class = "ok" if usable else "warn"
        db_status = (
            "исключен вручную"
            if item.file_path in excluded
            else "да"
            if usable and item.task_no.strip()
            else "после ввода № задачи"
            if usable
            else "нет"
        )
        rows.append(
            '<tr>'
            f'<td>{html.escape(item.file_name)}</td>'
            f'<td>{item.source_row}</td>'
            f'<td>{html.escape(item.task_no)}</td>'
            f'<td class="wrap">{html.escape(item.item_name)}</td>'
            f'<td>{html.escape(item.unit)}</td>'
            f'<td>{_display_optional_number(item.qty)}</td>'
            f'<td>{html.escape(item.winner_name)}</td>'
            f'<td>{_display_optional_number(item.winner_unit_price_no_vat)}</td>'
            f'<td>{html.escape(item.reserve_name)}</td>'
            f'<td>{_display_optional_number(item.reserve_unit_price_no_vat)}</td>'
            f'<td><span class="status-pill {status_class}">{status_label}</span>'
            f'<br><span class="muted">{html.escape(price_status)}</span></td>'
            f'<td>{db_status}</td>'
            '</tr>'
        )

    if not rows:
        rows.append(
            '<tr><td colspan="12" class="muted">Строк для выбранного фильтра нет.</td></tr>'
        )

    filters = (
        '<div class="choices">'
        f'<a class="choice" href="/admin/tkp/stage/{html.escape(stage_id, quote=True)}/rows?show=all">Все</a>'
        f'<a class="choice" href="/admin/tkp/stage/{html.escape(stage_id, quote=True)}/rows?show=ready">Допустимые</a>'
        f'<a class="choice" href="/admin/tkp/stage/{html.escape(stage_id, quote=True)}/rows?show=rejected">Без обеих цен</a>'
        '</div>'
    )
    table = (
        '<div class="preview-wide"><table class="preview"><thead><tr>'
        '<th>Файл</th><th>Excel row</th><th>№ задачи</th><th>Работа</th><th>Ед.</th>'
        '<th>Кол-во</th><th>Победитель</th><th>Цена победителя за ед.</th>'
        '<th>Резервный</th><th>Цена резервного за ед.</th><th>Статус</th><th>В БД</th>'
        '</tr></thead><tbody>'
        + "".join(rows)
        + '</tbody></table></div>'
    )
    content = (
        '<section class="admin-panel">'
        '<h2 class="section">Построчный предпросмотр ТКП</h2>'
        '<p>Строки без обеих явных цен за единицу будут отброшены. '
        'Наличие только одной из двух цен допустимо.</p>'
        f'<p class="muted">Показано строк: {visible_count}.</p>'
        f'{filters}{table}'
        f'<a class="back" href="/admin/tkp/stage/{html.escape(stage_id, quote=True)}">'
        '← Вернуться к макропредпросмотру и вводу № задачи</a>'
        '</section>'
    )
    return render(
        "admin.html",
        title="Строки ТКП",
        subtitle="Построчный контроль до записи в базу.",
        admin_nav=_render_admin_nav(active_slug="tkp"),
        content=content,
    )


def render_admin_tkp(
    sources: list[TkpSourceRecord],
    catalog_page: TkpCatalogPage,
    *,
    error: str = "",
    notice: str = "",
    shadow_result: ShadowComparison | None = None,
    shadow_query_name: str = "",
    shadow_query_unit: str = "",
) -> str:
    content = (
        '<section class="admin-panel">'
        '<h2 class="section">Каталог ТКП</h2>'
        '<p>Загрузите папку с исходными КЛ: приложение само найдет книги КЛ 2.0, определит победителя, соберет его цены и обновит каталог. Неизмененные файлы повторно не добавляются.</p>'
        f'{_render_admin_message(error, notice)}'
        f'{_render_tkp_import_form()}'
        f'{_render_tkp_shadow_panel(shadow_result, shadow_query_name, shadow_query_unit)}'
        '<details class="maintenance-tools">'
        f'<summary>Импортированные файлы: {len(sources)}</summary>'
        f'<div class="maintenance-tools-body">{_render_tkp_sources_table(sources)}</div>'
        '</details>'
        '<h2 class="section">Позиции каталога</h2>'
        f'{_render_tkp_filters(catalog_page)}'
        f'{_render_tkp_pager(catalog_page)}'
        f'{_render_tkp_items_table(catalog_page)}'
        f'{_render_tkp_pager(catalog_page)}'
        '</section>'
        f'{_render_tkp_grid_script()}'
    )
    return render(
        "admin.html",
        title="Каталог ТКП",
        subtitle="Раздел администрирования автоподборщика.",
        admin_nav=_render_admin_nav(active_slug="tkp"),
        content=content,
    )


def _render_tkp_shadow_panel(
    result: ShadowComparison | None,
    query_name: str,
    query_unit: str,
) -> str:
    form = (
        '<div class="admin-form">'
        '<h2 class="section">Теневой подбор ТКП</h2>'
        '<p class="muted">Сравнение не меняет рабочий подбор, цены и итоговый Excel. '
        'Qwen/BGE используются только если модели установлены локально.</p>'
        '<form action="/admin/tkp/shadow" method="post">'
        f'<label>Наименование работы<textarea name="work_name" required>{html.escape(query_name)}</textarea></label>'
        f'<label>Единица измерения<input type="text" name="unit" value="{html.escape(query_unit, quote=True)}" required></label>'
        '<button type="submit">Сравнить кандидатов</button>'
        '</form>'
        '</div>'
    )
    if result is None:
        return form

    sections = [
        '<div class="admin-form"><h2 class="section">Результат теневого сравнения</h2>'
        '<p class="catalog-warning"><strong>Теневой режим:</strong> предложения ниже '
        'не меняют итоговый Excel и не участвуют в расчёте цены.</p>',
        '<h3>Рабочий алгоритм</h3>',
        _render_live_tkp_candidates(result),
        '<h3>Строгий гибрид</h3>',
        _render_shadow_tkp_candidates(result.strict_candidates),
    ]
    for model in result.semantic_models:
        sections.append(
            f'<h3>{html.escape(model.display_name)} '
            f'<span class="status-pill">{html.escape(model.status.value)}</span></h3>'
        )
        if model.message:
            sections.append(f'<p class="muted">{html.escape(model.message)}</p>')
        sections.append(_render_shadow_tkp_candidates(model.candidates))
    sections.append(
        f'<p class="muted">Строгими правилами отклонено кандидатов: '
        f'{len(result.rejected_candidates)}.</p></div>'
    )
    return form + "".join(sections)


def _render_live_tkp_candidates(result: ShadowComparison) -> str:
    if not result.live_candidates:
        return '<p class="muted">Текущий порог не прошёл ни один кандидат.</p>'
    rows = []
    for match in result.live_candidates:
        entry = match.entry
        rows.append(
            '<tr>'
            f'<td>{entry.item_id}</td>'
            f'<td>{html.escape(entry.item_name)}</td>'
            f'<td>{html.escape(entry.unit)}</td>'
            f'<td>{_fmt_number(entry.winner_unit_price_no_vat)}</td>'
            f'<td>{match.score:.2f}</td>'
            f'<td>{html.escape(entry.task_no)}</td>'
            '</tr>'
        )
    return (
        '<div class="preview-wide"><table class="preview"><thead><tr>'
        '<th>ID</th><th>Кандидат</th><th>Ед.</th><th>Цена</th>'
        '<th>Оценка</th><th>Задача</th></tr></thead><tbody>'
        + "".join(rows)
        + '</tbody></table></div>'
    )


def _render_shadow_tkp_candidates(candidates: list[ShadowCandidate]) -> str:
    if not candidates:
        return '<p class="muted">Кандидаты не найдены или модель недоступна.</p>'
    rows = []
    for candidate in candidates:
        entry = candidate.entry
        semantic = (
            ""
            if candidate.semantic_score is None
            else f"{candidate.semantic_score:.2f}"
        )
        rows.append(
            '<tr>'
            f'<td>{entry.item_id}</td>'
            f'<td>{html.escape(entry.item_name)}</td>'
            f'<td>{html.escape(entry.section_name)}</td>'
            f'<td>{html.escape(entry.unit)}</td>'
            f'<td>{_fmt_number(candidate.normalized_unit_price)}</td>'
            f'<td>{candidate.unit_price_factor:g}</td>'
            f'<td>{candidate.lexical_score:.2f}</td>'
            f'<td>{semantic}</td>'
            f'<td>{html.escape(entry.task_no)}</td>'
            '</tr>'
        )
    return (
        '<div class="preview-wide"><table class="preview"><thead><tr>'
        '<th>ID</th><th>Кандидат</th><th>Раздел</th><th>Ед.</th>'
        '<th>Приведённая цена</th><th>Коэф. цены</th><th>Текст</th>'
        '<th>Семантика</th><th>Задача</th></tr></thead><tbody>'
        + "".join(rows)
        + '</tbody></table></div>'
    )
def _render_tkp_import_form() -> str:
    return (
        '<form class="admin-form" method="post" action="/admin/tkp/import-folder" enctype="multipart/form-data">'
        '<h2 class="section">Загрузить новые ТКП</h2>'
        '<p class="muted">Выберите папку с исходными файлами КЛ. Вложенные папки также будут обработаны.</p>'
        '<label>Папка с ТКП (.xlsx или .xlsm)'
        '<input type="file" name="tkp_files" accept=".xlsx,.xlsm" webkitdirectory directory multiple required>'
        '</label>'
        '<button type="submit">Выбрать папку и открыть предпросмотр</button>'
        '</form>'
        '<details class="maintenance-tools">'
        '<summary>Резервный импорт готового каталога</summary>'
        '<div class="maintenance-tools-body">'
        '<form class="admin-form" method="post" action="/admin/tkp/import" enctype="multipart/form-data">'
        '<label>Файл KL20 CatalogBuilder (лист KL20_WOR_Catalog)'
        '<input type="file" name="tkp_catalog" accept=".xlsm,.xlsx" required>'
        '</label>'
        '<button type="submit">Импортировать готовый каталог</button>'
        '</form>'
        '</div>'
        '</details>'
    )


def _render_tkp_sources_table(sources: list[TkpSourceRecord]) -> str:
    if not sources:
        return '<p class="muted">Файлы ТКП пока не импортированы.</p>'

    header = (
        '<table class="preview"><thead><tr>'
        '<th>Файл</th>'
        '<th>Статус</th>'
        '<th>Победитель</th>'
        '<th>Резервный</th>'
        '<th>Заказчик</th>'
        '<th>№ задачи</th>'
        '<th>Позиций</th>'
        '<th>Импортирован</th>'
        '</tr></thead><tbody>'
    )
    rows = []
    for source in sources:
        status_class = "notice-ok" if source.parse_status == "OK" else "muted"
        status_cell = f'<span class="{status_class}">{html.escape(source.parse_status)}</span>'
        if source.parse_message and source.parse_status != "OK":
            status_cell += f'<br><span class="muted">{html.escape(source.parse_message)}</span>'
        rows.append(
            '<tr>'
            f'<td>{html.escape(source.file_name)}</td>'
            f'<td>{status_cell}</td>'
            f'<td>{html.escape(source.winner_name)}</td>'
            f'<td>{html.escape(source.reserve_name)}</td>'
            f'<td>{html.escape(source.customer)}</td>'
            f'<td>{html.escape(source.task_no)}</td>'
            f'<td>{source.item_count}</td>'
            f'<td>{html.escape(source.imported_at)}</td>'
            '</tr>'
        )
    return header + ''.join(rows) + '</tbody></table>'


TKP_CATALOG_COLUMNS = (
    ("item_name", "Наименование работы", "item_name", True, 360),
    ("unit", "Ед.", "unit", True, 80),
    ("qty", "Количество", "qty", True, 110),
    ("qty_source_text", "Исходное количество", "", False, 130),
    ("rnmc_unit_price_no_vat", "Цена РНМЦ за единицу, руб. без НДС", "rnmc_unit_price_no_vat", True, 175),
    ("rnmc_line_total_no_vat", "Стоимость позиции РНМЦ, руб. без НДС", "", True, 175),
    ("winner_unit_price_no_vat", "Цена победителя за единицу, руб. без НДС", "winner_unit_price_no_vat", True, 190),
    ("winner_line_total_no_vat", "Стоимость позиции победителя, руб. без НДС", "winner_line_total_no_vat", True, 190),
    ("winner_name", "Победитель", "winner_name", True, 220),
    ("reserve_unit_price_no_vat", "Цена резервного за единицу, руб. без НДС", "reserve_unit_price_no_vat", True, 190),
    ("reserve_line_total_no_vat", "Стоимость позиции резервного, руб. без НДС", "reserve_line_total_no_vat", False, 190),
    ("reserve_name", "Резервный победитель", "reserve_name", True, 220),
    ("winner_inn", "ИНН победителя", "", False, 150),
    ("winner_uin", "УИН победителя", "", False, 180),
    ("winner_group_index", "Группа победителя", "", False, 130),
    ("winner_start_col", "Начальный столбец", "", False, 140),
    ("winner_start_col_letter", "Буква начального столбца", "", False, 150),
    ("winner_unit_header", "Заголовок цены за единицу", "", False, 240),
    ("winner_total_header", "Заголовок общей стоимости", "", False, 240),
    ("reserve_inn", "ИНН резервного", "", False, 150),
    ("reserve_uin", "УИН резервного", "", False, 180),
    ("reserve_group_index", "Группа резервного", "", False, 130),
    ("reserve_start_col", "Начальный столбец резервного", "", False, 160),
    ("reserve_start_col_letter", "Буква начального столбца резервного", "", False, 170),
    ("reserve_unit_header", "Заголовок цены резервного", "", False, 240),
    ("reserve_total_header", "Заголовок общей стоимости резервного", "", False, 260),
    ("reserve_method", "Метод определения резервного", "", False, 220),
    ("wor_schema", "Схема ВОР", "", False, 150),
    ("quality_flags", "Флаги качества", "", False, 220),
    ("task_no", "№ задачи ТКП", "task_no", True, 130),
    ("request_date", "Дата запроса", "request_date", True, 130),
    ("version", "Версия", "", False, 90),
    ("customer", "Заказчик", "customer", True, 220),
    ("general_contractor", "Генподрядчик", "", False, 220),
    ("procedure_name", "Наименование процедуры", "procedure_name", True, 280),
    ("winner_method", "Метод определения победителя", "", False, 210),
    ("winner_block_name", "Победитель в итоговом блоке", "", False, 220),
    ("winner_block_uin", "УИН итогового блока", "", False, 180),
    ("winner_block_total_vat", "Итог победителя с НДС", "", False, 170),
    ("winner_block_reason", "Причина выбора победителя", "", False, 260),
    ("source_file_name", "Файл-источник", "source_file_name", True, 220),
)

TKP_NUMERIC_COLUMNS = {
    "qty", "rnmc_unit_price_no_vat", "rnmc_line_total_no_vat",
    "winner_unit_price_no_vat", "winner_line_total_no_vat",
    "reserve_unit_price_no_vat", "reserve_line_total_no_vat",
    "winner_group_index", "winner_start_col", "reserve_group_index",
    "reserve_start_col", "winner_block_total_vat",
}

TKP_WRAP_COLUMNS = {
    "item_name", "winner_name", "reserve_name", "customer", "general_contractor",
    "procedure_name", "winner_unit_header", "winner_total_header",
    "reserve_unit_header", "reserve_total_header", "winner_method", "reserve_method",
    "winner_block_name", "winner_block_reason", "quality_flags", "source_file_name",
}


def _render_tkp_filters(catalog_page: TkpCatalogPage) -> str:
    def val(name: str) -> str:
        return html.escape(catalog_page.filters.get(name, ""), quote=True)

    return (
        '<form class="admin-form" action="/admin/tkp" method="get">'
        '<h2 class="section">Фильтры</h2>'
        '<div class="catalog-filter-grid">'
        f'<label>Общий поиск<input type="text" name="q" value="{val("q")}" placeholder="работа, задача, победитель, ИНН, УИН..."></label>'
        f'<label>№ задачи<input type="text" name="task_no" value="{val("task_no")}"></label>'
        f'<label>Ед.<input type="text" name="unit" value="{val("unit")}"></label>'
        f'<label>Победитель<input type="text" name="winner" value="{val("winner")}"></label>'
        f'<label>Заказчик<input type="text" name="customer" value="{val("customer")}"></label>'
        f'<label>Процедура<input type="text" name="procedure" value="{val("procedure")}"></label>'
        f'<label>Файл<input type="text" name="filename" value="{val("filename")}"></label>'
        f'<label>Строк на странице<select name="page_size">{_catalog_page_size_options(catalog_page.page_size)}</select></label>'
        '</div>'
        f'<input type="hidden" name="sort" value="{html.escape(catalog_page.sort, quote=True)}">'
        f'<input type="hidden" name="direction" value="{html.escape(catalog_page.direction, quote=True)}">'
        '<button type="submit">Применить фильтры</button>'
        '<a class="back" href="/admin/tkp">Очистить фильтры</a>'
        '</form>'
    )


def _render_tkp_pager(catalog_page: TkpCatalogPage) -> str:
    parts = [
        f'<strong>Всего строк: {catalog_page.total_rows}</strong>',
        f'<span>Страница {catalog_page.page} из {catalog_page.total_pages}</span>',
    ]
    if catalog_page.page > 1:
        parts.append(f'<a href="{html.escape(_tkp_catalog_url(catalog_page, page=catalog_page.page - 1))}">← Назад</a>')
    if catalog_page.page < catalog_page.total_pages:
        parts.append(f'<a href="{html.escape(_tkp_catalog_url(catalog_page, page=catalog_page.page + 1))}">Вперед →</a>')
    return '<div class="catalog-pager">' + "".join(parts) + '</div>'


def _tkp_catalog_url(
    catalog_page: TkpCatalogPage,
    *,
    page: int = 1,
    sort: str | None = None,
    direction: str | None = None,
) -> str:
    params = {key: value for key, value in catalog_page.filters.items() if value}
    params.update({
        "page": str(page),
        "page_size": str(catalog_page.page_size),
        "sort": sort or catalog_page.sort,
        "direction": direction or catalog_page.direction,
    })
    return "/admin/tkp?" + urlencode(params)


def _render_tkp_items_table(catalog_page: TkpCatalogPage) -> str:
    if not catalog_page.rows:
        return '<p class="muted">Позиций в каталоге ТКП по заданным фильтрам не найдено.</p>'

    chooser = "".join(
        '<label>'
        f'<input type="checkbox" data-tkp-column-toggle="{key}" data-default-visible="{"1" if default else "0"}">'
        f'{html.escape(label)}</label>'
        for key, label, _sort, default, _width in TKP_CATALOG_COLUMNS
    )
    toolbar = (
        '<div class="tkp-toolbar">'
        '<details class="tkp-columns"><summary>Настроить столбцы</summary>'
        f'<div class="tkp-column-menu">{chooser}</div></details>'
        '<button type="button" data-tkp-default-columns>Столбцы по умолчанию</button>'
        '<button type="button" data-tkp-show-all>Показать все</button>'
        '<button type="button" data-tkp-reset-widths>Сбросить ширины</button>'
        '<label>Масштаб<select data-tkp-scale><option value="0.85">85%</option>'
        '<option value="1" selected>100%</option><option value="1.15">115%</option>'
        '<option value="1.3">130%</option></select></label>'
        '<span class="muted">Потяните синюю границу заголовка, чтобы изменить ширину столбца.</span>'
        '</div>'
    )
    colgroup = '<colgroup>' + "".join(
        f'<col data-tkp-column="{key}" style="width:{width}px">'
        for key, _label, _sort, _default, width in TKP_CATALOG_COLUMNS
    ) + '</colgroup>'
    headers = "".join(
        _render_tkp_header(catalog_page, key, label, sort_key)
        for key, label, sort_key, _default, _width in TKP_CATALOG_COLUMNS
    )
    rows = "".join(_render_tkp_item_row(item) for item in catalog_page.rows)
    table = (
        '<div class="tkp-grid-shell">'
        f'{toolbar}<div class="preview-wide"><table class="preview tkp-table" data-tkp-grid>'
        f'{colgroup}<thead><tr>{headers}</tr></thead><tbody>{rows}</tbody></table></div></div>'
    )
    return table


def _render_tkp_header(catalog_page: TkpCatalogPage, key: str, label: str, sort_key: str) -> str:
    marker = ""
    title = html.escape(label)
    if sort_key:
        next_direction = "desc" if catalog_page.sort == sort_key and catalog_page.direction == "asc" else "asc"
        if catalog_page.sort == sort_key:
            marker = " ↑" if catalog_page.direction == "asc" else " ↓"
        url = _tkp_catalog_url(catalog_page, sort=sort_key, direction=next_direction)
        title = f'<a href="{html.escape(url)}" title="Сортировать">{title}{marker}</a>'
    return (
        f'<th data-tkp-column="{key}">{title}'
        f'<span class="tkp-col-resizer" data-tkp-resize="{key}" title="Изменить ширину"></span></th>'
    )


def _render_tkp_item_row(item: TkpItemRecord) -> str:
    cells = []
    for key, _label, _sort, _default, _width in TKP_CATALOG_COLUMNS:
        value = getattr(item, key)
        rendered = _fmt_number(value) if key in TKP_NUMERIC_COLUMNS else html.escape(str(value or ""))
        classes = []
        if key == "item_name":
            classes.append("tkp-name")
        elif key in TKP_WRAP_COLUMNS:
            classes.append("tkp-wrap")
        if key in TKP_NUMERIC_COLUMNS:
            classes.append("tkp-number")
        class_attr = f' class="{" ".join(classes)}"' if classes else ""
        cells.append(f'<td data-tkp-column="{key}"{class_attr}>{rendered or "—"}</td>')
    return '<tr>' + "".join(cells) + '</tr>'


def _render_tkp_grid_script() -> str:
    return """
<script>
(function () {
  var table = document.querySelector('[data-tkp-grid]');
  if (!table) return;
  var visibilityKey = 'estimate-ai:tkp-visible-columns';
  var widthKey = 'estimate-ai:tkp-column-widths';
  var toggles = Array.prototype.slice.call(document.querySelectorAll('[data-tkp-column-toggle]'));
  function storedJson(key, fallback) {
    try { return JSON.parse(window.localStorage.getItem(key) || '') || fallback; }
    catch (error) { return fallback; }
  }
  function defaultKeys() {
    return toggles.filter(function (toggle) { return toggle.dataset.defaultVisible === '1'; })
      .map(function (toggle) { return toggle.dataset.tkpColumnToggle; });
  }
  function applyVisibility(keys, save) {
    if (!keys || !keys.length) keys = defaultKeys();
    toggles.forEach(function (toggle) {
      var key = toggle.dataset.tkpColumnToggle;
      var visible = keys.indexOf(key) !== -1;
      toggle.checked = visible;
      table.querySelectorAll('[data-tkp-column="' + key + '"]').forEach(function (cell) {
        cell.classList.toggle('tkp-column-hidden', !visible);
      });
    });
    if (save) {
      try { window.localStorage.setItem(visibilityKey, JSON.stringify(keys)); } catch (error) {}
    }
    updateTableWidth();
  }
  function visibleKeys() {
    return toggles.filter(function (toggle) { return toggle.checked; })
      .map(function (toggle) { return toggle.dataset.tkpColumnToggle; });
  }
  function updateTableWidth() {
    var width = 0;
    table.querySelectorAll('col[data-tkp-column]').forEach(function (col) {
      if (!col.classList.contains('tkp-column-hidden')) width += parseInt(col.style.width || '0', 10) || 120;
    });
    table.style.width = Math.max(width, table.parentElement.clientWidth || 0) + 'px';
  }
  function applyWidths(widths) {
    Object.keys(widths || {}).forEach(function (key) {
      var col = table.querySelector('col[data-tkp-column="' + key + '"]');
      var width = parseInt(widths[key] || '0', 10);
      if (col && width >= 60) col.style.width = width + 'px';
    });
    updateTableWidth();
  }
  function saveWidths() {
    var widths = {};
    table.querySelectorAll('col[data-tkp-column]').forEach(function (col) {
      widths[col.dataset.tkpColumn] = parseInt(col.style.width || '0', 10) || 120;
    });
    try { window.localStorage.setItem(widthKey, JSON.stringify(widths)); } catch (error) {}
  }
  toggles.forEach(function (toggle) {
    toggle.addEventListener('change', function () { applyVisibility(visibleKeys(), true); });
  });
  document.querySelector('[data-tkp-default-columns]').addEventListener('click', function () {
    applyVisibility(defaultKeys(), true);
  });
  document.querySelector('[data-tkp-show-all]').addEventListener('click', function () {
    applyVisibility(toggles.map(function (toggle) { return toggle.dataset.tkpColumnToggle; }), true);
  });
  document.querySelector('[data-tkp-reset-widths]').addEventListener('click', function () {
    try { window.localStorage.removeItem(widthKey); } catch (error) {}
    window.location.reload();
  });
  document.querySelector('[data-tkp-scale]').addEventListener('change', function (event) {
    table.closest('.tkp-grid-shell').style.setProperty('--tkp-scale', event.target.value || '1');
  });
  var resize = null;
  document.addEventListener('pointerdown', function (event) {
    var handle = event.target.closest ? event.target.closest('[data-tkp-resize]') : null;
    if (!handle) return;
    var key = handle.dataset.tkpResize;
    var col = table.querySelector('col[data-tkp-column="' + key + '"]');
    if (!col) return;
    resize = { col: col, handle: handle, startX: event.clientX,
      startWidth: parseInt(col.style.width || '0', 10) || 120 };
    handle.classList.add('active');
    document.body.classList.add('tkp-resizing');
    event.preventDefault();
  });
  document.addEventListener('pointermove', function (event) {
    if (!resize) return;
    resize.col.style.width = Math.max(60, resize.startWidth + event.clientX - resize.startX) + 'px';
    updateTableWidth();
    event.preventDefault();
  });
  document.addEventListener('pointerup', function () {
    if (!resize) return;
    resize.handle.classList.remove('active');
    document.body.classList.remove('tkp-resizing');
    resize = null;
    saveWidths();
  });
  applyWidths(storedJson(widthKey, {}));
  applyVisibility(storedJson(visibilityKey, defaultKeys()), false);
  window.addEventListener('resize', updateTableWidth);
})();
</script>
"""


def _dem_flag_label(dem_flag: str) -> str:
    if dem_flag == "1":
        return "да"
    if dem_flag == "0":
        return "нет"
    return dem_flag



def render_admin_approvals(
    risks: list[PriceRiskLogEntry],
    error: str = "",
    notice: str = "",
) -> str:
    content = (
        '<section class="admin-panel">'
        '<h2 class="section">Одобрение диапазонов</h2>'
        '<p>Здесь показываются открытые риски. Кнопка одобрения переносит min/max риска в GESN exceptions и меняет статус риска на approved.</p>'
        f'{_render_admin_message(error, notice)}'
        f'{_render_approval_risk_table(risks)}'
        '</section>'
    )
    return render(
        "admin.html",
        title="Одобрение диапазонов",
        subtitle="Раздел администрирования автоподборщика.",
        admin_nav=_render_admin_nav(active_slug="approvals"),
        content=content,
    )


def _render_approval_risk_table(risks: list[PriceRiskLogEntry]) -> str:
    if not risks:
        return '<p class="muted">Открытых рисков для одобрения пока нет.</p>'

    header = (
        '<table class="preview"><thead><tr>'
        '<th>ID</th>'
        '<th>Ключ</th>'
        '<th>Причина</th>'
        '<th>Код</th>'
        '<th>Ед.</th>'
        '<th>Min</th>'
        '<th>Max</th>'
        '<th>Ratio</th>'
        '<th>Реком.</th>'
        '<th>Строка сметы</th>'
        '<th>Последнее появление</th>'
        '<th>Действие</th>'
        '</tr></thead><tbody>'
    )
    rows = []
    for risk in risks:
        rows.append(
            '<tr>'
            f'<td>{risk.id}</td>'
            f'<td>{html.escape(risk.exception_key)}</td>'
            f'<td>{html.escape(risk.reason)}</td>'
            f'<td>{html.escape(risk.code)}</td>'
            f'<td>{html.escape(risk.unit)}</td>'
            f'<td>{_fmt_number(risk.min_price)}</td>'
            f'<td>{_fmt_number(risk.max_price)}</td>'
            f'<td>{_fmt_number(risk.ratio)}</td>'
            f'<td>{_fmt_number(risk.recommended_price)}</td>'
            f'<td>{_fmt_number(risk.estimate_row)}</td>'
            f'<td>{html.escape(risk.last_seen_at)}</td>'
            f'<td>{_render_approval_button(risk)}</td>'
            '</tr>'
        )
    return header + ''.join(rows) + '</tbody></table>'



def _render_approval_button(risk: PriceRiskLogEntry) -> str:
    key_value = html.escape(risk.exception_key, quote=True)
    return (
        '<form class="table-action" method="post" action="/admin/approvals/approve">'
        f'<input type="hidden" name="exception_key" value="{key_value}">'
        '<button type="submit">Одобрить</button>'
        '</form>'
    )

def render_admin_name_exclusions(
    rules: list[NameExclusionRule],
    error: str = "",
    notice: str = "",
) -> str:
    content = (
        '<section class="admin-panel">'
        '<h2 class="section">Исключения по наименованиям</h2>'
        '<p>Правила исключений хранятся отдельно от синих задач. Они влияют на фильтрацию по тексту работ и могут включаться или выключаться из админки.</p>'
        f'{_render_admin_message(error, notice)}'
        f'{_render_name_exclusion_form()}'
        f'{_render_name_exclusion_table(rules)}'
        '</section>'
    )
    return render(
        "admin.html",
        title="Исключения по наименованиям",
        subtitle="Раздел администрирования автоподборщика.",
        admin_nav=_render_admin_nav(active_slug="name-exclusions"),
        content=content,
    )


def _render_name_exclusion_form() -> str:
    return (
        '<form class="admin-form" method="post" action="/admin/name-exclusions/add">'
        '<h2 class="section">Добавить или включить правило</h2>'
        '<label>Scope'
        '<select name="scope">'
        '<option value="BOTH">BOTH</option>'
        '<option value="SMETA">SMETA</option>'
        '<option value="CATALOG">CATALOG</option>'
        '</select>'
        '</label>'
        '<label>Match mode'
        '<select name="match_mode">'
        '<option value="ALL_WORDS">ALL_WORDS</option>'
        '<option value="CONTAINS">CONTAINS</option>'
        '</select>'
        '</label>'
        '<label>Pattern'
        '<input type="text" name="pattern" placeholder="Например, демонтаж|временный" required>'
        '</label>'
        '<label>Группа'
        '<input type="text" name="rule_group" placeholder="Например, noise">'
        '</label>'
        '<label>Комментарий'
        '<textarea name="comment" placeholder="Короткое пояснение для админки"></textarea>'
        '</label>'
        '<button type="submit">Добавить / включить</button>'
        '</form>'
    )


def _render_name_exclusion_table(rules: list[NameExclusionRule]) -> str:
    if not rules:
        return '<p class="muted">Правила исключений пока не записаны.</p>'

    header = (
        '<table class="preview"><thead><tr>'
        '<th>Вкл.</th>'
        '<th>Scope</th>'
        '<th>Match mode</th>'
        '<th>Pattern</th>'
        '<th>Группа</th>'
        '<th>Комментарий</th>'
        '<th>Действие</th>'
        '</tr></thead><tbody>'
    )
    rows = []
    for rule in rules:
        rows.append(
            '<tr>'
            f'<td>{_enabled_label(rule.enabled)}</td>'
            f'<td>{html.escape(rule.scope)}</td>'
            f'<td>{html.escape(rule.match_mode)}</td>'
            f'<td>{html.escape(rule.pattern)}</td>'
            f'<td>{html.escape(rule.group)}</td>'
            f'<td>{html.escape(rule.comment)}</td>'
            f'<td>{_render_name_exclusion_toggle(rule)}</td>'
            '</tr>'
        )
    return header + ''.join(rows) + '</tbody></table>'


def _render_name_exclusion_toggle(rule: NameExclusionRule) -> str:
    next_enabled = "0" if rule.enabled else "1"
    button_label = "Выключить" if rule.enabled else "Включить"
    scope_value = html.escape(rule.scope, quote=True)
    mode_value = html.escape(rule.match_mode, quote=True)
    pattern_value = html.escape(rule.pattern, quote=True)
    return (
        '<form class="table-action" method="post" action="/admin/name-exclusions/toggle">'
        f'<input type="hidden" name="scope" value="{scope_value}">'
        f'<input type="hidden" name="match_mode" value="{mode_value}">'
        f'<input type="hidden" name="pattern" value="{pattern_value}">'
        f'<input type="hidden" name="enabled" value="{next_enabled}">'
        f'<button type="submit">{button_label}</button>'
        '</form>'
    )


def render_admin_settings(
    settings_rows: list[tuple[str, str]],
    *,
    catalog_rows: int = 0,
    section_mappings: list[ManualSectionMapping] | None = None,
    error: str = "",
    notice: str = "",
) -> str:
    mappings = [] if section_mappings is None else section_mappings
    content = (
        '<section class="admin-panel">'
        '<h2 class="section">Настройки и диагностика</h2>'
        '<p>Сводка по базе, конфигам и накопленным админ-таблицам.</p>'
        f'{_render_admin_message(error, notice)}'
        f'{_render_settings_table(settings_rows)}'
        f'{_render_manual_section_mapping_form()}'
        f'{_render_manual_section_mapping_table(mappings)}'
        f'{_render_catalog_clear_form(catalog_rows)}'
        '</section>'
    )
    return render(
        "admin.html",
        title="Настройки",
        subtitle="Раздел администрирования автоподборщика.",
        admin_nav=_render_admin_nav(active_slug="settings"),
        content=content,
    )


def _render_settings_table(settings_rows: list[tuple[str, str]]) -> str:
    if not settings_rows:
        return '<p class="muted">Диагностика пока недоступна.</p>'

    rows = []
    for label, value in settings_rows:
        rows.append(
            '<tr>'
            f'<th>{html.escape(label)}</th>'
            f'<td>{html.escape(value)}</td>'
            '</tr>'
        )
    return '<table class="preview"><tbody>' + ''.join(rows) + '</tbody></table>'


def _render_manual_section_mapping_form() -> str:
    return (
        '<form class="admin-form" method="post" action="/admin/section-mappings/add">'
        '<h2 class="section">Соответствия ГЭСН → раздел ЕКР</h2>'
        '<p class="muted">Ручные соответствия имеют приоритет выше встроенного справочника и fallback-логики.</p>'
        '<label>Код ГЭСН / ФЕР / ТЕР'
        '<input type="text" name="code" placeholder="Например, ГЭСН20-06-021-01" required>'
        '</label>'
        '<label>Раздел ЕКР'
        '<input type="text" name="section_code" placeholder="Например, 11" required>'
        '</label>'
        '<label>Комментарий'
        '<textarea name="comment" placeholder="Короткое пояснение"></textarea>'
        '</label>'
        '<button type="submit">Добавить / обновить</button>'
        '</form>'
    )


def _render_manual_section_mapping_table(mappings: list[ManualSectionMapping]) -> str:
    if not mappings:
        return '<p class="muted">Ручные соответствия пока не записаны.</p>'

    header = (
        '<table class="preview"><thead><tr>'
        '<th>Вкл.</th>'
        '<th>Код</th>'
        '<th>Нормализованный код</th>'
        '<th>Раздел</th>'
        '<th>Комментарий</th>'
        '<th>Действие</th>'
        '</tr></thead><tbody>'
    )
    rows = []
    for mapping in mappings:
        rows.append(
            '<tr>'
            f'<td>{_enabled_label(mapping.enabled)}</td>'
            f'<td>{html.escape(mapping.code)}</td>'
            f'<td>{html.escape(mapping.code_norm)}</td>'
            f'<td>{html.escape(mapping.section_code)}</td>'
            f'<td>{html.escape(mapping.comment)}</td>'
            f'<td>{_render_manual_section_mapping_actions(mapping)}</td>'
            '</tr>'
        )
    return header + ''.join(rows) + '</tbody></table>'


def _render_manual_section_mapping_actions(mapping: ManualSectionMapping) -> str:
    next_enabled = "0" if mapping.enabled else "1"
    button_label = "Выключить" if mapping.enabled else "Включить"
    code_value = html.escape(mapping.code_norm, quote=True)
    return (
        '<form class="table-action" method="post" action="/admin/section-mappings/toggle">'
        f'<input type="hidden" name="code" value="{code_value}">'
        f'<input type="hidden" name="enabled" value="{next_enabled}">'
        f'<button type="submit">{button_label}</button>'
        '</form>'
    )

def render_admin_task_colors(
    entries: list[TaskColorEntry],
    reasons: list[TaskHighlightReason],
    error: str = "",
    notice: str = "",
) -> str:
    content = (
        '<section class="admin-panel">'
        '<h2 class="section">Синие задачи</h2>'
        '<p>Задачи из этого списка не блокируют подбор аналогов. Их аналоги остаются в результате, но должны подсвечиваться выбранным цветом.</p>'
        f'{_render_admin_message(error, notice)}'
        f'{_render_task_color_form(reasons)}'
        f'{_render_task_color_table(entries, reasons)}'
        '<h2 class="section">Причины подсветки и цвета</h2>'
        '<p>Реестр причин: подпись пишется в обработанном файле прямо над номером задачи, цвет заливает столбец её аналогов.</p>'
        f'{_render_reason_form()}'
        f'{_render_reason_table(reasons)}'
        '</section>'
    )
    return render(
        "admin.html",
        title="Синие задачи",
        subtitle="Раздел администрирования автоподборщика.",
        admin_nav=_render_admin_nav(active_slug="task-colors"),
        content=content,
    )


def _render_admin_message(error: str, notice: str) -> str:
    if error:
        return f'<p class="notice">{html.escape(error)}</p>'
    if notice:
        return f'<p class="notice-ok">{html.escape(notice)}</p>'
    return ""


def _render_task_color_form(reasons: list[TaskHighlightReason]) -> str:
    options = "".join(
        f'<option value="{html.escape(reason.key, quote=True)}">{html.escape(reason.label)}</option>'
        for reason in reasons
        if reason.enabled
    )
    if not options:
        options = '<option value="" disabled selected>Сначала добавьте причину ниже</option>'
    return (
        '<form class="admin-form" method="post" action="/admin/task-colors/add">'
        '<h2 class="section">Добавить или включить задачу</h2>'
        '<label>Номер задачи'
        '<input type="text" name="task_number" placeholder="Например, TASK-123" required>'
        '</label>'
        '<label>Причина'
        f'<select name="reason" required>{options}</select>'
        '</label>'
        '<label>Комментарий'
        '<textarea name="comment" placeholder="Короткое пояснение для админки"></textarea>'
        '</label>'
        '<button type="submit">Добавить / включить</button>'
        '</form>'
    )


def _render_task_color_table(
    entries: list[TaskColorEntry],
    reasons: list[TaskHighlightReason],
) -> str:
    if not entries:
        return '<p class="muted">Синие задачи пока не записаны.</p>'

    reason_by_key = {normalize_reason_key(reason.key): reason for reason in reasons}
    header = (
        '<table class="preview"><thead><tr>'
        '<th>Вкл.</th>'
        '<th>Номер задачи</th>'
        '<th>Причина</th>'
        '<th>Цвет</th>'
        '<th>Комментарий</th>'
        '<th>Действие</th>'
        '</tr></thead><tbody>'
    )
    rows = []
    for entry in entries:
        reason = reason_by_key.get(normalize_reason_key(entry.reason))
        if reason is not None:
            reason_label = reason.label
            colour_cell = _render_colour_swatch(reason.color_hex)
        elif entry.reason:
            reason_label = entry.reason
            colour_cell = _render_colour_swatch(LEGACY_REASON_COLOR) + ' <span class="muted">(вне реестра)</span>'
        else:
            reason_label = "\u2014"
            colour_cell = ""
        rows.append(
            '<tr>'
            f'<td>{_enabled_label(entry.enabled)}</td>'
            f'<td>{html.escape(entry.task_number)}</td>'
            f'<td>{html.escape(reason_label)}</td>'
            f'<td>{colour_cell}</td>'
            f'<td>{html.escape(entry.comment)}</td>'
            f'<td>{_render_task_color_toggle(entry)}</td>'
            '</tr>'
        )
    return header + ''.join(rows) + '</tbody></table>'


def _render_task_color_toggle(entry: TaskColorEntry) -> str:
    next_enabled = "0" if entry.enabled else "1"
    button_label = "Выключить" if entry.enabled else "Включить"
    task_value = html.escape(entry.task_number, quote=True)
    return (
        '<form class="table-action" method="post" action="/admin/task-colors/toggle">'
        f'<input type="hidden" name="task_number" value="{task_value}">'
        f'<input type="hidden" name="enabled" value="{next_enabled}">'
        f'<button type="submit">{button_label}</button>'
        '</form>'
    )


def _render_colour_swatch(color_hex: str) -> str:
    safe = html.escape(color_hex, quote=True)
    return (
        f'<span style="display:inline-block;width:14px;height:14px;background:#{safe};'
        'border:1px solid #cbd5e1;border-radius:3px;vertical-align:middle;'
        f'margin-right:6px;"></span>#{safe}'
    )


def _render_reason_form() -> str:
    return (
        '<form class="admin-form" method="post" action="/admin/task-colors/reasons/add">'
        '<label>Key (латиница, без пробелов)'
        '<input type="text" name="key" placeholder="Например, FOT" required>'
        '</label>'
        '<label>Подпись (пишется в файле над номером задачи)'
        '<input type="text" name="label" placeholder="Например, ФОТ" required>'
        '</label>'
        '<label>Цвет'
        '<input type="color" name="color_hex" value="#DDEBF7" required>'
        '</label>'
        '<button type="submit">Сохранить причину</button>'
        '</form>'
    )


def _render_reason_table(reasons: list[TaskHighlightReason]) -> str:
    if not reasons:
        return '<p class="muted">Причины пока не заданы.</p>'

    header = (
        '<table class="preview"><thead><tr>'
        '<th>Key</th>'
        '<th>Подпись</th>'
        '<th>Цвет</th>'
        '<th>Статус</th>'
        '<th>Действие</th>'
        '</tr></thead><tbody>'
    )
    rows = []
    for reason in reasons:
        rows.append(
            '<tr>'
            f'<td>{html.escape(reason.key)}</td>'
            f'<td>{html.escape(reason.label)}</td>'
            f'<td>{_render_colour_swatch(reason.color_hex)}</td>'
            f'<td>{_enabled_label(reason.enabled)}</td>'
            f'<td>{_render_reason_toggle(reason)}</td>'
            '</tr>'
        )
    return header + ''.join(rows) + '</tbody></table>'


def _render_reason_toggle(reason: TaskHighlightReason) -> str:
    next_enabled = "0" if reason.enabled else "1"
    button_label = "Выключить" if reason.enabled else "Включить"
    key_value = html.escape(reason.key, quote=True)
    return (
        '<form class="table-action" method="post" action="/admin/task-colors/reasons/toggle">'
        f'<input type="hidden" name="key" value="{key_value}">'
        f'<input type="hidden" name="enabled" value="{next_enabled}">'
        f'<button type="submit">{button_label}</button>'
        '</form>'
    )


def _enabled_label(enabled: bool) -> str:
    return "да" if enabled else "нет"


def render_admin_section(section_slug: str) -> str:
    section = _get_admin_section(section_slug)
    content = (
        '<section class="admin-panel">'
        f'<h2 class="section">{html.escape(section["title"])}</h2>'
        f'<p>{html.escape(section["description"])}</p>'
        f'<p class="notice-soft">{html.escape(section["status"])}</p>'
        "</section>"
    )
    return render(
        "admin.html",
        title=html.escape(section["title"]),
        subtitle="\u0420\u0430\u0437\u0434\u0435\u043b \u0430\u0434\u043c\u0438\u043d\u0438\u0441\u0442\u0440\u0438\u0440\u043e\u0432\u0430\u043d\u0438\u044f \u0430\u0432\u0442\u043e\u043f\u043e\u0434\u0431\u043e\u0440\u0449\u0438\u043a\u0430.",
        admin_nav=_render_admin_nav(active_slug=section_slug),
        content=content,
    )


def _get_admin_section(section_slug: str) -> dict[str, str]:
    for section in ADMIN_SECTIONS:
        if section["slug"] == section_slug:
            return section
    raise KeyError(section_slug)


def _render_admin_card(section: dict[str, str]) -> str:
    href = f'/admin/{quote(section["slug"])}'
    return (
        f'<a class="admin-card" href="{href}">'
        f'<strong>{html.escape(section["title"])}</strong>'
        f'<span>{html.escape(section["description"])}</span>'
        "</a>"
    )


def _render_admin_nav(active_slug: str) -> str:
    links = ['<a class="admin-nav-link" href="/admin">\u0413\u043b\u0430\u0432\u043d\u0430\u044f</a>']
    for section in ADMIN_SECTIONS:
        classes = "admin-nav-link"
        if section["slug"] == active_slug:
            classes += " active"
        links.append(
            f'<a class="{classes}" href="/admin/{quote(section["slug"])}">'
            f'{html.escape(section["title"])}'
            "</a>"
        )
    return "\n".join(links)
