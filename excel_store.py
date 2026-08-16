"""
excel_store.py
Camada de acesso a dados: o Excel é o banco de dados.

Conceitos-chave:
- Cada gravação le o workbook inteiro, aplica a mudança e salva de volta.
- Controle de versão otimista: existe um numero de versao na aba "Meta".
  Toda escrita exige a versao que o cliente tinha em maos; se nao bater,
  a escrita e recusada (ConflictError) para nao sobrescrever silenciosamente
  o trabalho de outra pessoa.
- Backup automatico antes de cada escrita bem-sucedida (mantem as ultimas N).
- PermissionError (arquivo aberto no Excel Desktop, ou OneDrive sincronizando)
  e capturado e reportado de forma amigavel via StorageError.
"""
import json
import os
import shutil
import uuid
from datetime import datetime

from openpyxl import Workbook, load_workbook

from paths import app_dir

MAX_BACKUPS = 20

SHEETS = [
    "Meta",
    "Cycles",
    "Teams",
    "RTOkrs",
    "KRs",
    "Updates",
    "AuditLog",
]

# Sheets from the previous schema (one RT OKR per cycle + separate squad OKR
# layer). Migrated automatically into "KRs" the first time an old file is
# opened, then removed.
LEGACY_SHEETS = ["RTKrs", "SquadOkrs", "SquadKrs"]

HEADERS = {
    "Meta": ["key", "value"],
    "Cycles": ["id", "name", "start_date", "end_date"],
    "Teams": ["id", "name", "responsible"],
    "RTOkrs": ["id", "cycle_id", "objective"],
    # team_id empty string means "todos os times" (not owned by one specific squad)
    # team_ids: comma-separated team ids; empty string means "todos os times".
    # parent_kr_id: empty for a top-level (RT) KR; set when this is a squad KR
    # that contributes to that parent KR.
    "KRs": ["id", "okr_id", "parent_kr_id", "team_ids", "title", "unit", "baseline", "target"],
    "Updates": ["id", "kr_id", "title", "description", "value", "responsible", "date"],
    "AuditLog": ["id", "ts", "who", "action", "summary", "entity_id"],
}


class StorageError(Exception):
    """Raised when the Excel file can't be read/written (locked, missing, etc)."""


class ConflictError(Exception):
    """Raised when the caller's expected_version doesn't match the current one."""


def new_id():
    return uuid.uuid4().hex[:10]


def _config_path():
    return os.path.join(app_dir(), "config.json")


def get_excel_path():
    """Reads config.json for the shared Excel path; falls back to ./data/okrs.xlsx."""
    default_path = os.path.join(app_dir(), "data", "okrs.xlsx")
    cfg_path = _config_path()
    if os.path.exists(cfg_path):
        try:
            with open(cfg_path, "r", encoding="utf-8") as f:
                cfg = json.load(f)
            path = cfg.get("excel_path")
            if path:
                path = os.path.expandvars(os.path.expanduser(path))
                if not os.path.isabs(path):
                    path = os.path.join(app_dir(), path)
                return path
        except Exception:
            pass
    return default_path


def _ensure_workbook(path):
    """Creates a fresh workbook with all sheets/headers if the file doesn't exist yet."""
    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb = Workbook()
    default_sheet = wb.active
    wb.remove(default_sheet)
    for name in SHEETS:
        ws = wb.create_sheet(name)
        ws.append(HEADERS[name])
    # seed Meta
    meta_ws = wb["Meta"]
    meta_ws.append(["version", "0"])
    meta_ws.append(["last_updated_by", ""])
    meta_ws.append(["last_updated_at", ""])
    meta_ws.append(["active_cycle_id", ""])
    wb.save(path)
    return wb


def _migrate_legacy_krs(wb):
    """One-time migration from the old schema (one RT OKR per cycle, plus a
    separate Squad-OKR layer) into the unified "KRs" sheet. Idempotent: if
    "KRs" already exists, does nothing. Returns True if it changed the
    workbook (so the caller knows to save it)."""
    if "KRs" in wb.sheetnames:
        return False

    kr_ws = wb.create_sheet("KRs")
    kr_ws.append(HEADERS["KRs"])

    # Old RT KRs belonged to nobody in particular -> "todos os times" (team_ids "")
    rt_kr_to_okr = {}
    if "RTKrs" in wb.sheetnames:
        for row in _sheet_to_dicts(wb["RTKrs"]):
            rt_kr_to_okr[row["id"]] = row["rt_okr_id"]
            kr_ws.append([row["id"], row["rt_okr_id"], "", "", row["title"], row["unit"], row["baseline"], row["target"]])

    squad_okr_team = {}
    squad_okr_cycle = {}
    if "SquadOkrs" in wb.sheetnames:
        for row in _sheet_to_dicts(wb["SquadOkrs"]):
            squad_okr_team[row["id"]] = row["team_id"]
            squad_okr_cycle[row["id"]] = row["cycle_id"]

    first_rt_okr_by_cycle = {}
    if "RTOkrs" in wb.sheetnames:
        for row in _sheet_to_dicts(wb["RTOkrs"]):
            first_rt_okr_by_cycle.setdefault(row["cycle_id"], row["id"])

    if "SquadKrs" in wb.sheetnames:
        for row in _sheet_to_dicts(wb["SquadKrs"]):
            team_id = squad_okr_team.get(row["squad_okr_id"], "") or ""
            aligned = row.get("aligned_rt_kr_id") or None
            okr_id = rt_kr_to_okr.get(aligned) if aligned else None
            if not okr_id:
                cycle_id = squad_okr_cycle.get(row["squad_okr_id"])
                okr_id = first_rt_okr_by_cycle.get(cycle_id)
            if not okr_id:
                continue  # no RT OKR to attach this legacy KR to; can't migrate it safely
            # the old "aligned to" link becomes a real parent KR relationship now
            parent_kr_id = aligned if (aligned and aligned in rt_kr_to_okr) else ""
            kr_ws.append([row["id"], okr_id, parent_kr_id, team_id, row["title"], row["unit"], row["baseline"], row["target"]])

    for name in LEGACY_SHEETS:
        if name in wb.sheetnames:
            del wb[name]

    return True


def _migrate_kr_team_ids(wb):
    """Migrates the KRs sheet from the immediately-previous shape (single
    team_id column, no parent_kr_id) into the current one. Idempotent."""
    if "KRs" not in wb.sheetnames:
        return False
    ws = wb["KRs"]
    header = [c.value for c in ws[1]] if ws.max_row >= 1 else []
    if "parent_kr_id" in header:
        return False  # already on the current schema
    old_rows = _sheet_to_dicts(ws)
    wb.remove(ws)
    new_ws = wb.create_sheet("KRs")
    new_ws.append(HEADERS["KRs"])
    for r in old_rows:
        new_ws.append([r["id"], r["okr_id"], "", r.get("team_id") or "", r["title"], r["unit"], r["baseline"], r["target"]])
    return True


def _load(path):
    if not os.path.exists(path):
        return _ensure_workbook(path)
    try:
        wb = load_workbook(path)
    except PermissionError:
        raise StorageError(
            "Não foi possível abrir o arquivo Excel — ele pode estar aberto em outro programa "
            "(feche o Excel se estiver com o arquivo aberto) ou o OneDrive está sincronizando."
        )
    except Exception as e:
        raise StorageError(f"O arquivo Excel parece corrompido ou inválido: {e}")
    # make sure all expected sheets exist (schema migration safety net)
    changed = False
    if _migrate_legacy_krs(wb):
        changed = True
    if _migrate_kr_team_ids(wb):
        changed = True
    for name in SHEETS:
        if name not in wb.sheetnames:
            ws = wb.create_sheet(name)
            ws.append(HEADERS[name])
            changed = True
    if "Meta" in wb.sheetnames:
        meta_keys = {row[0].value for row in wb["Meta"].iter_rows(min_row=1) if row[0].value}
        meta_ws = wb["Meta"]
        for key, default in [("version", "0"), ("last_updated_by", ""), ("last_updated_at", ""), ("active_cycle_id", "")]:
            if key not in meta_keys:
                meta_ws.append([key, default])
                changed = True
    if changed:
        try:
            wb.save(path)
        except PermissionError:
            pass  # non-fatal; will retry on next real write
    return wb


def _sheet_to_dicts(ws):
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
    headers = rows[0]
    out = []
    for r in rows[1:]:
        if r[0] is None:
            continue
        out.append({headers[i]: r[i] for i in range(len(headers))})
    return out


def _meta_dict(wb):
    ws = wb["Meta"]
    return {row[0]: row[1] for row in ws.iter_rows(min_row=1, values_only=True) if row[0]}


def write_meta(ws, key, value):
    for row in ws.iter_rows(min_row=1):
        if row[0].value == key:
            row[1].value = value
            return
    ws.append([key, value])


_write_meta = write_meta  # internal alias


def rows(wb, sheet_name):
    """Public helper: sheet contents as list of dicts."""
    return _sheet_to_dicts(wb[sheet_name])


def find_row_idx(wb, sheet_name, id_value):
    ws = wb[sheet_name]
    id_col = HEADERS[sheet_name].index("id") + 1
    for r in range(2, ws.max_row + 1):
        if ws.cell(row=r, column=id_col).value == id_value:
            return r
    return None


def append_row(wb, sheet_name, record):
    ws = wb[sheet_name]
    row = [record.get(h, "") for h in HEADERS[sheet_name]]
    ws.append(row)


def update_row(wb, sheet_name, row_idx, record):
    ws = wb[sheet_name]
    for h, v in record.items():
        col = HEADERS[sheet_name].index(h) + 1
        ws.cell(row=row_idx, column=col).value = v


def delete_row(wb, sheet_name, row_idx):
    wb[sheet_name].delete_rows(row_idx)


def delete_rows_matching(wb, sheet_name, col_name, value):
    """Deletes every row where col_name == value; returns how many were removed."""
    ws = wb[sheet_name]
    col = HEADERS[sheet_name].index(col_name) + 1
    to_delete = [r for r in range(2, ws.max_row + 1) if ws.cell(row=r, column=col).value == value]
    for r in reversed(to_delete):
        ws.delete_rows(r)
    return len(to_delete)


def delete_rows_matching_any(wb, sheet_name, col_name, values):
    """Deletes every row where col_name is in values (a set/list); returns count removed."""
    if not values:
        return 0
    ws = wb[sheet_name]
    col = HEADERS[sheet_name].index(col_name) + 1
    values = set(values)
    to_delete = [r for r in range(2, ws.max_row + 1) if ws.cell(row=r, column=col).value in values]
    for r in reversed(to_delete):
        ws.delete_rows(r)
    return len(to_delete)



def read_all():
    """Returns the full dataset as plain dicts/lists, plus meta (version, last update info)."""
    path = get_excel_path()
    wb = _load(path)
    data = {name: _sheet_to_dicts(wb[name]) for name in SHEETS if name != "Meta"}
    meta = _meta_dict(wb)
    data["meta"] = {
        "version": int(meta.get("version") or 0),
        "last_updated_by": meta.get("last_updated_by") or None,
        "last_updated_at": meta.get("last_updated_at") or None,
        "active_cycle_id": meta.get("active_cycle_id") or None,
        "path": path,
    }
    return data


def _backup(path):
    try:
        backups_dir = os.path.join(os.path.dirname(path), "backups")
        os.makedirs(backups_dir, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        dest = os.path.join(backups_dir, f"okrs_{stamp}.xlsx")
        shutil.copy2(path, dest)
        # keep only the most recent MAX_BACKUPS
        existing = sorted(
            [f for f in os.listdir(backups_dir) if f.startswith("okrs_") and f.endswith(".xlsx")]
        )
        for old in existing[:-MAX_BACKUPS]:
            os.remove(os.path.join(backups_dir, old))
    except Exception:
        pass  # backups are best-effort, never block a save because of them


def mutate(expected_version, who, apply_fn):
    """
    Core write primitive. Loads the workbook, checks the version, lets apply_fn
    mutate the openpyxl sheets directly.

    apply_fn(wb) -> None | (action, summary, entity_id)
        Return None to skip the audit log (e.g. just switching the active cycle).
        Return a tuple to append one audit row describing what changed.
        Raise ValueError for validation errors (surfaced to the caller as 400).

    Handles version conflicts, automatic backup, and locked-file errors.
    """
    path = get_excel_path()
    wb = _load(path)
    meta = _meta_dict(wb)
    current_version = int(meta.get("version") or 0)

    if expected_version is not None and int(expected_version) != current_version:
        raise ConflictError(
            "Os dados foram atualizados por outra pessoa enquanto você editava. "
            "Recarregue a página antes de salvar."
        )

    audit = apply_fn(wb)

    new_version = current_version + 1
    now_iso = datetime.now().isoformat(timespec="seconds")
    if audit:
        action, summary, entity_id = audit
        audit_ws = wb["AuditLog"]
        audit_ws.append([new_id(), now_iso, who, action, summary, entity_id])

    meta_ws = wb["Meta"]
    _write_meta(meta_ws, "version", str(new_version))
    _write_meta(meta_ws, "last_updated_by", who)
    _write_meta(meta_ws, "last_updated_at", now_iso)

    if os.path.exists(path):
        _backup(path)

    try:
        wb.save(path)
    except PermissionError:
        raise StorageError(
            "Não foi possível salvar — o arquivo Excel está aberto em outro programa "
            "(feche o Excel se estiver com o arquivo aberto) ou o OneDrive está sincronizando. "
            "Tente novamente em alguns segundos."
        )

    return {"version": new_version, "last_updated_by": who, "last_updated_at": now_iso}


def check_connection():
    """Lightweight health check used by the status indicator, without mutating anything."""
    path = get_excel_path()
    try:
        wb = _load(path)
        meta = _meta_dict(wb)
        return {
            "ok": True,
            "error": None,
            "path": path,
            "version": int(meta.get("version") or 0),
            "last_updated_by": meta.get("last_updated_by") or None,
            "last_updated_at": meta.get("last_updated_at") or None,
        }
    except StorageError as e:
        return {"ok": False, "error": str(e), "path": path, "version": None, "last_updated_by": None, "last_updated_at": None}
    except Exception as e:
        return {"ok": False, "error": f"Erro inesperado: {e}", "path": path, "version": None, "last_updated_by": None, "last_updated_at": None}
