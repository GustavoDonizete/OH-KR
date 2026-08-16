"""
operations.py
Regras de negócio: cada função aqui é uma ação que o app pode disparar
(criar time, editar meta de KR, excluir com cascata, etc). Toda escrita
passa por excel_store.mutate(), que cuida de versão otimista, backup,
arquivo bloqueado e log de auditoria.

Modelo: a RT pode ter vários OKRs por ciclo. Cada KR pertence a um OKR da
RT e, opcionalmente, a um time (time_id vazio = "todos os times").
"""
from excel_store import (
    append_row,
    delete_row,
    delete_rows_matching,
    delete_rows_matching_any,
    find_row_idx,
    mutate,
    new_id,
    rows,
    update_row,
    write_meta,
)


def _num(v, default=0):
    try:
        return float(v) if v not in (None, "") else default
    except (TypeError, ValueError):
        return default


def _row(wb, sheet, row_id):
    return next((r for r in rows(wb, sheet) if r["id"] == row_id), None)


# ---------------------------------------------------------------- cycles ---
def create_cycle(who, expected_version, name, start_date, end_date, set_active=True):
    cid = new_id()

    def apply(wb):
        append_row(wb, "Cycles", {"id": cid, "name": name, "start_date": start_date, "end_date": end_date})
        if set_active:
            write_meta(wb["Meta"], "active_cycle_id", cid)
        return ("cycle_created", f'Novo ciclo "{name}" criado' + (" e definido como atual" if set_active else ""), cid)

    result = mutate(expected_version, who, apply)
    result["id"] = cid
    return result


def set_active_cycle(who, expected_version, cycle_id):
    def apply(wb):
        write_meta(wb["Meta"], "active_cycle_id", cycle_id)
        return None

    return mutate(expected_version, who, apply)


# ----------------------------------------------------------------- teams ---
def create_team(who, expected_version, name, responsible):
    tid = new_id()

    def apply(wb):
        append_row(wb, "Teams", {"id": tid, "name": name, "responsible": responsible})
        return None

    result = mutate(expected_version, who, apply)
    result["id"] = tid
    return result


def update_team(who, expected_version, team_id, name, responsible):
    def apply(wb):
        idx = find_row_idx(wb, "Teams", team_id)
        if idx is None:
            raise ValueError("Time não encontrado.")
        old = _row(wb, "Teams", team_id)
        diffs = []
        if old["name"] != name:
            diffs.append(f'nome "{old["name"]}" → "{name}"')
        if (old["responsible"] or "") != (responsible or ""):
            diffs.append(f'responsável "{old["responsible"] or "—"}" → "{responsible or "—"}"')
        update_row(wb, "Teams", idx, {"name": name, "responsible": responsible})
        if not diffs:
            return None
        return ("team_edit", f"Time: {', '.join(diffs)}", team_id)

    return mutate(expected_version, who, apply)


def delete_team(who, expected_version, team_id):
    def apply(wb):
        team = _row(wb, "Teams", team_id)
        if team is None:
            raise ValueError("Time não encontrado.")
        all_krs = rows(wb, "KRs")
        affected = [k for k in all_krs if team_id in (k["team_ids"] or "").split(",")]
        fully_owned_ids = {k["id"] for k in affected if [t for t in (k["team_ids"] or "").split(",") if t] == [team_id]}
        child_ids = {k["id"] for k in all_krs if k["parent_kr_id"] in fully_owned_ids}
        remove_ids = fully_owned_ids | child_ids
        n_updates = delete_rows_matching_any(wb, "Updates", "kr_id", list(remove_ids))
        if remove_ids:
            delete_rows_matching_any(wb, "KRs", "id", list(remove_ids))
        shared = [k for k in affected if k["id"] not in fully_owned_ids]
        for k in shared:
            idx = find_row_idx(wb, "KRs", k["id"])
            if idx is None:
                continue
            remaining = [t for t in (k["team_ids"] or "").split(",") if t and t != team_id]
            update_row(wb, "KRs", idx, {"team_ids": ",".join(remaining)})
        idx = find_row_idx(wb, "Teams", team_id)
        delete_row(wb, "Teams", idx)
        parts = []
        if remove_ids:
            parts.append(f"{len(remove_ids)} KR(s) excluído(s)")
        if n_updates:
            parts.append(f"{n_updates} atualização(ões)")
        if shared:
            parts.append(f"time removido de {len(shared)} KR(s) compartilhados")
        summary = f'Time "{team["name"]}" excluído' + (f" ({'; '.join(parts)})" if parts else "")
        return ("delete", summary, team_id)

    return mutate(expected_version, who, apply)


# -------------------------------------------------------------- RT OKRs ---
def create_rt_okr(who, expected_version, cycle_id, objective):
    oid = new_id()

    def apply(wb):
        append_row(wb, "RTOkrs", {"id": oid, "cycle_id": cycle_id, "objective": objective})
        return ("rt_okr_created", f'Novo OKR da RT criado: "{objective}"', oid)

    result = mutate(expected_version, who, apply)
    result["id"] = oid
    return result


def update_rt_okr(who, expected_version, okr_id, objective):
    def apply(wb):
        idx = find_row_idx(wb, "RTOkrs", okr_id)
        if idx is None:
            raise ValueError("OKR não encontrado.")
        old = _row(wb, "RTOkrs", okr_id)
        update_row(wb, "RTOkrs", idx, {"objective": objective})
        if old["objective"] == objective:
            return None
        return ("rt_okr_edit", f'Objetivo da RT: "{old["objective"]}" → "{objective}"', okr_id)

    return mutate(expected_version, who, apply)


def delete_rt_okr(who, expected_version, okr_id):
    def apply(wb):
        okr = _row(wb, "RTOkrs", okr_id)
        if okr is None:
            raise ValueError("OKR não encontrado.")
        krs = [k for k in rows(wb, "KRs") if k["okr_id"] == okr_id]
        kr_ids = [k["id"] for k in krs]
        n_updates = delete_rows_matching_any(wb, "Updates", "kr_id", kr_ids)
        delete_rows_matching(wb, "KRs", "okr_id", okr_id)
        idx = find_row_idx(wb, "RTOkrs", okr_id)
        delete_row(wb, "RTOkrs", idx)
        summary = f'OKR da RT "{okr["objective"]}" excluído' + (
            f" (cascata: {len(krs)} KR(s), {n_updates} atualização(ões))" if krs else ""
        )
        return ("delete", summary, okr_id)

    return mutate(expected_version, who, apply)


# ------------------------------------------------------------------- KRs ---
def _team_label(team_ids_str, teams_by_id):
    ids = [i for i in (team_ids_str or "").split(",") if i]
    if not ids:
        return "Todos os times"
    return ", ".join(teams_by_id.get(i, {}).get("name", "time removido") for i in ids)


def create_kr(who, expected_version, okr_id, team_ids, title, unit, baseline, target, parent_kr_id=None):
    kid = new_id()

    def apply(wb):
        # a child KR always lives under the same OKR as its parent, regardless
        # of what the form said — keeps the hierarchy consistent
        final_okr_id = okr_id
        if parent_kr_id:
            parent = _row(wb, "KRs", parent_kr_id)
            if parent is None:
                raise ValueError("KR pai não encontrado.")
            final_okr_id = parent["okr_id"]
        append_row(wb, "KRs", {
            "id": kid, "okr_id": final_okr_id, "parent_kr_id": parent_kr_id or "", "team_ids": team_ids or "",
            "title": title, "unit": unit, "baseline": _num(baseline), "target": _num(target),
        })
        return None

    result = mutate(expected_version, who, apply)
    result["id"] = kid
    return result


def update_kr(who, expected_version, kr_id, title, unit, baseline, target, team_ids, parent_kr_id, teams_by_id, okrs_by_id):
    def apply(wb):
        idx = find_row_idx(wb, "KRs", kr_id)
        if idx is None:
            raise ValueError("KR não encontrado.")
        old = _row(wb, "KRs", kr_id)
        diffs = []
        if old["title"] != title:
            diffs.append(f'título "{old["title"]}" → "{title}"')
        if _num(old["baseline"]) != _num(baseline):
            diffs.append(f'base {old["baseline"]} → {baseline}')
        if _num(old["target"]) != _num(target):
            diffs.append(f'meta {old["target"]} → {target}')
        if (old["unit"] or "") != (unit or ""):
            diffs.append(f'unidade "{old["unit"] or ""}" → "{unit or ""}"')

        new_team_ids = team_ids or ""
        old_team_ids = old["team_ids"] or ""
        if old_team_ids != new_team_ids:
            diffs.append(f'time(s) "{_team_label(old_team_ids, teams_by_id)}" → "{_team_label(new_team_ids, teams_by_id)}"')

        new_parent = parent_kr_id or ""
        old_parent = old["parent_kr_id"] or ""
        if new_parent == kr_id:
            raise ValueError("Um KR não pode ser pai de si mesmo.")
        if old_parent != new_parent:
            old_label = _row(wb, "KRs", old_parent)["title"] if old_parent else "nenhum (KR de topo)"
            new_label = _row(wb, "KRs", new_parent)["title"] if new_parent else "nenhum (KR de topo)"
            diffs.append(f'KR pai "{old_label}" → "{new_label}"')

        # OKR follows the parent when there's one, so the hierarchy can't get inconsistent
        new_okr = old["okr_id"]
        if new_parent:
            parent_row = _row(wb, "KRs", new_parent)
            if parent_row is None:
                raise ValueError("KR pai não encontrado.")
            new_okr = parent_row["okr_id"]

        update_row(wb, "KRs", idx, {
            "title": title, "unit": unit, "baseline": _num(baseline), "target": _num(target),
            "team_ids": new_team_ids, "parent_kr_id": new_parent, "okr_id": new_okr,
        })
        if not diffs:
            return None
        return ("kr_meta_edit", f'KR "{old["title"]}": {", ".join(diffs)}', kr_id)

    return mutate(expected_version, who, apply)


def delete_kr(who, expected_version, kr_id):
    def apply(wb):
        kr = _row(wb, "KRs", kr_id)
        if kr is None:
            raise ValueError("KR não encontrado.")
        children = [k for k in rows(wb, "KRs") if k["parent_kr_id"] == kr_id]
        child_ids = [k["id"] for k in children]
        all_ids = [kr_id] + child_ids
        n_updates = delete_rows_matching_any(wb, "Updates", "kr_id", all_ids)
        if children:
            delete_rows_matching(wb, "KRs", "parent_kr_id", kr_id)
        idx = find_row_idx(wb, "KRs", kr_id)
        delete_row(wb, "KRs", idx)
        parts = []
        if children:
            parts.append(f"{len(children)} KR(s) de squad")
        if n_updates:
            parts.append(f"{n_updates} atualização(ões)")
        summary = f'KR "{kr["title"]}" excluído' + (f" (cascata: {', '.join(parts)})" if parts else "")
        return ("delete", summary, kr_id)

    return mutate(expected_version, who, apply)


# --------------------------------------------------------------- updates ---
def create_update(who, expected_version, kr_id, title, description, value, responsible, date):
    uid = new_id()

    def apply(wb):
        append_row(wb, "Updates", {
            "id": uid, "kr_id": kr_id, "title": title, "description": description,
            "value": _num(value), "responsible": responsible, "date": date,
        })
        return None

    result = mutate(expected_version, who, apply)
    result["id"] = uid
    return result


def update_update(who, expected_version, update_id, kr_id, title, description, value, responsible, date, kr_label_fn):
    def apply(wb):
        idx = find_row_idx(wb, "Updates", update_id)
        if idx is None:
            raise ValueError("Registro não encontrado.")
        old = _row(wb, "Updates", update_id)
        diffs = []
        if (old["title"] or "") != (title or ""):
            diffs.append(f'título "{old["title"]}" → "{title}"')
        if _num(old["value"]) != _num(value):
            diffs.append(f'valor {old["value"]} → {value}')
        if old["date"] != date:
            diffs.append(f'data {old["date"]} → {date}')
        if old["responsible"] != responsible:
            diffs.append(f'responsável "{old["responsible"]}" → "{responsible}"')
        if old["kr_id"] != kr_id:
            diffs.append(f'KR "{kr_label_fn(old["kr_id"])}" → "{kr_label_fn(kr_id)}"')
        update_row(wb, "Updates", idx, {
            "kr_id": kr_id, "title": title, "description": description,
            "value": _num(value), "responsible": responsible, "date": date,
        })
        if not diffs:
            return None
        label = old["title"] or kr_label_fn(old["kr_id"])
        return ("kpi_edit", f'Registro "{label}" ({old["date"]}): {", ".join(diffs)}', update_id)

    return mutate(expected_version, who, apply)


def delete_update(who, expected_version, update_id, kr_label_fn):
    def apply(wb):
        u = _row(wb, "Updates", update_id)
        if u is None:
            raise ValueError("Registro não encontrado.")
        idx = find_row_idx(wb, "Updates", update_id)
        delete_row(wb, "Updates", idx)
        label = u["title"] or kr_label_fn(u["kr_id"])
        summary = f'Registro "{label}" ({u["date"]}, valor {u["value"]}) excluído'
        return ("delete", summary, update_id)

    return mutate(expected_version, who, apply)
