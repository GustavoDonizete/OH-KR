"""
app.py — Painel OKRs (Hiperautomação)
Flask "clássico": cada página é HTML pronto (Jinja2), cada ação é um
formulário que faz POST e volta pra mesma tela. Sem API JSON, sem
JavaScript próprio — o navegador faz o trabalho de sempre.
"""
import getpass
import threading
import webbrowser
from datetime import datetime

from flask import Flask, flash, redirect, render_template, request, url_for

import excel_store
import operations
from paths import resource_path

app = Flask(
    __name__,
    template_folder=resource_path("templates"),
    static_folder=resource_path("static"),
)
app.secret_key = "painel-okrs-local"  # app 100% local (127.0.0.1); não precisa ser secreto

PORT = 5177


def current_user():
    try:
        return getpass.getuser()
    except Exception:
        return "desconhecido"


def _num(v, default=0):
    try:
        return float(v) if v not in (None, "") else default
    except (TypeError, ValueError):
        return default


def _today():
    return datetime.now().strftime("%Y-%m-%d")


def fmt_date(d):
    if not d:
        return ""
    try:
        return datetime.strptime(str(d)[:10], "%Y-%m-%d").strftime("%d/%m/%Y")
    except ValueError:
        return d


def fmt_datetime(iso):
    if not iso:
        return ""
    try:
        return datetime.fromisoformat(iso).strftime("%d/%m/%y %H:%M")
    except ValueError:
        return iso


def progress_pct(kr, current_value):
    baseline = _num(kr.get("baseline"))
    target = _num(kr.get("target"))
    val = baseline if current_value is None else _num(current_value)
    if target == baseline:
        return 100.0 if val >= target else 0.0
    return max(0.0, min(100.0, (val - baseline) / (target - baseline) * 100))


def status_color(pct):
    if pct >= 90:
        return "#1E8A6E"
    if pct >= 50:
        return "#F5A623"
    return "#D0453D"


def latest_update_for(kr_id, updates):
    rel = sorted([u for u in updates if u["kr_id"] == kr_id], key=lambda u: u["date"] or "", reverse=True)
    return rel[0] if rel else None


def team_label_for(team_ids_str, teams_by_id):
    ids = [i for i in (team_ids_str or "").split(",") if i]
    if not ids:
        return "Todos os times"
    return ", ".join(teams_by_id.get(i, {}).get("name", "time removido") for i in ids)


def kr_view(kr, updates, teams_by_id):
    """Enriches a raw KR row with everything a template needs to display it."""
    latest = latest_update_for(kr["id"], updates)
    pct = progress_pct(kr, latest["value"] if latest else None)
    team_ids = [i for i in (kr.get("team_ids") or "").split(",") if i]
    return {
        **kr,
        "latest_value": latest["value"] if latest else None,
        "pct": pct,
        "color": status_color(pct),
        "team_ids_list": team_ids,
        "team_name": team_label_for(kr.get("team_ids"), teams_by_id),
    }


def build_okr_tree(krs_for_okr, updates, teams_by_id):
    """Splits an OKR's flat KR list into top-level KRs, each carrying its
    own squad KRs (one level of nesting, matching the "KR da RT -> KRs de
    squad" relationship)."""
    children_by_parent = {}
    for k in krs_for_okr:
        if k.get("parent_kr_id"):
            children_by_parent.setdefault(k["parent_kr_id"], []).append(k)
    top = [k for k in krs_for_okr if not k.get("parent_kr_id")]
    result = []
    for k in top:
        kv = kr_view(k, updates, teams_by_id)
        kv["children"] = [kr_view(c, updates, teams_by_id) for c in children_by_parent.get(k["id"], [])]
        result.append(kv)
    return result


# ------------------------------------------------------------ shared state --
def load_view(cycle_id=None):
    """Everything a page needs: cycles, teams, this cycle's RT OKRs (each
    with its own KRs), the flattened KR list, connection status."""
    state = excel_store.read_all()
    meta = state["meta"]
    active_cycle_id = meta["active_cycle_id"]
    viewing_cycle_id = cycle_id or active_cycle_id
    cycles = sorted(state["Cycles"], key=lambda c: c["start_date"] or "", reverse=True)
    if not cycles:
        viewing_cycle_id = None

    rt_okrs = [o for o in state["RTOkrs"] if o["cycle_id"] == viewing_cycle_id]
    rt_okr_ids = {o["id"] for o in rt_okrs}
    krs_by_okr = {}
    for k in state["KRs"]:
        if k["okr_id"] in rt_okr_ids:
            krs_by_okr.setdefault(k["okr_id"], []).append(k)

    teams_by_id = {t["id"]: t for t in state["Teams"]}
    okrs_by_id = {o["id"]: o for o in rt_okrs}
    krs_by_id = {k["id"]: k for k in state["KRs"]}

    all_krs = []
    for o in rt_okrs:
        for k in krs_by_okr.get(o["id"], []):
            team_label = team_label_for(k.get("team_ids"), teams_by_id)
            parent = krs_by_id.get(k["parent_kr_id"]) if k.get("parent_kr_id") else None
            path = f'{o["objective"]}' + (f' → {parent["title"]}' if parent else "")
            all_krs.append({**k, "okr_objective": o["objective"], "team_label": team_label, "group_label": f"{path} · {team_label}"})

    kr_ids_in_cycle = {k["id"] for k in all_krs}
    updates = sorted([u for u in state["Updates"] if u["kr_id"] in kr_ids_in_cycle], key=lambda u: u["date"] or "", reverse=True)
    audit_log = sorted(state["AuditLog"], key=lambda a: a["ts"], reverse=True)

    return {
        "cycles": cycles,
        "active_cycle_id": active_cycle_id,
        "viewing_cycle_id": viewing_cycle_id,
        "teams": state["Teams"],
        "teams_by_id": teams_by_id,
        "rt_okrs": rt_okrs,
        "okrs_by_id": okrs_by_id,
        "krs_by_okr": krs_by_okr,
        "krs_by_id": krs_by_id,
        "all_krs": all_krs,
        "updates": updates,
        "audit_log": audit_log,
        "version": meta["version"],
    }


def kr_label(v, kr_id):
    kr = next((k for k in v["all_krs"] if k["id"] == kr_id), None)
    return f'{kr["title"]} · {kr["group_label"]}' if kr else "KR removido"


def base_ctx():
    status = excel_store.check_connection()
    if status.get("last_updated_at"):
        status["last_updated_at_fmt"] = fmt_datetime(status["last_updated_at"])
    return {
        "status": status,
        "current_user": current_user(),
        "today": _today(),
        "fmt_date": fmt_date,
        "fmt_datetime": fmt_datetime,
    }


def _next_url(default_endpoint, **default_args):
    return request.form.get("next") or url_for(default_endpoint, **default_args)


def _do(action_fn, next_url, success_msg=None):
    try:
        action_fn()
        if success_msg:
            flash(success_msg, "ok")
    except excel_store.ConflictError as e:
        flash(str(e), "error")
    except excel_store.StorageError as e:
        flash(str(e), "error")
    except ValueError as e:
        flash(str(e), "error")
    return redirect(next_url)


def _expected_version():
    v = request.form.get("expected_version")
    return int(v) if v not in (None, "") else None


# ------------------------------------------------------------------- pages --
@app.route("/")
def home():
    return redirect(url_for("config_page"))


@app.route("/config")
def config_page():
    sub = request.args.get("sub", "rt")
    cycle_id = request.args.get("cycle_id") or None
    v = load_view(cycle_id)
    ctx = base_ctx()
    ctx["sub"] = sub

    rt_okrs_view = []
    for o in v["rt_okrs"]:
        tree = build_okr_tree(v["krs_by_okr"].get(o["id"], []), v["updates"], v["teams_by_id"])
        rt_okrs_view.append({**o, "krs": tree})
    ctx["rt_okrs_view"] = rt_okrs_view

    team_kr_counts = {}
    for k in v["all_krs"]:
        for tid in [i for i in (k.get("team_ids") or "").split(",") if i]:
            team_kr_counts[tid] = team_kr_counts.get(tid, 0) + 1
    ctx["team_kr_counts"] = team_kr_counts

    def changes_for(entity_id):
        return [a for a in v["audit_log"] if a["entity_id"] == entity_id and a["action"] == "kr_meta_edit"]
    ctx["changes_for"] = changes_for

    return render_template("config.html", active_tab="config", **v, **ctx)


@app.route("/updates")
def updates_page():
    cycle_id = request.args.get("cycle_id") or None
    v = load_view(cycle_id)
    ctx = base_ctx()
    ctx["recent"] = v["updates"][:5]
    ctx["kr_label"] = lambda kr_id: kr_label(v, kr_id)
    return render_template("updates.html", active_tab="updates", **v, **ctx)


@app.route("/history")
def history_page():
    cycle_id = request.args.get("cycle_id") or None
    v = load_view(cycle_id)
    ctx = base_ctx()
    ctx["kr_label"] = lambda kr_id: kr_label(v, kr_id)
    return render_template("history.html", active_tab="history", **v, **ctx)


@app.route("/charts")
def charts_page():
    cycle_id = request.args.get("cycle_id") or None
    v = load_view(cycle_id)
    ctx = base_ctx()
    all_krs = v["all_krs"]
    kr_id = request.args.get("kr_id") or (all_krs[0]["id"] if all_krs else None)
    kr = next((k for k in all_krs if k["id"] == kr_id), None)
    ctx["selected_kr"] = kr
    if kr:
        series = sorted([u for u in v["updates"] if u["kr_id"] == kr["id"]], key=lambda u: u["date"] or "")
        ctx["series"] = series
        ctx["chart_svg"] = build_line_chart_svg(series, kr) if series else None
    overview = []
    for k in all_krs:
        latest = latest_update_for(k["id"], v["updates"])
        pct = progress_pct(k, latest["value"] if latest else None)
        overview.append({"title": k["title"], "group": k["group_label"], "pct": round(pct), "color": status_color(pct)})
    overview.sort(key=lambda r: r["pct"])
    ctx["overview"] = overview
    return render_template("charts.html", active_tab="charts", **v, **ctx)


def build_line_chart_svg(series, kr):
    W, H, padL, padR, padT, padB = 640, 260, 46, 20, 16, 30
    values = [_num(s["value"]) for s in series] + [_num(kr.get("baseline")), _num(kr.get("target"))]
    lo, hi = min(values), max(values)
    if lo == hi:
        lo -= 1
        hi += 1
    pad = (hi - lo) * 0.1 or 1
    lo -= pad
    hi += pad

    def x(i):
        return padL + (W - padL - padR) / 2 if len(series) <= 1 else padL + (i / (len(series) - 1)) * (W - padL - padR)

    def y(val):
        return padT + (1 - (val - lo) / (hi - lo)) * (H - padT - padB)

    points = " ".join(f"{x(i):.1f},{y(_num(s['value'])):.1f}" for i, s in enumerate(series))
    dots = "".join(
        f'<circle cx="{x(i):.1f}" cy="{y(_num(s["value"])):.1f}" r="4" fill="#10233F" stroke="#fff" stroke-width="1.5">'
        f'<title>{fmt_date(s["date"])}: {s["value"]}{kr.get("unit") or ""}{" — " + s["title"] if s.get("title") else ""}</title></circle>'
        for i, s in enumerate(series)
    )
    step = max(1, -(-len(series) // 6))
    labels = "".join(
        f'<text x="{x(i):.1f}" y="{H - padB + 16}" font-size="10" fill="#5B6472" text-anchor="middle">{fmt_date(s["date"])}</text>'
        for i, s in enumerate(series) if i % step == 0
    )
    target_y, base_y = y(_num(kr.get("target"))), y(_num(kr.get("baseline")))
    return (
        f'<svg viewBox="0 0 {W} {H}" style="width:100%; height:260px;">'
        f'<line x1="{padL}" y1="{target_y:.1f}" x2="{W - padR}" y2="{target_y:.1f}" stroke="#F5A623" stroke-dasharray="5 4" stroke-width="1.5"/>'
        f'<text x="{W - padR}" y="{target_y - 4:.1f}" font-size="10" fill="#F5A623" text-anchor="end">meta</text>'
        f'<line x1="{padL}" y1="{base_y:.1f}" x2="{W - padR}" y2="{base_y:.1f}" stroke="#5B6472" stroke-dasharray="3 3" stroke-width="1.5"/>'
        f'<text x="{W - padR}" y="{base_y - 4:.1f}" font-size="10" fill="#5B6472" text-anchor="end">base</text>'
        f'<polyline points="{points}" fill="none" stroke="#10233F" stroke-width="2.5"/>'
        f"{dots}{labels}"
        f'<line x1="{padL}" y1="{H - padB}" x2="{W - padR}" y2="{H - padB}" stroke="#DDE1E7"/>'
        f"</svg>"
    )


# --------------------------------------------------------------- cycles ----
@app.route("/cycles/create", methods=["POST"])
def create_cycle():
    f = request.form
    next_url = _next_url("config_page")

    def action():
        operations.create_cycle(current_user(), _expected_version(), f["name"], f.get("start_date", ""), f.get("end_date", ""))
    return _do(action, next_url)


@app.route("/cycles/activate", methods=["POST"])
def set_active_cycle():
    f = request.form
    next_url = _next_url("config_page")

    def action():
        operations.set_active_cycle(current_user(), _expected_version(), f["cycle_id"])
    return _do(action, next_url)


# ---------------------------------------------------------------- teams ----
@app.route("/teams/create", methods=["POST"])
def create_team():
    f = request.form
    next_url = _next_url("config_page", sub="teams")

    def action():
        operations.create_team(current_user(), _expected_version(), f["name"], f.get("responsible", ""))
    return _do(action, next_url)


@app.route("/teams/<team_id>/update", methods=["POST"])
def update_team(team_id):
    f = request.form
    next_url = _next_url("config_page", sub="teams")

    def action():
        operations.update_team(current_user(), _expected_version(), team_id, f["name"], f.get("responsible", ""))
    return _do(action, next_url)


@app.route("/teams/<team_id>/delete", methods=["POST"])
def delete_team(team_id):
    next_url = _next_url("config_page", sub="teams")

    def action():
        operations.delete_team(current_user(), _expected_version(), team_id)
    return _do(action, next_url)


@app.route("/teams/<team_id>/confirm-delete")
def confirm_delete_team(team_id):
    state = excel_store.read_all()
    team = next((t for t in state["Teams"] if t["id"] == team_id), None)
    if not team:
        return redirect(url_for("config_page", sub="teams"))
    affected = [k for k in state["KRs"] if team_id in (k["team_ids"] or "").split(",")]
    exclusive = [k for k in affected if [t for t in (k["team_ids"] or "").split(",") if t] == [team_id]]
    exclusive_ids = {k["id"] for k in exclusive}
    shared = [k for k in affected if k["id"] not in exclusive_ids]
    child_ids = {k["id"] for k in state["KRs"] if k["parent_kr_id"] in exclusive_ids}
    n_updates = len([u for u in state["Updates"] if u["kr_id"] in (exclusive_ids | child_ids)])
    next_url = request.args.get("next") or url_for("config_page", sub="teams")
    parts = []
    if exclusive or child_ids:
        parts.append(f"{len(exclusive_ids | child_ids)} KR(s) excluído(s) (exclusivos deste time, em todos os ciclos)")
    if n_updates:
        parts.append(f"{n_updates} atualização(ões)")
    if shared:
        parts.append(f"o time é removido de {len(shared)} KR(s) que também têm outros times")
    detail = ("; ".join(parts) + ".") if parts else "Este time não tem KRs vinculados."
    return render_template(
        "confirm_delete.html", active_tab="config", **base_ctx(),
        title=f'Excluir o time "{team["name"]}"?', detail=detail,
        action_url=url_for("delete_team", team_id=team_id),
        version=state["meta"]["version"], next_url=next_url, extra_fields={},
    )


# -------------------------------------------------------------- RT OKRs ----
@app.route("/rt-okrs/create", methods=["POST"])
def create_rt_okr():
    f = request.form
    next_url = _next_url("config_page", sub="rt")

    def action():
        operations.create_rt_okr(current_user(), _expected_version(), f["cycle_id"], f.get("objective", ""))
    return _do(action, next_url)


@app.route("/rt-okrs/<okr_id>/update", methods=["POST"])
def update_rt_okr(okr_id):
    f = request.form
    next_url = _next_url("config_page", sub="rt")

    def action():
        operations.update_rt_okr(current_user(), _expected_version(), okr_id, f.get("objective", ""))
    return _do(action, next_url)


@app.route("/rt-okrs/<okr_id>/delete", methods=["POST"])
def delete_rt_okr(okr_id):
    next_url = _next_url("config_page", sub="rt")

    def action():
        operations.delete_rt_okr(current_user(), _expected_version(), okr_id)
    return _do(action, next_url)


@app.route("/rt-okrs/<okr_id>/confirm-delete")
def confirm_delete_rt_okr(okr_id):
    v = load_view(request.args.get("cycle_id"))
    okr = next((o for o in v["rt_okrs"] if o["id"] == okr_id), None)
    if not okr:
        return redirect(url_for("config_page", sub="rt"))
    krs = v["krs_by_okr"].get(okr_id, [])
    kr_ids = [k["id"] for k in krs]
    n_updates = len([u for u in v["updates"] if u["kr_id"] in kr_ids])
    next_url = request.args.get("next") or url_for("config_page", sub="rt", cycle_id=v["viewing_cycle_id"])
    detail = f"Isso apaga {len(krs)} KR(s) e {n_updates} atualização(ões) vinculada(s)." if krs else "Nenhum KR cadastrado neste OKR."
    return render_template(
        "confirm_delete.html", active_tab="config", **base_ctx(),
        title=f'Excluir o OKR "{okr["objective"]}"?', detail=detail,
        action_url=url_for("delete_rt_okr", okr_id=okr_id),
        version=v["version"], next_url=next_url, extra_fields={},
    )


# ------------------------------------------------------------------- KRs ---
def _team_ids_field():
    selected = request.form.getlist("team_ids")
    if not selected or "" in selected:
        return ""  # "Todos os times" foi marcado (ou nada foi marcado) -> vale para todos
    return ",".join(selected)


@app.route("/krs/create", methods=["POST"])
def create_kr():
    f = request.form
    next_url = _next_url("config_page", sub="rt")

    def action():
        operations.create_kr(
            current_user(), _expected_version(), f["okr_id"], _team_ids_field(),
            f["title"], f.get("unit", ""), f.get("baseline", 0), f.get("target", 0),
            parent_kr_id=f.get("parent_kr_id") or None,
        )
    return _do(action, next_url)


@app.route("/krs/<kr_id>/update", methods=["POST"])
def update_kr(kr_id):
    f = request.form
    next_url = _next_url("config_page", sub="rt")

    def action():
        v = load_view(f.get("cycle_id"))
        operations.update_kr(
            current_user(), _expected_version(), kr_id, f["title"], f.get("unit", ""), f.get("baseline", 0), f.get("target", 0),
            _team_ids_field(), f.get("parent_kr_id") or None, v["teams_by_id"], v["okrs_by_id"],
        )
    return _do(action, next_url)


@app.route("/krs/<kr_id>/delete", methods=["POST"])
def delete_kr(kr_id):
    next_url = _next_url("config_page", sub="rt")

    def action():
        operations.delete_kr(current_user(), _expected_version(), kr_id)
    return _do(action, next_url)


@app.route("/krs/<kr_id>/confirm-delete")
def confirm_delete_kr(kr_id):
    v = load_view(request.args.get("cycle_id"))
    kr = next((k for k in v["all_krs"] if k["id"] == kr_id), None)
    if not kr:
        return redirect(url_for("config_page", sub="rt"))
    children = [k for k in v["all_krs"] if k.get("parent_kr_id") == kr_id]
    child_ids = {k["id"] for k in children}
    n_updates = len([u for u in v["updates"] if u["kr_id"] == kr_id or u["kr_id"] in child_ids])
    next_url = request.args.get("next") or url_for("config_page", sub="rt", cycle_id=v["viewing_cycle_id"])
    parts = []
    if children:
        parts.append(f"{len(children)} KR(s) de squad vinculado(s) a ele")
    if n_updates:
        parts.append(f"{n_updates} atualização(ões)")
    detail = ("Isso também apaga " + " e ".join(parts) + ".") if parts else "Não há dados vinculados a este KR."
    return render_template(
        "confirm_delete.html", active_tab="config", **base_ctx(),
        title=f'Excluir o KR "{kr["title"]}"?', detail=detail,
        action_url=url_for("delete_kr", kr_id=kr_id),
        version=v["version"], next_url=next_url, extra_fields={},
    )


# --------------------------------------------------------------- updates ---
@app.route("/updates/create", methods=["POST"])
def create_update():
    f = request.form
    next_url = _next_url("updates_page")

    def action():
        operations.create_update(current_user(), _expected_version(), f["kr_id"], f.get("title", ""), f.get("description", ""), f.get("value", 0), f.get("responsible", ""), f.get("date", ""))
    return _do(action, next_url, "Atualização registrada.")


@app.route("/updates/<update_id>/update", methods=["POST"])
def edit_update(update_id):
    f = request.form
    next_url = _next_url("history_page")

    def action():
        v = load_view(f.get("cycle_id"))
        operations.update_update(
            current_user(), _expected_version(), update_id, f["kr_id"], f.get("title", ""), f.get("description", ""),
            f.get("value", 0), f.get("responsible", ""), f.get("date", ""), lambda kr_id: kr_label(v, kr_id),
        )
    return _do(action, next_url, "Registro atualizado.")


@app.route("/updates/<update_id>/delete", methods=["POST"])
def delete_update(update_id):
    f = request.form
    next_url = _next_url("history_page")

    def action():
        v = load_view(f.get("cycle_id"))
        operations.delete_update(current_user(), _expected_version(), update_id, lambda kr_id: kr_label(v, kr_id))
    return _do(action, next_url, "Registro excluído.")


@app.route("/updates/<update_id>/confirm-delete")
def confirm_delete_update(update_id):
    v = load_view(request.args.get("cycle_id"))
    u = next((x for x in v["updates"] if x["id"] == update_id), None)
    if not u:
        return redirect(url_for("history_page"))
    next_url = request.args.get("next") or url_for("history_page", cycle_id=v["viewing_cycle_id"])
    label = u["title"] or kr_label(v, u["kr_id"])
    return render_template(
        "confirm_delete.html", active_tab="history", **base_ctx(),
        title=f'Excluir o registro "{label}"?',
        detail=f'Valor {u["value"]} lançado em {fmt_date(u["date"])} por {u["responsible"]}.',
        action_url=url_for("delete_update", update_id=update_id),
        version=v["version"], next_url=next_url, extra_fields={"cycle_id": v["viewing_cycle_id"]},
    )


# ------------------------------------------------------------------- main --
def _port_in_use(port):
    import socket
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        return s.connect_ex(("127.0.0.1", port)) == 0


def _open_browser():
    webbrowser.open(f"http://127.0.0.1:{PORT}/")


if __name__ == "__main__":
    if _port_in_use(PORT):
        _open_browser()
    else:
        threading.Timer(1.0, _open_browser).start()
        app.run(host="127.0.0.1", port=PORT, debug=False)
