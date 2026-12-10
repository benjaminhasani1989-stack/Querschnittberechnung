"""Flask-Webanwendung Kabelberechnung."""
from __future__ import annotations

import hmac
import io
import logging
import os
from dataclasses import fields
from datetime import datetime
from functools import wraps
from typing import Any

from flask import Flask, jsonify, redirect, render_template, request, send_file, session, url_for
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from querschnitt.services.calc_engine import CalcInput, evaluate, load_tables
from querschnitt.services.excel_compat import XlError
from querschnitt.services.kabelliste import MUSTER, uebernahme, zuruecksetzen

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s: %(message)s")
log = logging.getLogger("querschnitt")

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "kabelberechnung-secret-key-2026")

APP_USER = os.environ.get("APP_USER", "admin")
APP_PASS = os.environ.get("APP_PASS", "kabel2026")

TABLES = load_tables()
INT_FIELDS = {
    "material", "system", "n_loaded", "leitungsart", "s_index", "verlegeart",
    "haeufung_anzahl", "haeufung_typ", "oberschwingung", "verteilung",
    "schutz", "motor", "leitertemp", "pe_wahl", "du_basis"
}


def login_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if not session.get("logged_in"):
            if request.path.startswith("/api/"):
                return jsonify(fehler="Nicht angemeldet"), 401
            return redirect(url_for("login"))
        return view(*args, **kwargs)
    return wrapped


def _clean(s: Any) -> str:
    return " ".join(str(s).split())


def options() -> dict[str, list[tuple[int, str]]]:
    t = TABLES
    named = lambda codes, names: [(int(c), _clean(n)) for c, n in zip(codes, names)]  # noqa: E731
    return {
        "material": [(1, "CU – Kupfer"), (2, "AL – Aluminium")],
        "system": [(2, "Wechselstrom"), (3, "Drehstrom")],
        "n_loaded": named(t["leiteranzahl"]["codes"], t["leiteranzahl"]["names"]),
        "leitungsart": named(t["leitungsart"]["codes"], t["leitungsart"]["names"]),
        "s_index": [(i + 1, f"{s} mm²") for i, s in enumerate(t["querschnitte"])],
        "verlegeart": [(int(c), f"{L}: {_clean(n)}") for c, L, n in zip(t["verlegeart"]["codes"], t["verlegeart"]["letters"], t["verlegeart"]["names"])],
        "haeufung_typ": [(int(c), _clean(n)) for c, n in zip(t["haeufung"]["typen"], t["haeufung"]["namen"])],
        "oberschwingung": named(t["oberschwingung"]["codes"], t["oberschwingung"]["namen"]),
        "verteilung": named(t["verteilung"]["codes"], t["verteilung"]["namen"]),
        "schutz": named(t["ueberstromschutz"]["codes"], t["ueberstromschutz"]["namen"]),
        "motor": named(t["motor"]["codes"], t["motor"]["namen"]),
        "leitertemp": named(t["leitertemperatur"]["codes"], t["leitertemperatur"]["namen"]),
        "pe_wahl": [(1, "VOLL (gleicher Querschnitt)"), (2, "REDUZIERT")],
        "du_basis": [(1, "Nennstrom In"), (2, "Betriebsstrom IB")],
    }


def parse_input(data: dict[str, Any]) -> CalcInput:
    kw: dict[str, Any] = {}
    for f in fields(CalcInput):
        if f.name not in data or data[f.name] in ("", None):
            continue
        raw = str(data[f.name]).strip().replace("%", "").replace(",", ".")
        try:
            val = int(float(raw)) if f.name in INT_FIELDS else float(raw)
            if f.name == "du_max" and val >= 0.2:
                val = val / 100.0
            kw[f.name] = val
        except ValueError:
            raise ValueError(f"Ungültiger Wert für '{f.name}': {data[f.name]!r}") from None
    return CalcInput(**kw)


def to_json(v: Any) -> Any:
    if isinstance(v, XlError):
        return {"fehler": v.code}
    if isinstance(v, list):
        return [to_json(x) for x in v]
    if isinstance(v, dict):
        return {k: to_json(x) for k, x in v.items()}
    return v


def get_kliste() -> list[dict[str, Any]]:
    if "kabelliste" not in session:
        session["kabelliste"] = zuruecksetzen()
    return session["kabelliste"]


def _format_v(inp: CalcInput, kabel_bez: str) -> dict[str, Any]:
    v = dict(inp.__dict__)
    v["kabel_bez"] = kabel_bez
    v["du_max"] = f"{inp.du_max * 100:.2f}".replace(".", ",")
    return v


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        user = request.form.get("username", "").strip()
        pw = request.form.get("password", "")
        if hmac.compare_digest(user, APP_USER) and hmac.compare_digest(pw, APP_PASS):
            session["logged_in"] = True
            session["username"] = user
            return redirect(url_for("index"))
        return render_template("login.html", error="Benutzername oder Passwort ist falsch."), 401
    return render_template("login.html", error=None)


@app.get("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.get("/")
@login_required
def index():
    inp = CalcInput()
    res = to_json(evaluate(inp, TABLES))
    return render_template("index.html", opts=options(), v=_format_v(inp, "Trafo->ZV"), r=res, kliste=get_kliste(), error=None)


@app.post("/")
@login_required
def rechnen():
    action = request.form.get("action", "calc")
    kabel_bez = request.form.get("kabel_bez", "Trafo->ZV").strip() or "Trafo->ZV"

    if action == "reset":
        session["kabelliste"] = zuruecksetzen()
        session.modified = True

    try:
        inp = parse_input(request.form)
        if action == "add":
            aktuelle_liste = get_kliste()
            neue_liste = uebernahme(aktuelle_liste, kabel_bez, inp)
            session["kabelliste"] = to_json(neue_liste)
            session.modified = True

        res = to_json(evaluate(inp, TABLES))
        return render_template("index.html", opts=options(), v=_format_v(inp, kabel_bez), r=res, kliste=get_kliste(), error=None)
    except ValueError as e:
        return render_template("index.html", opts=options(), v=_format_v(CalcInput(), kabel_bez), r=None, kliste=get_kliste(), error=str(e)), 400


@app.post("/api/berechnung")
@login_required
def api_berechnung():
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        return jsonify(fehler="JSON-Objekt erwartet"), 400
    try:
        inp = parse_input(data)
    except ValueError as e:
        return jsonify(fehler=str(e)), 400
    return jsonify(eingabe=inp.__dict__, ergebnis=to_json(evaluate(inp, TABLES)))


@app.get("/export/excel")
@login_required

@app.get("/export/excel")
@login_required
def export_excel():
    wb = Workbook()
    ws = wb.active
    ws.title = "Kabelliste"

    # (Schlüssel_aus_kabelliste, Exakter_Original_Spaltentitel, Spaltenbreite, Ist_Gelb)
    cols = [
        ("kabelsortierung", "Kabelsortierung", 16, False),
        ("kennzeichnung", "Kabelkennzeichnung:", 18, False),
        ("leitertemp", "Leiterisolation, zul.", 9, False),
        ("material", "CU- oder AL Leiter:", 9, False),
        ("n_par", "n x Anzahl Strecken\n(Parallelleiter):", 9, True),
        ("querschnitt", "Querschnitt Aussenleiter\n(einfache Strecke 1 x S):", 10, True),
        ("schutzleiter", "Querschnitt Schutzleiter:", 10, True),
        ("laenge", "einfache Leitungslänge:", 9, True),
        ("nennstrom_art", "Nennstrom und Art der\nÜber-\nstromschutzeinrichtung :", 14, True),
        ("verlegeart", "Referenzverlegeart\nLeitungsanlage:", 12, False),
        ("t_umgebung", "ört. Umgebungs-\ntemperatur:", 9, False),
        ("faktoren_summe", "Summe aller\nReduktionsfaktoren:", 9, False),
        ("iz", "Strombelastbarkeit Leiter\nGESAMT,\nINKL. Reduktionsfaktoren:", 10, True),
        ("ib", "Betriebsstrom:", 9, True),
        ("auslastung", "Kabelauslastung INKL.\nReduktion:", 9, False),
        ("du_max", "max zul. ΔU (Vorgabe):", 9, False),
        ("du_ist_kombi", "IST ΔU_R Betrieb°C:", 16, False),
        ("reserve_laenge", "verfügbare Reserve\nLeitungslänge bis ΔUmax:", 10, False),
        ("ausloeseregel", "Auslöseregel Überlast:", 9, False),
        ("abschaltzeit", "Vorgabe Abschaltzeit [sec]\nOD. Schaltregel:", 10, False),
        ("abschaltstrom", "notwendiger\nAbschaltstrom\n(Auslösefaktor):", 10, False),
        ("ik1", "einpoliger\nKurzschlussstrom:", 10, False),
        ("z_vor", "Netzvorimpedanz\n(bis Berechnung sbeginn):", 10, False),
        ("z_schleife", "gesamt Impedanz\nFehlerschleife:", 10, False),
        ("schaltregel", "Schaltstromregel:", 9, False),
        ("u_n", "Nennspannung :", 9, False),
        ("s_n", "Scheinleistung :", 10, True),
        ("p_zu", "zugeführte Leistung:", 10, False),
        ("pruefanmerkung", "PRÜFANMERKUNG", 18, False),
    ]

    pct_keys = {"auslastung", "du_max", "du_ist"}

    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill_title = PatternFill("solid", fgColor="1F4E78")
    fill_header = PatternFill("solid", fgColor="FFFFFF")
    fill_yellow = PatternFill("solid", fgColor="FFFF99")

    # Titelzeile (Zeile 1)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cols))
    title_cell = ws.cell(row=1, column=1, value="KABELLISTE HAUPTLEITUNGSSYSTEM")
    title_cell.font = Font(bold=True, size=13, color="FFFFFF")
    title_cell.fill = fill_title
    title_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24

    # Spaltenköpfe (Zeile 2 – senkrecht gedreht wie im Original)
    ws.row_dimensions[2].height = 135
    for col_idx, (_, title, width, is_yellow) in enumerate(cols, start=1):
        cell = ws.cell(row=2, column=col_idx, value=title)
        cell.font = Font(bold=True, size=9)
        cell.fill = fill_yellow if is_yellow else fill_header
        cell.alignment = Alignment(horizontal="center", vertical="bottom", text_rotation=90, wrap_text=True)
        cell.border = border
        col_letter = cell.column_letter
        ws.column_dimensions[col_letter].width = width

    # Datenzeilen ab Zeile 3
    for row_idx, row in enumerate(get_kliste(), start=3):
        if row.get("kennzeichnung") == MUSTER:
            cell = ws.cell(row=row_idx, column=2, value=MUSTER)
            cell.font = Font(italic=True, color="666666")
            continue

        # Kombinierte Felder wie im Original aufbereiten
        in_val = row.get("nennstrom")
        schutz_val = row.get("schutzorgan") or ""
        in_str = f"{in_val:.0f} A" if isinstance(in_val, (int, float)) else str(in_val or "")
        nennstrom_art = f"{in_str} {schutz_val}".strip()

        du_v = row.get("du_volt")
        du_p = row.get("du_ist")
        du_v_str = f"{du_v:.2f} V".replace(".", ",") if isinstance(du_v, (int, float)) else str(du_v or "")
        du_p_str = f"{du_p * 100:.2f} %".replace(".", ",") if isinstance(du_p, (int, float)) else str(du_p or "")
        du_ist_kombi = f"{du_v_str} ({du_p_str})".strip() if (du_v_str or du_p_str) else ""

        # Prüfanmerkung automatisch setzen
        status_list = [row.get("du_status"), row.get("ausloeseregel"), row.get("schaltregel")]
        pruef_txt = "OK" if all(s == "OK" for s in status_list if s) else "PRÜFEN!"

        for col_idx, (key, _, _, is_yellow) in enumerate(cols, start=1):
            if key == "kabelsortierung":
                val = row_idx - 2
            elif key == "leitertemp":
                val = row.get("leitertemp") or row.get("isolierung") or "70°C"
            elif key == "nennstrom_art":
                val = nennstrom_art
            elif key == "du_ist_kombi":
                val = du_ist_kombi
            elif key == "pruefanmerkung":
                val = pruef_txt
            else:
                val = row.get(key)

            if isinstance(val, dict) and "fehler" in val:
                val = val["fehler"]

            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center")

            if is_yellow:
                cell.fill = fill_yellow
                cell.font = Font(bold=True)

            if isinstance(val, (int, float)) and key != "kabelsortierung":
                if key in pct_keys:
                    cell.number_format = "0.00%"
                else:
                    cell.number_format = "0.00"

            if val == "OK":
                cell.font = Font(bold=True, color="198754")
            elif val in ("NOT OK", "PRÜFEN!"):
                cell.font = Font(bold=True, color="DC3545")

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"Kabelliste_{datetime.now().strftime('%Y-%m-%d_%H%M')}.xlsx"
    return send_file(
        buf,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )



@app.get("/healthz")
def healthz():
    return {"status": "ok"}


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False)
