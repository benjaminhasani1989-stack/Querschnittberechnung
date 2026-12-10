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
def export_excel():
    wb = Workbook()
    ws = wb.active
    ws.title = "Kabelliste"

    # (start_col, span, titel, ist_gelb, gesamtbreite)
    header_groups = [
        (1, 1, "Kabelsortierung", False, 16),
        (2, 1, "Kabelkennzeichnung:", False, 18),
        (3, 1, "Leiterisolation, zul.", False, 7),
        (4, 1, "CU- oder AL Leiter:", False, 7),
        (5, 2, "n x Anzahl Strecken\n(Parallelleiter):", True, 9),
        (7, 1, "Querschnitt Aussenleiter\n(einfache Strecke 1 x S):", True, 8),
        (8, 1, "Querschnitt Schutzleiter:", True, 8),
        (9, 1, "einfache Leitungslänge:", True, 8),
        (10, 3, "Nennstrom und Art der\nÜber-\nstromschutzeinrichtung :", True, 14),
        (13, 1, "Referenzverlegeart\nLeitungsanlage:", False, 9),
        (14, 2, "ört. Umgebungs-\ntemperatur:", False, 9),
        (16, 1, "Summe aller\nReduktionsfaktoren:", False, 8),
        (17, 1, "Strombelastbarkeit Leiter\nGESAMT,\nINKL. Reduktionsfaktoren:", True, 8),
        (18, 1, "Betriebsstrom:", True, 8),
        (19, 1, "Kabelauslastung INKL.\nReduktion:", False, 8),
        (20, 1, "max zul. ΔU (Vorgabe):", False, 8),
        (21, 2, "IST ΔU_R Betrieb°C:", False, 16),
        (23, 1, "verfügbare Reserve\nLeitungslänge bis ΔUmax:", False, 9),
        (24, 1, "Auslöseregel Überlast:", False, 8),
        (25, 2, "Vorgabe Abschaltzeit [sec]\nOD. Schaltregel:", False, 10),
        (27, 2, "notwendiger\nAbschaltstrom\n(Auslösefaktor):", False, 10),
        (29, 1, "einpoliger\nKurzschlussstrom:", False, 9),
        (30, 2, "Netzvorimpedanz\n(bis Berechnung sbeginn):", False, 10),
        (32, 1, "gesamt Impedanz\nFehlerschleife:", False, 9),
        (33, 1, "Schaltstromregel:", False, 8),
        (34, 1, "Nennspannung :", False, 8),
        (35, 2, "Scheinleistung :", True, 11),
        (37, 2, "zugeführte Leistung:", False, 11),
        (39, 1, "PRÜFANMERKUNG", False, 18),
    ]

    total_cols = 39
    solid = Side(border_style="thin", color="000000")
    medium = Side(border_style="medium", color="000000")
    dotted = Side(border_style="dotted", color="808080")

    fill_title = PatternFill("solid", fgColor="1F4E78")
    fill_white = PatternFill("solid", fgColor="FFFFFF")
    fill_yellow = PatternFill("solid", fgColor="FFFF99")

    # Titelzeile (Zeile 1)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    t_cell = ws.cell(row=1, column=1, value="KABELLISTE HAUPTLEITUNGSSYSTEM")
    t_cell.font = Font(bold=True, size=13, color="FFFFFF")
    t_cell.fill = fill_title
    t_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24

    # Spaltenköpfe (Zeile 2 – exakt wie Vorlage mit verbundenen Zellen & gepunkteten Innenlinien)
    ws.row_dimensions[2].height = 140
    yellow_cols = set()

    for start_c, span, title, is_yellow, width in header_groups:
        end_c = start_c + span - 1
        if span > 1:
            ws.merge_cells(start_row=2, start_column=start_c, end_row=2, end_column=end_c)

        sub_w = round(width / span, 1)
        for c in range(start_c, end_c + 1):
            if is_yellow:
                yellow_cols.add(c)
            cell = ws.cell(row=2, column=c)
            if c == start_c:
                cell.value = title
            cell.font = Font(bold=True, size=9)
            cell.fill = fill_yellow if is_yellow else fill_white
            cell.alignment = Alignment(horizontal="center", vertical="bottom", text_rotation=90, wrap_text=True)

            left_b = medium if c in (1, 2) else (solid if c == start_c else dotted)
            right_b = medium if c in (1, total_cols) else (solid if c == end_c else dotted)
            cell.border = Border(left=left_b, right=right_b, top=medium, bottom=medium)
            ws.column_dimensions[cell.column_letter].width = sub_w

    # Datenzeilen ab Zeile 3
    for row_idx, row in enumerate(get_kliste(), start=3):
        if row.get("kennzeichnung") == MUSTER:
            c = ws.cell(row=row_idx, column=2, value=MUSTER)
            c.font = Font(italic=True, color="666666")
            continue

        status_list = [row.get("du_status"), row.get("ausloeseregel"), row.get("schaltregel")]
        pruef_txt = "OK" if all(s == "OK" for s in status_list if s) else "PRÜFEN!"

        # Werte den jeweiligen Spalten zuordnen (verbundene Datenzellen wo im Header Doppelspalten sind)
        row_items = [
            (1, 1, row_idx - 2, None),
            (2, 1, row.get("kennzeichnung"), None),
            (3, 1, row.get("leitertemp") or row.get("isolierung") or "70°C", None),
            (4, 1, row.get("material"), None),
            (5, 2, row.get("n_par"), "0"),
            (7, 1, row.get("querschnitt"), "0.00"),
            (8, 1, row.get("schutzleiter"), None),
            (9, 1, row.get("laenge"), "0.00"),
            (10, 1, row.get("nennstrom"), '0" A"'),
            (11, 2, row.get("schutzorgan"), None),
            (13, 1, row.get("verlegeart"), None),
            (14, 2, row.get("t_umgebung"), '0" °C"'),
            (16, 1, row.get("faktoren_summe"), "0.00"),
            (17, 1, row.get("iz"), "0.00"),
            (18, 1, row.get("ib"), "0.00"),
            (19, 1, row.get("auslastung"), "0.00%"),
            (20, 1, row.get("du_max"), "0.00%"),
            (21, 1, row.get("du_volt"), '0.00" V"'),
            (22, 1, row.get("du_ist"), "0.00%"),
            (23, 1, row.get("reserve_laenge"), "0.00"),
            (24, 1, row.get("ausloeseregel"), None),
            (25, 2, row.get("abschaltzeit"), None),
            (27, 2, row.get("abschaltstrom"), "0.00"),
            (29, 1, row.get("ik1"), "0.00"),
            (30, 2, row.get("z_vor"), "0.00"),
            (32, 1, row.get("z_schleife"), "0.00"),
            (33, 1, row.get("schaltregel"), None),
            (34, 1, row.get("u_n"), "0"),
            (35, 2, row.get("s_n"), "0.00"),
            (37, 2, row.get("p_zu"), "0.00"),
            (39, 1, pruef_txt, None),
        ]

        for start_c, span, val, num_fmt in row_items:
            end_c = start_c + span - 1
            if span > 1:
                ws.merge_cells(start_row=row_idx, start_column=start_c, end_row=row_idx, end_column=end_c)

            if isinstance(val, dict) and "fehler" in val:
                val = val["fehler"]

            for c in range(start_c, end_c + 1):
                cell = ws.cell(row=row_idx, column=c)
                if c == start_c:
                    cell.value = val
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = Border(
                    left=solid if c == start_c else dotted,
                    right=solid if c == end_c else dotted,
                    top=solid,
                    bottom=solid,
                )
                if c in yellow_cols:
                    cell.fill = fill_yellow
                    cell.font = Font(bold=True)
                if isinstance(val, (int, float)) and num_fmt:
                    cell.number_format = num_fmt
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
