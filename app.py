"""Flask-Webanwendung Kabelberechnung."""
from __future__ import annotations

import hmac
import io
import logging
import math
import os
from dataclasses import fields, replace
from datetime import datetime
from functools import wraps
from typing import Any

from flask import Flask, jsonify, redirect, render_template, request, send_file, session, url_for
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from querschnitt.services.calc_engine import CalcInput, evaluate, load_tables
from querschnitt.services.excel_compat import XlError
from querschnitt.services.kabelliste import COLUMNS, MUSTER, uebernahme, zuruecksetzen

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
    choices = options()
    for f in fields(CalcInput):
        key = f.name
        if key not in data:
            continue
        raw = str(data[key]).strip().replace(",", ".")
        percent = key == "du_max" and raw.endswith("%")
        if percent:
            raw = raw[:-1].strip()
        try:
            val = float(raw)
            if not math.isfinite(val):
                raise ValueError
        except ValueError:
            raise ValueError(f"Bitte eine gültige Zahl für {key} eingeben.") from None
        if key in INT_FIELDS or key == "n_par":
            if not val.is_integer():
                raise ValueError(f"{key} muss eine ganze Zahl sein.")
            val = int(val)
        if key in choices and val not in dict(choices[key]):
            raise ValueError(f"Ungültige Auswahl für {key}.")
        if key == "haeufung_anzahl" and not 1 <= val <= 20:
            raise ValueError("Anzahl der Stromkreise muss zwischen 1 und 20 liegen.")
        if key == "du_max":
            # Explicit percentages in the UI, legacy fractional values in the API.
            if percent or data.get("du_unit") == "percent" or val >= 0.2:
                val /= 100
            if not 0 < val <= 1:
                raise ValueError("Spannungsfall muss über 0 und höchstens 100 % sein.")
        if key in {"eta", "cos_phi"} and not 0 < val <= 1:
            raise ValueError(f"{key} muss über 0 und höchstens 1 sein.")
        if key in {"u_n", "i_n", "n_par"} and val <= 0:
            raise ValueError(f"{key} muss größer als 0 sein.")
        if key in {"length", "z_v", "p_n"} and val < 0:
            raise ValueError(f"{key} darf nicht negativ sein.")
        kw[key] = val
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
    v["du_max"] = f"{inp.du_max * 100:.15g}".replace(".", ",")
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
        v = _format_v(CalcInput(), kabel_bez)
        for key in v.keys() & request.form.keys():
            value = request.form[key]
            v[key] = int(value) if key in INT_FIELDS and value.isdecimal() and len(value) < 6 else value
        return render_template("index.html", opts=options(), v=v, r=None, kliste=get_kliste(), error=str(e)), 400


def checks(res):
    sr = res.get("schaltregel") or {}
    ar = res.get("ausloeseregel") or {}
    return {
        "Spannungsfall": res.get("du_status") == "OK",
        "Nennstrom": res.get("nennstromregel") == "OK",
        "Überlast": ar.get("H25") == "OK",
        "Abschaltung": sr.get("H3") == "OK" and (
            not sr.get("J2") or sr.get("J3") in (None, "", "OK")
        ),
    }


def alle_ok(res):
    return all(checks(res).values())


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
    result = to_json(evaluate(inp, TABLES))
    return jsonify(eingabe=inp.__dict__, ergebnis=result, pruefungen=checks(result))


@app.post("/api/vorschlag")
@login_required
def api_vorschlag():
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        return jsonify(fehler="JSON-Objekt erwartet"), 400
    try:
        base_inp = parse_input(data)
    except ValueError as e:
        return jsonify(fehler=str(e)), 400

    cur_res = to_json(evaluate(base_inp, TABLES))
    cur_sr = cur_res.get("schaltregel") if isinstance(cur_res.get("schaltregel"), dict) else {}
    cur_ar = cur_res.get("ausloeseregel") if isinstance(cur_res.get("ausloeseregel"), dict) else {}

    if alle_ok(cur_res):
        return jsonify(status="alle_ok", felder=[])

    diagnose = []
    felder = set()
    ib = cur_res.get("i_b")
    iz = cur_res.get("i_z")

    if cur_res.get("nennstromregel") != "OK":
        if isinstance(ib, (int, float)) and base_inp.i_n < ib:
            felder.add("f_i_n")
            diagnose.append({
                "regel": "Nennstromregel (IB ≤ IN ≤ Iz)",
                "wo": f"Links bei „Nennstrom Überstromschutzeinrichtung IN“ ({base_inp.i_n:g} A < IB {ib:.2f} A)",
                "loesung": "Nennstrom IN mindestens auf den Betriebsstrom IB erhöhen."
            })
        else:
            felder.update(["f_s_index", "f_n_par", "f_verlegeart"])
            iz_txt = f"{iz:.2f} A" if isinstance(iz, (int, float)) else "-"
            diagnose.append({
                "regel": "Nennstromregel (IN ≤ Iz)",
                "wo": f"Links bei „Querschnitt“, „Parallelleiter n“, „Verlegeart“ oder „Häufung“ (IN {base_inp.i_n:g} A > Iz {iz_txt})",
                "loesung": "Größeren Querschnitt wählen, Parallelleiter n erhöhen oder bessere Verlegeart/weniger Häufung vorsehen."
            })

    if cur_ar.get("H25") != "OK":
        felder.update(["f_s_index", "f_schutz"])
        diagnose.append({
            "regel": "Auslöseregel Überlast (I2 ≤ 1,45 × Iz)",
            "wo": "Links bei „Querschnitt“, „Überstromschutzeinrichtung (Schutzorgan)“ oder „Reduktionsfaktoren“",
            "loesung": "Querschnitt erhöhen oder Schutzorgan mit kleinerem Prüfstromfaktor wählen."
        })

    if cur_res.get("du_status") != "OK":
        felder.update(["f_s_index", "f_length", "f_n_par"])
        du_ist = cur_res.get("du")
        du_pct = f"{du_ist * 100:.2f} %" if isinstance(du_ist, (int, float)) else "-"
        diagnose.append({
            "regel": f"Spannungsfall ΔU (IST {du_pct} > Vorgabe {base_inp.du_max * 100:.2f} %)",
            "wo": "Links bei „Querschnitt“, „einfache Leitungslänge L“, „Parallelleiter n“ oder „Vorgabe ΔUmax“",
            "loesung": "Größeren Querschnitt wählen, Parallelleiter n erhöhen oder zulässige ΔU-Staffelung prüfen."
        })

    if cur_sr.get("H3") != "OK" or (cur_sr.get("J2") and cur_sr.get("J3") not in (None, "", "OK")):
        felder.update(["f_schutz", "f_s_index", "f_length", "f_z_v"])
        diagnose.append({
                      "regel": "Schaltstromregel / Abschaltbedingung (Ik1p ≥ Isd)",
        "wo": "Links bei „Überstromschutzeinrichtung (Auslösefaktor)“, „Querschnitt“, „Leitungslänge L“ oder „Netzvorimpedanz Zv“",
        "loesung": "Schutzorgan mit niedrigerem Auslösestrom (z. B. B- statt C-Charakteristik oder kleineres Isd) wählen, Querschnitt vergrößern oder Zv/Länge prüfen."
    })

    norm_in = [6, 10, 13, 16, 20, 25, 32, 35, 40, 50, 63, 80, 100, 125, 160, 200, 250, 315, 400, 500, 630, 800, 1000, 1250, 1600]
    in_kandidaten = [base_inp.i_n]
    if isinstance(ib, (int, float)) and base_inp.i_n < ib:
        passende_in = [x for x in norm_in if x >= ib]
        if passende_in:
            in_kandidaten = [passende_in[0]]

    querschnitte = TABLES["querschnitte"]
    schutz_codes = TABLES["ueberstromschutz"]["codes"]
    schutz_kandidaten = [base_inp.schutz] + [int(c) for c in schutz_codes if int(c) != base_inp.schutz]

    for test_schutz in schutz_kandidaten:
        for test_in in in_kandidaten:
            for test_n in (1, 2, 3, 4):
                if test_n < base_inp.n_par:
                    continue
                for idx, q_mm2 in enumerate(querschnitte, start=1):
                    test_inp = replace(
                        base_inp,
                        schutz=test_schutz,
                        i_n=test_in,
                        n_par=test_n,
                        s_index=idx,
                    )
                    res = to_json(evaluate(test_inp, TABLES))
                    if alle_ok(res):
                        aenderungen = []
                        if test_schutz != base_inp.schutz:
                            s_name = next((n for c, n in zip(schutz_codes, TABLES["ueberstromschutz"]["namen"]) if int(c) == test_schutz), str(test_schutz))
                            aenderungen.append(f"Schutzorgan = {' '.join(str(s_name).split())}")
                        if test_in != base_inp.i_n:
                            aenderungen.append(f"IN = {test_in:g} A")
                        if test_n != base_inp.n_par:
                            aenderungen.append(f"n = {test_n} Parallelleiter")
                        if idx != base_inp.s_index:
                            aenderungen.append(f"Querschnitt = {q_mm2} mm²")

                        return jsonify(
                            status="loesung_gefunden",
                            diagnose=diagnose,
                            felder=list(felder),
                            aenderungen=aenderungen,
                            werte={
                                "schutz": test_schutz,
                                "i_n": test_in,
                                "n_par": test_n,
                                "s_index": idx,
                            },
                        )

    return jsonify(
        status="keine_auto_loesung",
        diagnose=diagnose,
        felder=list(felder),
        hinweis="Durch Querschnitt, Parallelleiter oder Schutzorgan allein lässt sich das NOT OK nicht beheben – bitte die Netzvorimpedanz Zv oder Leitungslänge L prüfen."
    )


@app.get("/export/excel")
@login_required
def export_excel():
    wb = Workbook()
    ws = wb.active
    ws.title = "Kabelliste"

    # Kabelliste A2:AF3, Querschnittsberechnung_NN.xlsm
    headers = [
        "Kabelsortierung",  # A
        "Kabelkennzeichnung:",  # B
        "Leiterisolation, zul. Grenztemperatur Normalbedingungen",  # C
        "CU- oder AL Leiter:",  # D
        "n x Anzahl Strecken\n(Parallelleiter):",  # E
        "Querschnitt Aussenleiter (einfache Strecke 1 x S):",  # F
        "Querschnitt Schutzleiter:",  # G
        "einfache Leitungslänge:",  # H
        "Nennstrom und Art der Über-\nstromschutzeinrichtung:",  # I
        None,  # J
        "Referenzverlegeart \nLeitungsanlage:",  # K
        "ört. Umgebungs-\ntemperatur:",  # L
        "Summe aller Reduktionsfaktoren",  # M
        "Strombelastbarkeit Leiter \nGESAMT, INKL. Reduktionsfaktoren:",  # N
        "Betriebsstrom:",  # O
        "Kabelauslastung INKL. \nReduktion:",  # P
        "max zul. DU (Vorgabe):",  # Q
        "IST DUR Betrieb°C:",  # R
        None,  # S
        None,  # T
        "verfügbare Reserve Leitungs- \nlänge bis Erreichung DUmax:",  # U
        "Auslöseregel Überlast:",  # V
        "Vorgabe Abschaltzeit [sec] \nOD. Schaltregel:",  # W
        "notwendiger Abschaltstrom Kurzschlußschutz:",  # X
        "einpoliger Kurzschlußstrom:",  # Y
        "Netzvorimpedanz \n(bis Berechnungsbeginn):",  # Z
        "gesamt Impedanz Fehlersch-\nleife (inkl. Netzvorimpedanz):",  # AA
        "Schaltstromsregel:",  # AB
        "Nennspannung:",  # AC
        "Scheinleistung:",  # AD
        "zugeführte Leistung:",  # AE
        "PRÜFANMERKUNG",  # AF
    ]
    widths = [6, 25, 32, 6, 7, 9, 12, 11, 11, 23, 8, 8, 10, 12, 13, 9,
              10, 11, 10, 9, 13, 9, 17, 12, 12, 12, 12, 9, 10, 14, 14, 25]
    formats = {
        "A": "0", "E": "0", "H": '0.0" m"', "I": '#,##0" A"', "L": '0" °C"',
        "M": "0.0000", "N": '#,##0" A"', "O": '#,##0.00" A"', "P": "0%",
        "Q": "0.00%", "R": '0.00" V"', "S": "0.00%", "U": '0.0" m"',
        "X": '#,##0" A"', "Y": '#,##0" A"', "Z": "0.0000", "AA": "0.0000",
        "AC": '0" V"', "AD": '#,##0.00" kVA"', "AE": '#,##0.00" kW"', "AF": "@",
    }
    accent = set("E F G H I J N O AD".split())
    line = Side(style="thin", color="555555")
    border = Border(left=line, right=line, top=line, bottom=line)
    ws.merge_cells("A1:C1")
    ws.merge_cells("D1:V1")
    ws["A1"] = "KABELLISTE HAUPTLEITUNGSSYSTEM, PROJEKT:"
    ws["A1"].font = Font(name="Calibri", bold=True, size=12)
    ws.row_dimensions[1].height = 21
    ws.row_dimensions[2].height = 15
    ws.row_dimensions[3].height = 185
    for i, label in enumerate(headers, 1):
        col = get_column_letter(i)
        ws.column_dimensions[col].width = widths[i - 1]
        if label is None:
            continue
        cell = ws.cell(2, i, label)
        cell.border = border
        cell.font = Font(name="Calibri", size=11, bold=col in "A E F H N P Q R U V AA AB".split())
        cell.alignment = Alignment(horizontal="center", vertical="center", textRotation=90, wrap_text=True)
        if col in accent:
            cell.fill = PatternFill("solid", fgColor="FFFF99")
        ws.merge_cells(start_row=2, end_row=3, start_column=i, end_column={"I": 10, "R": 20}.get(col, i))

    for idx, row in enumerate(get_kliste(), 4):
        ws.row_dimensions[idx].height = 60
        for col, key in COLUMNS.items():
            value = row.get(key)
            if isinstance(value, dict):
                value = value.get("fehler", "–")
            cell = ws[f"{col}{idx}"]
            cell.value = value
            if isinstance(value, str):
                cell.data_type = "s"
            cell.number_format = formats.get(col, "General")
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            status = col in ("T", "V", "AB") and value
            color = ("008040" if value == "OK" else "B00020") if status else "000000"
            cell.font = Font(name="Calibri", size=9, bold=col in "E F H N Q S T V AA AB".split(), color=color)
            if col in accent:
                cell.fill = PatternFill("solid", fgColor="FFFF99")
    ws.freeze_panes = "C4"
    ws.print_title_rows = "1:3"
    ws.print_area = f"A1:AF{ws.max_row}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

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


@app.get("/pruefung")
@login_required
def pruefbericht():
    from pruefung import report
    return render_template("pruefung.html", **report(), live=True)


@app.get("/healthz")
def healthz():
    return {"status": "ok"}


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False)
