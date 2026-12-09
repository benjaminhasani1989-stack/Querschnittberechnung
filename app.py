"""Flask-Webanwendung Kabelberechnung (Berechnungskern 1:1 aus Excel portiert)."""
from __future__ import annotations

import logging
import os
from dataclasses import fields
from typing import Any

from flask import Flask, jsonify, render_template, request, session

from querschnitt.services.calc_engine import CalcInput, evaluate, load_tables
from querschnitt.services.excel_compat import XlError
from querschnitt.services.kabelliste import uebernahme, zuruecksetzen

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s: %(message)s")
log = logging.getLogger("querschnitt")

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "kabelberechnung-secret-key-2026")

TABLES = load_tables()
INT_FIELDS = {
    "material", "system", "n_loaded", "leitungsart", "s_index", "verlegeart",
    "haeufung_anzahl", "haeufung_typ", "oberschwingung", "verteilung",
    "schutz", "motor", "leitertemp", "pe_wahl", "du_basis"
}


def _clean(s: Any) -> str:
    return " ".join(str(s).split())


def options() -> dict[str, list[tuple[int, str]]]:
    """Auswahllisten aus den Excel-Tabellen."""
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
    """Wandelt Formular/JSON in CalcInput (Dezimalkomma und Prozent-Eingabe erlaubt)."""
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


@app.get("/")
def index():
    inp = CalcInput()
    res = to_json(evaluate(inp, TABLES))
    return render_template("index.html", opts=options(), v=_format_v(inp, "Trafo->ZV"), r=res, kliste=get_kliste(), error=None)


@app.post("/")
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
def api_berechnung():
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        return jsonify(fehler="JSON-Objekt erwartet"), 400
    try:
        inp = parse_input(data)
    except ValueError as e:
        return jsonify(fehler=str(e)), 400
    return jsonify(eingabe=inp.__dict__, ergebnis=to_json(evaluate(inp, TABLES)))


@app.get("/healthz")
def healthz():
    return {"status": "ok"}


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False)
