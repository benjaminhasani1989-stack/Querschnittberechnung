"""Flask-Webanwendung Kabelberechnung (Berechnungskern 1:1 aus Excel portiert)."""
from __future__ import annotations

import hmac
import io
import logging
import os
from dataclasses import fields
from datetime import datetime
from functools import wraps
from typing import Any

from flask import Flask, jsonify, redirect, render_template_string, request, send_file, session, url_for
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

LOGIN_HTML = """<!doctype html>
<html lang="de">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Anmeldung – Kabelberechnung</title>
  <style>
    * { box-sizing: border-box; }
    body {
      background-color: #f4f6f9;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif;
      display: flex;
      justify-content: center;
      align-items: center;
      min-height: 100vh;
      margin: 0;
      padding: 16px;
    }
    .login-card {
      background: #fff;
      border: 2px solid #8c8c8c;
      border-radius: 4px;
      width: 100%;
      max-width: 380px;
      overflow: hidden;
      box-shadow: 0 4px 12px rgba(0,0,0,0.08);
    }
    .login-header {
      background-color: #1f4e78;
      color: #fff;
      padding: 14px 18px;
      font-size: 16px;
      font-weight: 700;
      text-align: center;
    }
    .login-body { padding: 20px; }
    .field { margin-bottom: 14px; }
    label {
      display: block;
      font-size: 12.5px;
      font-weight: 700;
      color: #7030a0;
      margin-bottom: 4px;
    }
    input[type="text"], input[type="password"] {
      width: 100%;
      padding: 8px 10px;
      font-size: 14px;
      border: 1px solid #adb5bd;
      border-radius: 3px;
    }
    .btn-login {
      width: 100%;
      padding: 9px;
      background-color: #0d6efd;
      color: #fff;
      border: 1px solid #0a58ca;
      border-radius: 3px;
      font-size: 14px;
      font-weight: 700;
      cursor: pointer;
    }
    .btn-login:hover { background-color: #0b5ed7; }
    .error-msg {
      background: #f8d7da;
      color: #842029;
      border: 1px solid #f5c2c7;
      padding: 8px 10px;
      border-radius: 3px;
      font-size: 12.5px;
      font-weight: 600;
      margin-bottom: 14px;
      text-align: center;
    }
  </style>
</head>
<body>
  <div class="login-card">
    <div class="login-header">Kabelberechnung – Anmeldung</div>
    <div class="login-body">
      {% if error %}<div class="error-msg">{{ error }}</div>{% endif %}
      <form method="post" action="/login">
        <div class="field">
          <label for="username">Benutzername</label>
          <input id="username" name="username" type="text" required autofocus>
        </div>
        <div class="field">
          <label for="password">Passwort</label>
          <input id="password" name="password" type="password" required>
        </div>
        <button type="submit" class="btn-login">Anmelden</button>
      </form>
    </div>
  </div>
</body>
</html>"""

INDEX_HTML = """<!doctype html>
<html lang="de">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Kabelberechnung</title>
  <style>
    * { box-sizing: border-box; }
    body {
      background-color: #f4f6f9;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif;
      font-size: 13px;
      margin: 0;
      padding: 16px;
      color: #212529;
    }
    .page-wrapper { max-width: 1550px; margin: 0 auto; }
    h1 { font-size: 20px; font-weight: 700; margin: 0; }
    h2 { font-size: 15px; font-weight: 700; margin: 0; color: #1f4e78; }

    .top-bar {
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-bottom: 12px;
    }
    .btn-logout {
      padding: 5px 12px;
      background: #e9edf4;
      border: 1px solid #8c8c8c;
      border-radius: 3px;
      color: #212529;
      text-decoration: none;
      font-weight: 700;
      font-size: 12px;
    }
    .btn-logout:hover { background: #d9e1f2; }

    .main-grid {
      display: grid;
      grid-template-columns: 1.35fr 1fr;
      gap: 16px;
      align-items: start;
    }
    @media (max-width: 1050px) {
      .main-grid { grid-template-columns: 1fr; }
    }

    table.excel-table {
      width: 100%;
      border-collapse: collapse;
      background: #fff;
      border: 2px solid #8c8c8c;
    }
    table.excel-table td, table.excel-table th {
      border: 1px solid #bfbfbf;
      padding: 5px 8px;
      vertical-align: middle;
    }

    .lbl-purple { color: #7030a0; font-weight: 700; text-align: right; background-color: #fcfaff; width: 28%; }
    .lbl-blue { color: #1f4e78; font-weight: 600; text-align: right; background-color: #f8fafc; }
    .unit-cell { text-align: center; color: #555; font-size: 12px; width: 11%; }
    .val-yellow { background-color: #fff2cc !important; font-weight: 700; }
    .val-blue { color: #002060; font-weight: 700; text-align: center; }
    .hint-red { color: #c00000; font-size: 11px; line-height: 1.3; }
    .box-header { background-color: #d9e1f2; font-weight: 700; text-align: center; }

    .ok { color: #198754; font-weight: 700; }
    .nok { color: #dc3545; font-weight: 700; }
    .num { font-variant-numeric: tabular-nums; }
    .center { text-align: center; }
    .bold { font-weight: 700; }
    .small { font-size: 11px; }

    input[type="text"], select {
      width: 100%;
      padding: 4px 6px;
      font-size: 12.5px;
      font-weight: 600;
      border: 1px solid #adb5bd;
      border-radius: 3px;
      background: #fff;
    }
    input[type="text"].center { text-align: center; }

    .flex-2 { display: flex; gap: 6px; }
    .flex-2 > * { flex: 1; }

    .btn-row { display: flex; gap: 6px; }
    .excel-btn {
      flex: 1;
      padding: 7px 10px;
      background-color: #e9edf4;
      border: 1px solid #8c8c8c;
      font-weight: 700;
      font-size: 13px;
      cursor: pointer;
      border-radius: 3px;
    }
    .excel-btn:hover { background-color: #d9e1f2; }
    .excel-btn.calc { background-color: #0d6efd; color: #fff; border-color: #0a58ca; }
    .excel-btn.calc:hover { background-color: #0b5ed7; }
    .excel-btn.primary { color: #0d6efd; }

    .export-bar {
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin: 24px 0 8px 0;
    }
    .btn-export {
      display: inline-block;
      padding: 6px 14px;
      background-color: #198754;
      color: #fff;
      text-decoration: none;
      font-weight: 700;
      font-size: 12.5px;
      border-radius: 4px;
      border: 1px solid #146c43;
    }
    .btn-export:hover { background-color: #157347; }

    .alert-error {
      background: #f8d7da;
      color: #842029;
      border: 1px solid #f5c2c7;
      padding: 8px 12px;
      margin-bottom: 12px;
      border-radius: 4px;
      font-weight: 600;
    }

    .kliste-wrap {
      overflow-x: auto;
      background: #fff;
      border: 2px solid #8c8c8c;
    }
    .kliste-table {
      width: 100%;
      border-collapse: collapse;
      font-size: 11.5px;
      white-space: nowrap;
    }
    .kliste-table th {
      background-color: #d9e1f2;
      border: 1px solid #8c8c8c;
      padding: 6px 8px;
      text-align: center;
      font-weight: 700;
    }
    .kliste-table td {
      border: 1px solid #bfbfbf;
      padding: 5px 8px;
      text-align: center;
    }
  </style>
</head>
<body>
<div class="page-wrapper">

  <div class="top-bar">
    <h1>Kabelberechnung</h1>
    <a href="/logout" class="btn-logout">Abmelden</a>
  </div>

  <div id="error-box" class="alert-error" style="{{ '' if error else 'display:none;' }}">{{ error or '' }}</div>

  {% macro sel(name) %}
    <select id="f_{{ name }}" name="{{ name }}">
      {% for code, text in opts[name] %}
        <option value="{{ code }}" {{ 'selected' if v[name]==code }}>{{ text }}</option>
      {% endfor %}
    </select>
  {% endmacro %}

  {% macro num(name) %}
    <input id="f_{{ name }}" name="{{ name }}" value="{{ v[name] }}" type="text" inputmode="decimal" class="center">
  {% endmacro %}

  {% macro show(x) %}
    {% if x is mapping and x.fehler %}{{ x.fehler }}{% elif x is number %}{{ ('%.2f'|format(x)).replace('.',',') }}{% else %}{{ x }}{% endif %}
  {% endmacro %}

  {% macro show_pct(x) %}
    {% if x is mapping and x.fehler %}{{ x.fehler }}{% elif x is number %}{{ ('%.2f'|format(x * 100)).replace('.',',') }} %{% else %}{{ x }}{% endif %}
  {% endmacro %}

  <form id="calc-form" method="post">
    <div class="main-grid">

      <div>
        <table class="excel-table">
          <tbody>
            <tr>
              <td class="lbl-purple">Kabelkennzeichnung:</td>
              <td colspan="3">
                <input id="f_kabel_bez" name="kabel_bez" value="{{ v.get('kabel_bez', 'Trafo->ZV') }}" type="text" class="bold">
              </td>
            </tr>
            <tr>
              <td class="lbl-purple">Art der Verteilung:</td>
              <td colspan="3">{{ sel('verteilung') }}</td>
            </tr>
Vorgabe ΔUMax:
ΔUMAX / [%]{{ num('du_max') }}

                1,00 % ΔU Vorzähler Übergabe - GHV-AV

                2,50 % ΔU Nachzähler - GHV - Uv

                0,50 % ΔU Uv - letztes BetriebsgerätNennspannung:
UN / [V]{{ num('u_n') }}{{ sel('system') }}Nennleistung:
PN / [kW]{{ num('p_n') }}{{ sel('motor') }}Wirkungsgrad:
η{{ num('eta') }}{{ sel('leitungsart') }}Leistungsfaktor:
cos φ{{ num('cos_phi') }}Nennstrom Überstrom-schutzeinrichtung:
IN / [A]{{ num('i_n') }}{{ sel('schutz') }}Querschnitt Aussenleiter:
(einfache Strecke 1 x S):
{{ sel('s_index') }}n x Anzahl Strecken Parallelleiter:
n / [ST]{{ num('n_par') }}einfache Leitungslänge:
L / [m]{{ num('length') }}Schutzleiterquerschnitt und Wahl Leiterisolierung:
{{ sel('pe_wahl') }}{{ sel('leitertemp') }}ört. Umgebungs-temperatur:
[°C]{{ num('t_amb') }}Anteil Oberschwingungsstrom (3.Ord.) % Außenleiterstrom:
{{ sel('oberschwingung') }}Beeinflussung Häufung:
{{ num('haeufung_anzahl') }}{{ sel('haeufung_typ') }}Referenzverlegeart Leitungsanlage:
{{ sel('verlegeart') }}Netzvorimpedanz
(bis Berechnungsbeginn):
ZV / [Ω]{{ num('z_v') }}

                0,02 Ω ab Übergabe US-Trafoausgang

                0,50 Ω Kabelanschluss Bez. 1, 4 - 9

                0,60 Ω Kabelanschluss Bez. 2, 3, 10 - 23{% set j3_val = (r.schaltregel.J3 if r and r.schaltregel.J3 is defined and r.schaltregel.J3 else ('OK' if r and r.schaltregel.J2 else '')) %}

Schaltstromregel OD. Schaltfaktor:
	{{ show(r.schaltregel.H1) if r else 'Ik1p ≥ Isd' }}	≥ Isd	{{ (r.schaltregel.J1 or 'ta <') if r else 'ta <' }}
{{ (show(r.schaltregel.H2) ~ ' A') if r else '-' }}
	{{ (show(r.schaltregel.I2) ~ (' V' if not r.schaltregel.J1 else ' A')) if r else '-' }}	{{ r.schaltregel.J2 if r else '-' }}
{{ show(r.schaltregel.H3) if r else '-' }}
	{{ show(j3_val) if r else '-' }}
{{ sel('du_basis') }}
	IST ΔU:	{{ show_pct(r.du) if r else '-' }}	{{ r.du_status if r else '-' }}
gesamt Impedanz Fehlerschleife:
	Zg / [Ω]	{{ show(r.z_g) if r else '-' }}
zugeführte Leistung:
	PZU / [kW]	{{ (show(r.p_zu) ~ ' kW') if r else '-' }}
Scheinleistung:
	SN / [kVA]	{{ (show(r.s_n) ~ ' kVA') if r else '-' }}
Schutzleiter (gewählt):
	PE	{{ (r.pe_text if r.pe_text is string else show(r.pe_text)) if r else '-' }}
Betriebsstrom:
	IB / [A]	{{ (show(r.i_b) ~ ' A') if r else '-' }}
Strombelastbarkeit n x Leiter (30°C),
OHNE Reduktion:
	Ir / [A]	{{ (show(r.i_r) ~ ' A') if r else '-' }}
Strombelastbarkeit Leiter GESAMT,
INKL. Reduktionsfaktoren:
	Iz / [A]	{{ (show(r.i_z) ~ ' A') if r else '-' }}
Reserve Leitungslänge bis ΔUmax:
	Lr / [m]	{{ (show(r.reserve_length) ~ ' m') if r else '-' }}
Kabelauslastung INKL. Reduktion:
	[%] / [°C]	{{ show_pct(r.utilization) if r else '-' }}	{{ (show(r.t_cond_status) ~ ' °C') if r else '-' }}
Reduzierung Strombelastbarkeit
Temperatur u. Leiterisolierung:
	f1	{{ show(r.f1) if r else '-' }}
Reduzierung Strombelastbarkeit
Einwirkung auf Neutralleiter (3. Ord.):
	f3	{{ show(r.f3) if r else '-' }}
Reduzierung Strombelastbarkeit
durch Häufung der Leitungsanlage:
	f4	{{ show(r.f4) if r else '-' }}
Nennstromregel:
	IB ≤	IN ≤	Iz
{{ show(r.i_b) if r else '-' }}
	{{ ('%.2f'|format(v['i_n']|float)).replace('.',',') }}	{{ show(r.i_z) if r else '-' }}
{{ (r.nennstromregel if r.nennstromregel is string else show(r.nennstromregel)) if r else '-' }}
Auslöseregel:
	I2 ≤	1,45 × Iz
{{ show(r.ausloeseregel.H24) if r else '-' }}
	{{ show(r.ausloeseregel.I24) if r else '-' }}
{{ (r.ausloeseregel.H25 if r.ausloeseregel.H25 is string else show(r.ausloeseregel.H25)) if r else '-' }}

KABELLISTE HAUPTLEITUNGSSYSTEM
Als Excel (.xlsx) herunterladen
{% for row in kliste %}
{% if row.kennzeichnung == 'MUSTERBERECHNUNG' %}
{% else %}
{% endif %}
{% endfor %}

Kabelkennzeichnung	Motorzuleitung	Material	n Parallel	Querschnitt [mm²]	Schutzleiter	Länge [m]	In [A]	Schutzorgan	Verlegeart	T umg [°C]	Faktoren	Iz [A]	IB [A]	Auslastung	max. ΔU	IST ΔU [V]	IST ΔU [%]	ΔU Status	Reserve L [m]	Auslöseregel	Abschaltzeit	Ia [A]	Ik1p [A]	Zv [Ω]	Zg [Ω]	Schaltregel	Un [V]	Sn [kVA]	Pzu [kW]
{{ row.kennzeichnung }}
	(Musterzeile – wird bei Klick auf „in Kabelliste übernehmen“ überschrieben)	{{ row.motor }}	{{ row.material }}	{{ show(row.n_par) }}	{{ show(row.querschnitt) }}	{{ row.schutzleiter }}	{{ show(row.laenge) }}	{{ show(row.nennstrom) }}	{{ row.schutzorgan }}	{{ row.verlegeart }}	{{ show(row.t_umgebung) }}	{{ show(row.faktoren_summe) }}	{{ show(row.iz) }}	{{ show(row.ib) }}	{{ show_pct(row.auslastung) }}	{{ show_pct(row.du_max) }}	{{ show(row.du_volt) }}	{{ show_pct(row.du_ist) }}	{{ row.du_status }}	{{ show(row.reserve_laenge) }}	{{ row.ausloeseregel }}	{{ row.abschaltzeit }}	{{ show(row.abschaltstrom) }}	{{ show(row.ik1) }}	{{ show(row.z_vor) }}	{{ show(row.z_schleife) }}	{{ row.schaltregel }}	{{ show(row.u_n) }}	{{ show(row.s_n) }}	{{ show(row.p_zu) }}

(function() {
const form = document.getElementById('calc-form');
const errBox = document.getElementById('error-box');
let timer = null;
function fmt(x) {
if (x === null || x === undefined) return '-';
if (typeof x === 'object' && x.fehler) return x.fehler;
if (typeof x === 'number') return x.toFixed(2).replace('.', ',');
return String(x);
}
function fmtPct(x) {
if (x === null || x === undefined) return '-';
if (typeof x === 'object' && x.fehler) return x.fehler;
if (typeof x === 'number') return (x * 100).toFixed(2).replace('.', ',') + ' %';
return String(x);
}
function setStatus(el, val) {
const txt = fmt(val);
el.textContent = txt;
el.className = 'center ' + (txt === 'OK' ? 'ok' : 'nok');
}
async function liveCalc() {
const fd = new FormData(form);
const payload = {};
fd.forEach((v, k) => { payload[k] = v; });
try {
const res = await fetch('/api/berechnung', {
method: 'POST',
headers: { 'Content-Type': 'application/json' },
body: JSON.stringify(payload)
});
const data = await res.json();
if (!res.ok || data.fehler || data.error) {
errBox.textContent = data.fehler || data.error || 'Berechnungsfehler';
errBox.style.display = 'block';
return;
}
errBox.style.display = 'none';
const r = data.ergebnis || data.result || data;
document.getElementById('r_schalt_h1').textContent = fmt(r.schaltregel.H1);
document.getElementById('r_schalt_j1').textContent = r.schaltregel.J1 || 'ta <';
document.getElementById('r_schalt_h2').textContent = fmt(r.schaltregel.H2) + ' A';
document.getElementById('r_schalt_i2').textContent = fmt(r.schaltregel.I2) + (!r.schaltregel.J1 ? ' V' : ' A');
document.getElementById('r_schalt_j2').textContent = r.schaltregel.J2 || '';
setStatus(document.getElementById('r_schalt_h3'), r.schaltregel.H3);
const j3Val = r.schaltregel.J3 ? r.schaltregel.J3 : (r.schaltregel.J2 ? 'OK' : '');
setStatus(document.getElementById('r_schalt_j3'), j3Val);
document.getElementById('r_du').textContent = fmtPct(r.du);
setStatus(document.getElementById('r_du_status'), r.du_status);
document.getElementById('r_z_g').textContent = fmt(r.z_g);
document.getElementById('r_p_zu').textContent = fmt(r.p_zu) + ' kW';
document.getElementById('r_s_n').textContent = fmt(r.s_n) + ' kVA';
document.getElementById('r_pe_text').textContent = fmt(r.pe_text);
document.getElementById('r_i_b').textContent = fmt(r.i_b) + ' A';
document.getElementById('r_i_r').textContent = fmt(r.i_r) + ' A';
document.getElementById('r_i_z').textContent = fmt(r.i_z) + ' A';
document.getElementById('r_reserve_length').textContent = fmt(r.reserve_length) + ' m';
document.getElementById('r_utilization').textContent = fmtPct(r.utilization);
document.getElementById('r_t_cond_status').textContent = fmt(r.t_cond_status) + ' °C';
document.getElementById('r_f1').textContent = fmt(r.f1);
document.getElementById('r_f3').textContent = fmt(r.f3);
document.getElementById('r_f4').textContent = fmt(r.f4);
const inNum = parseFloat(String(payload.i_n || '0').replace(',', '.'));
document.getElementById('r_nr_ib').textContent = fmt(r.i_b);
document.getElementById('r_nr_in').textContent = isNaN(inNum) ? (payload.i_n || '') : inNum.toFixed(2).replace('.', ',');
document.getElementById('r_nr_iz').textContent = fmt(r.i_z);
setStatus(document.getElementById('r_nennstromregel'), r.nennstromregel);
document.getElementById('r_ar_h24').textContent = fmt(r.ausloeseregel.H24);
document.getElementById('r_ar_i24').textContent = fmt(r.ausloeseregel.I24);
setStatus(document.getElementById('r_ar_h25'), r.ausloeseregel.H25);
} catch (e) {
}
}
form.querySelectorAll('input, select').forEach(el => {
el.addEventListener('change', liveCalc);
el.addEventListener('input', () => {
clearTimeout(timer);
timer = setTimeout(liveCalc, 200);
});
});
})();

"""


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


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        user = request.form.get("username", "").strip()
        pw = request.form.get("password", "")
        if hmac.compare_digest(user, APP_USER) and hmac.compare_digest(pw, APP_PASS):
            session["logged_in"] = True
            session["username"] = user
            return redirect(url_for("index"))
        return render_template_string(LOGIN_HTML, error="Benutzername oder Passwort ist falsch."), 401
    return render_template_string(LOGIN_HTML, error=None)


@app.get("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.get("/")
@login_required
def index():
    inp = CalcInput()
    res = to_json(evaluate(inp, TABLES))
    return render_template_string(INDEX_HTML, opts=options(), v=_format_v(inp, "Trafo->ZV"), r=res, kliste=get_kliste(), error=None)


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
        return render_template_string(INDEX_HTML, opts=options(), v=_format_v(inp, kabel_bez), r=res, kliste=get_kliste(), error=None)
    except ValueError as e:
        return render_template_string(INDEX_HTML, opts=options(), v=_format_v(CalcInput(), kabel_bez), r=None, kliste=get_kliste(), error=str(e)), 400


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
    """Exportiert die aktuelle Kabelliste als formatierte .xlsx-Datei."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Kabelliste"

    headers = [
        ("kennzeichnung", "Kabelkennzeichnung"),
        ("motor", "Motorzuleitung"),
        ("material", "CU- oder AL-Leiter"),
        ("n_par", "n Parallelleiter"),
        ("querschnitt", "Querschnitt Außenleiter [mm²]"),
        ("schutzleiter", "Querschnitt Schutzleiter"),
        ("laenge", "Leitungslänge [m]"),
        ("nennstrom", "Nennstrom In [A]"),
        ("schutzorgan", "Überstromschutzeinrichtung"),
        ("verlegeart", "Referenzverlegeart"),
        ("t_umgebung", "Umgebungstemp. [°C]"),
        ("faktoren_summe", "Summe Reduktionsfaktoren"),
        ("iz", "Iz GESAMT [A]"),
        ("ib", "Betriebsstrom IB [A]"),
        ("auslastung", "Kabelauslastung [%]"),
        ("du_max", "max. zul. ΔU [%]"),
        ("du_volt", "IST ΔU [V]"),
        ("du_ist", "IST ΔU [%]"),
        ("du_status", "ΔU Status"),
        ("reserve_laenge", "Reserve Leitungslänge [m]"),
        ("ausloeseregel", "Auslöseregel Überlast"),
        ("abschaltzeit", "Vorgabe Abschaltzeit [s]"),
        ("abschaltstrom", "notw. Abschaltstrom Ia [A]"),
        ("ik1", "Kurzschlussstrom Ik1p [A]"),
        ("z_vor", "Netzvorimpedanz Zv [Ω]"),
        ("z_schleife", "Schleifenimpedanz Zg [Ω]"),
        ("schaltregel", "Schaltstromregel"),
        ("u_n", "Nennspannung Un [V]"),
        ("s_n", "Scheinleistung Sn [kVA]"),
        ("p_zu", "zugeführte Leistung Pzu [kW]"),
    ]

    yellow_keys = {"n_par", "querschnitt", "laenge", "nennstrom", "schutzorgan", "iz", "ib", "s_n"}
    pct_keys = {"auslastung", "du_max", "du_ist"}

    thin = Side(border_style="thin", color="8C8C8C")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill_title = PatternFill("solid", fgColor="1F4E78")
    fill_header = PatternFill("solid", fgColor="D9E1F2")
    fill_yellow = PatternFill("solid", fgColor="FFF2CC")

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    title_cell = ws.cell(row=1, column=1, value="KABELLISTE HAUPTLEITUNGSSYSTEM")
    title_cell.font = Font(bold=True, size=13, color="FFFFFF")
    title_cell.fill = fill_title
    title_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24

    ws.row_dimensions[2].height = 32
    for col_idx, (key, title) in enumerate(headers, start=1):
        cell = ws.cell(row=2, column=col_idx, value=title)
        cell.font = Font(bold=True, size=10)
        cell.fill = fill_yellow if key in yellow_keys else fill_header
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for row_idx, row in enumerate(get_kliste(), start=3):
        if row.get("kennzeichnung") == MUSTER:
            cell = ws.cell(row=row_idx, column=1, value=MUSTER)
            cell.font = Font(italic=True, color="666666")
            continue

        for col_idx, (key, _) in enumerate(headers, start=1):
            val = row.get(key)
            if isinstance(val, dict) and "fehler" in val:
                val = val["fehler"]

            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center")

            if key in yellow_keys:
                cell.fill = fill_yellow
                cell.font = Font(bold=True)

            if isinstance(val, (int, float)):
                if key in pct_keys:
                    cell.number_format = "0.00%"
                else:
                    cell.number_format = "0.00"

            if val == "OK":
                cell.font = Font(bold=True, color="198754")
            elif val == "NOT OK":
                cell.font = Font(bold=True, color="DC3545")

    for col_idx, (_, title) in enumerate(headers, start=1):
        col_letter = ws.cell(row=2, column=col_idx).column_letter
        ws.column_dimensions[col_letter].width = max(len(title) + 3, 13)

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
@app.errorhandler(Exception)
def handle_exception(e):
    import traceback
    log.exception("Serverfehler")
    return f"<pre style='background:#f8d7da;color:#842029;padding:16px;'>{traceback.format_exc()}</pre>", 500


@app.get("/healthz")
def healthz():
    return {"status": "ok"}


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False)

