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
            <tr>
              <td class="lbl-purple">Vorgabe ΔU<sub>Max</sub>:</td>
              <td class="unit-cell">ΔU<sub>MAX</sub> / [%]</td>
              <td style="width: 18%;">{{ num('du_max') }}</td>
              <td class="hint-red">
                <u>Vorschlag Staffelung Spannungsfall:</u><br>
                1,00 % ΔU Vorzähler Übergabe - GHV-AV<br>
                2,50 % ΔU Nachzähler - GHV - Uv<br>
                0,50 % ΔU Uv - letztes Betriebsgerät
              </td>
            </tr>
            <tr>
              <td class="lbl-purple">Nennspannung:</td>
              <td class="unit-cell">U<sub>N</sub> / [V]</td>
              <td>{{ num('u_n') }}</td>
              <td>{{ sel('system') }}</td>
            </tr>
            <tr>
              <td class="lbl-purple">Nennleistung:</td>
              <td class="unit-cell">P<sub>N</sub> / [kW]</td>
              <td>{{ num('p_n') }}</td>
              <td>{{ sel('motor') }}</td>
            </tr>
            <tr>
              <td class="lbl-purple">Wirkungsgrad:</td>
              <td class="unit-cell">η</td>
              <td>{{ num('eta') }}</td>
              <td>{{ sel('leitungsart') }}</td>
            </tr>
            <tr>
              <td class="lbl-purple">Leistungsfaktor:</td>
              <td class="unit-cell">cos φ</td>
              <td>{{ num('cos_phi') }}</td>
              <td></td>
            </tr>
            <tr>
              <td class="lbl-purple">Nennstrom Überstrom-schutzeinrichtung:</td>
              <td class="unit-cell">I<sub>N</sub> / [A]</td>
              <td>{{ num('i_n') }}</td>
              <td>{{ sel('schutz') }}</td>
            </tr>
            <tr>
              <td class="lbl-purple">Querschnitt Aussenleiter:<br><span style="font-weight:400;font-size:11px;">(einfache Strecke 1 x S):</span></td>
              <td colspan="2">{{ sel('s_index') }}</td>
              <td>
                <div class="flex-2">
                  {{ sel('n_loaded') }}
                  {{ sel('material') }}
                </div>
              </td>
            </tr>
            <tr>
              <td class="lbl-purple">n x Anzahl Strecken Parallelleiter:</td>
              <td class="unit-cell">n / [ST]</td>
              <td colspan="2">{{ num('n_par') }}</td>
            </tr>
            <tr>
              <td class="lbl-purple">einfache Leitungslänge:</td>
              <td class="unit-cell">L / [m]</td>
              <td colspan="2">{{ num('length') }}</td>
            </tr>
            <tr>
              <td class="lbl-purple">Schutzleiterquerschnitt und Wahl Leiterisolierung:</td>
              <td colspan="2">{{ sel('pe_wahl') }}</td>
              <td>{{ sel('leitertemp') }}</td>
            </tr>
            <tr>
              <td class="lbl-purple">ört. Umgebungs-temperatur:</td>
              <td class="unit-cell">[°C]</td>
              <td colspan="2">{{ num('t_amb') }}</td>
            </tr>
            <tr>
              <td class="lbl-purple">Anteil Oberschwingungsstrom (3.Ord.) % Außenleiterstrom:</td>
              <td colspan="3">{{ sel('oberschwingung') }}</td>
            </tr>
            <tr>
              <td class="lbl-purple">Beeinflussung Häufung:</td>
              <td colspan="2">{{ num('haeufung_anzahl') }}</td>
              <td>{{ sel('haeufung_typ') }}</td>
            </tr>
            <tr>
              <td class="lbl-purple">Referenzverlegeart Leitungsanlage:</td>
              <td colspan="3">{{ sel('verlegeart') }}</td>
            </tr>
            <tr>
              <td class="lbl-purple">Netzvorimpedanz<br><span style="font-weight:400;font-size:11px;">(bis Berechnungsbeginn):</span></td>
              <td class="unit-cell">Z<sub>V</sub> / [Ω]</td>
              <td>{{ num('z_v') }}</td>
              <td class="hint-red">
                <u>übliche Werte:</u><br>
                0,02 Ω ab Übergabe US-Trafoausgang<br>
                0,50 Ω Kabelanschluss Bez. 1, 4 - 9<br>
                0,60 Ω Kabelanschluss Bez. 2, 3, 10 - 23
              </td>
            </tr>
            <tr>
              <td colspan="4" style="padding:5px;">
                <div class="btn-row">
                  <button type="submit" name="action" value="calc" class="excel-btn calc">Berechnen</button>
                  <button type="submit" name="action" value="add" class="excel-btn primary">in Kabelliste übernehmen</button>
                  <button type="submit" name="action" value="reset" class="excel-btn">Kabelliste rückstellen</button>
                </div>
              </td>
            </tr>
          </tbody>
        </table>
      </div>

      <div>
        {% set sr = r.schaltregel if (r and r.schaltregel is mapping) else {} %}
        {% set ar = r.ausloeseregel if (r and r.ausloeseregel is mapping) else {} %}
        {% set j3_val = sr.get('J3') or ('OK' if sr.get('J2') else '') %}
        <table class="excel-table">
          <tbody>
            <tr class="box-header">
              <td rowspan="3" style="width: 44%;">Schaltstromregel OD. Schaltfaktor:</td>
              <td class="small" id="r_schalt_h1">{{ show(sr.get('H1', 'Ik1p ≥ Isd')) }}</td>
              <td class="small">≥ Isd</td>
              <td class="small" id="r_schalt_j1">{{ sr.get('J1') or 'ta <' }}</td>
            </tr>
            <tr class="center bold num">
              <td id="r_schalt_h2">{{ (show(sr.get('H2')) ~ ' A') if sr else '-' }}</td>
              <td id="r_schalt_i2">{{ (show(sr.get('I2')) ~ (' V' if not sr.get('J1') else ' A')) if sr else '-' }}</td>
              <td id="r_schalt_j2">{{ sr.get('J2', '-') }}</td>
            </tr>
            <tr class="center">
              <td colspan="2" id="r_schalt_h3" class="{{ 'ok' if sr.get('H3')=='OK' else 'nok' }}">{{ show(sr.get('H3', '-')) }}</td>
              <td id="r_schalt_j3" class="{{ 'ok' if j3_val=='OK' else 'nok' }}">{{ show(j3_val) if j3_val else '-' }}</td>
            </tr>
            <tr>
              <td>{{ sel('du_basis') }}</td>
              <td class="lbl-blue center">IST ΔU:</td>
              <td class="val-blue num" id="r_du">{{ show_pct(r.du) if r else '-' }}</td>
              <td class="center {{ 'ok' if r and r.du_status=='OK' else 'nok' }}" id="r_du_status">{{ r.du_status if r else '-' }}</td>
            </tr>
            <tr>
              <td class="lbl-blue">gesamt Impedanz Fehlerschleife:</td>
              <td class="unit-cell">Z<sub>g</sub> / [Ω]</td>
              <td colspan="2" class="val-blue num" id="r_z_g">{{ show(r.z_g) if r else '-' }}</td>
            </tr>
            <tr>
              <td class="lbl-blue">zugeführte Leistung:</td>
              <td class="unit-cell">P<sub>ZU</sub> / [kW]</td>
              <td colspan="2" class="val-blue num" id="r_p_zu">{{ (show(r.p_zu) ~ ' kW') if r else '-' }}</td>
            </tr>
            <tr>
              <td class="lbl-blue">Scheinleistung:</td>
              <td class="unit-cell">S<sub>N</sub> / [kVA]</td>
              <td colspan="2" class="val-blue num" id="r_s_n">{{ (show(r.s_n) ~ ' kVA') if r else '-' }}</td>
            </tr>
            <tr>
              <td class="lbl-blue">Schutzleiter (gewählt):</td>
              <td class="unit-cell">PE</td>
              <td colspan="2" class="val-blue" id="r_pe_text">{{ (r.pe_text if r.pe_text is string else show(r.pe_text)) if r else '-' }}</td>
            </tr>
            <tr>
              <td class="lbl-blue">Betriebsstrom:</td>
              <td class="unit-cell">I<sub>B</sub> / [A]</td>
              <td colspan="2" class="val-blue num" id="r_i_b">{{ (show(r.i_b) ~ ' A') if r else '-' }}</td>
            </tr>
            <tr>
              <td class="lbl-blue">Strombelastbarkeit n x Leiter (30°C),<br><span style="font-weight:400;font-size:11px;">OHNE Reduktion:</span></td>
              <td class="unit-cell">I<sub>r</sub> / [A]</td>
              <td colspan="2" class="val-blue num" id="r_i_r">{{ (show(r.i_r) ~ ' A') if r else '-' }}</td>
            </tr>
            <tr>
              <td class="lbl-blue">Strombelastbarkeit Leiter GESAMT,<br><span style="font-weight:400;font-size:11px;">INKL. Reduktionsfaktoren:</span></td>
              <td class="unit-cell">I<sub>z</sub> / [A]</td>
              <td colspan="2" class="val-yellow val-blue num" id="r_i_z">{{ (show(r.i_z) ~ ' A') if r else '-' }}</td>
            </tr>
            <tr>
              <td class="lbl-blue">Reserve Leitungslänge bis ΔUmax:</td>
              <td class="unit-cell">L<sub>r</sub> / [m]</td>
              <td colspan="2" class="val-blue num" id="r_reserve_length">{{ (show(r.reserve_length) ~ ' m') if r else '-' }}</td>
            </tr>
            <tr>
              <td class="lbl-blue">Kabelauslastung INKL. Reduktion:</td>
              <td class="unit-cell">[%] / [°C]</td>
              <td class="val-blue num" id="r_utilization">{{ show_pct(r.utilization) if r else '-' }}</td>
              <td class="val-blue num" id="r_t_cond_status">{{ (show(r.t_cond_status) ~ ' °C') if r else '-' }}</td>
            </tr>
            <tr>
              <td class="lbl-blue">Reduzierung Strombelastbarkeit<br><span style="font-weight:400;font-size:11px;">Temperatur u. Leiterisolierung:</span></td>
              <td class="unit-cell">f<sub>1</sub></td>
              <td colspan="2" class="val-blue num" id="r_f1">{{ show(r.f1) if r else '-' }}</td>
            </tr>
            <tr>
              <td class="lbl-blue">Reduzierung Strombelastbarkeit<br><span style="font-weight:400;font-size:11px;">Einwirkung auf Neutralleiter (3. Ord.):</span></td>
              <td class="unit-cell">f<sub>3</sub></td>
              <td colspan="2" class="val-blue num" id="r_f3">{{ show(r.f3) if r else '-' }}</td>
            </tr>
            <tr>
              <td class="lbl-blue">Reduzierung Strombelastbarkeit<br><span style="font-weight:400;font-size:11px;">durch Häufung der Leitungsanlage:</span></td>
              <td class="unit-cell">f<sub>4</sub></td>
              <td colspan="2" class="val-blue num" id="r_f4">{{ show(r.f4) if r else '-' }}</td>
            </tr>
            <tr>
              <td rowspan="3" class="lbl-blue">Nennstromregel:</td>
              <td class="unit-cell">I<sub>B</sub> ≤</td>
              <td class="unit-cell">I<sub>N</sub> ≤</td>
              <td class="unit-cell">I<sub>z</sub></td>
            </tr>
            <tr class="center bold num">
              <td id="r_nr_ib">{{ show(r.i_b) if r else '-' }}</td>
              <td id="r_nr_in">{{ ('%.2f'|format(v['i_n']|float)).replace('.',',') }}</td>
              <td id="r_nr_iz">{{ show(r.i_z) if r else '-' }}</td>
            </tr>
            <tr class="center">
              <td colspan="3" id="r_nennstromregel" class="{{ 'ok' if r and r.nennstromregel=='OK' else 'nok' }}">{{ (r.nennstromregel if r.nennstromregel is string else show(r.nennstromregel)) if r else '-' }}</td>
            </tr>
            <tr>
              <td rowspan="3" class="lbl-blue">Auslöseregel:</td>
              <td class="unit-cell">I<sub>2</sub> ≤</td>
              <td colspan="2" class="unit-cell">1,45 × I<sub>z</sub></td>
            </tr>
            <tr class="center bold num">
              <td id="r_ar_h24">{{ show(ar.get('H24', '-')) }}</td>
              <td colspan="2" id="r_ar_i24">{{ show(ar.get('I24', '-')) }}</td>
            </tr>
            <tr class="center">
              <td colspan="3" id="r_ar_h25" class="{{ 'ok' if ar.get('H25')=='OK' else 'nok' }}">{{ show(ar.get('H25', '-')) }}</td>
            </tr>
          </tbody>
        </table>
      </div>

    </div>
  </form>
  <div class="export-bar">
    <h2>KABELLISTE HAUPTLEITUNGSSYSTEM</h2>
    <a href="/export/excel" class="btn-export">Als Excel (.xlsx) herunterladen</a>
  </div>

  <div class="kliste-wrap">
    <table class="kliste-table">
      <thead>
        <tr>
          <th>Kabelkennzeichnung</th>
          <th>Motorzuleitung</th>
          <th>Material</th>
          <th class="val-yellow">n Parallel</th>
          <th class="val-yellow">Querschnitt [mm²]</th>
          <th>Schutzleiter</th>
          <th class="val-yellow">Länge [m]</th>
          <th class="val-yellow">In [A]</th>
          <th class="val-yellow">Schutzorgan</th>
          <th>Verlegeart</th>
          <th>T umg [°C]</th>
          <th>Faktoren</th>
          <th class="val-yellow">Iz [A]</th>
          <th class="val-yellow">IB [A]</th>
          <th>Auslastung</th>
          <th>max. ΔU</th>
          <th>IST ΔU [V]</th>
          <th>IST ΔU [%]</th>
          <th>ΔU Status</th>
          <th>Reserve L [m]</th>
          <th>Auslöseregel</th>
          <th>Abschaltzeit</th>
          <th>Ia [A]</th>
          <th>Ik1p [A]</th>
          <th>Zv [Ω]</th>
          <th>Zg [Ω]</th>
          <th>Schaltregel</th>
          <th>Un [V]</th>
          <th class="val-yellow">Sn [kVA]</th>
          <th>Pzu [kW]</th>
        </tr>
      </thead>
      <tbody>
        {% for row in kliste %}
        <tr>
          <td class="bold">{{ row.kennzeichnung }}</td>
          {% if row.kennzeichnung == 'MUSTERBERECHNUNG' %}
            <td colspan="29" style="color:#666; text-align:left;">(Musterzeile – wird bei Klick auf „in Kabelliste übernehmen“ überschrieben)</td>
          {% else %}
            <td>{{ row.motor }}</td>
            <td>{{ row.material }}</td>
            <td class="val-yellow num">{{ show(row.n_par) }}</td>
            <td class="val-yellow num">{{ show(row.querschnitt) }}</td>
            <td>{{ row.schutzleiter }}</td>
            <td class="val-yellow num">{{ show(row.laenge) }}</td>
            <td class="val-yellow num">{{ show(row.nennstrom) }}</td>
            <td class="val-yellow">{{ row.schutzorgan }}</td>
            <td>{{ row.verlegeart }}</td>
            <td class="num">{{ show(row.t_umgebung) }}</td>
            <td class="num">{{ show(row.faktoren_summe) }}</td>
            <td class="val-yellow num">{{ show(row.iz) }}</td>
            <td class="val-yellow num">{{ show(row.ib) }}</td>
            <td class="num">{{ show_pct(row.auslastung) }}</td>
            <td class="num">{{ show_pct(row.du_max) }}</td>
            <td class="num">{{ show(row.du_volt) }}</td>
            <td class="num">{{ show_pct(row.du_ist) }}</td>
            <td class="{{ 'ok' if row.du_status=='OK' else 'nok' }}">{{ row.du_status }}</td>
            <td class="num">{{ show(row.reserve_laenge) }}</td>
            <td class="{{ 'ok' if row.ausloeseregel=='OK' else 'nok' }}">{{ row.ausloeseregel }}</td>
            <td>{{ row.abschaltzeit }}</td>
            <td class="num">{{ show(row.abschaltstrom) }}</td>
            <td class="num">{{ show(row.ik1) }}</td>
            <td class="num">{{ show(row.z_vor) }}</td>
            <td class="num">{{ show(row.z_schleife) }}</td>
            <td class="{{ 'ok' if row.schaltregel=='OK' else 'nok' }}">{{ row.schaltregel }}</td>
            <td class="num">{{ show(row.u_n) }}</td>
            <td class="val-yellow num">{{ show(row.s_n) }}</td>
            <td class="num">{{ show(row.p_zu) }}</td>
          {% endif %}
        </tr>
        {% endfor %}
      </tbody>
    </table>
  </div>

</div>

<script>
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
</script>
</body>
</html>"""



