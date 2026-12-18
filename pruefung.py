import json
import math
from pathlib import Path
from datetime import datetime, timezone

LABELS = ['Betriebsstrom','Belastbarkeit vor Korrektur','Belastbarkeit gesamt','Spannungsfall',
          'Schleifenimpedanz','Kurzschlussstrom','Abschaltstrom','Auslastung','Längenreserve',
          'Leitertemperatur','Scheinleistung','Temperaturfaktor','Spannungsfall','Nennstrom','Überlast','Abschaltung']
UNITS = ['A','A','A','%','Ω','A','A','%','m','°C','kVA','','','','','']


def display(value, unit):
    if isinstance(value, (float, int)):
        value = format(value * (100 if unit == '%' else 1), '.10g').replace('.', ',')
    return f"{value} {unit}".strip() if value is not None else 'Fehlt'


def report():
    from app import CalcInput, evaluate, to_json, TABLES
    cases = json.loads(Path(__file__).with_name('referenzen.json').read_text(encoding='utf8'))
    if len(cases) != 100:
        raise ValueError('Referenzsatz unvollständig')
    rows = []
    for group, params, expected in cases:
        if len(expected) != 16:
            raise ValueError('Messwerte unvollständig')
        try:
            actual = to_json(evaluate(CalcInput(**params), TABLES))
        except Exception:
            actual = {}
        items = []
        for (key, target), label, unit in zip(expected.items(), LABELS, UNITS):
            value = actual
            for part in key.split('.'):
                value = value.get(part) if isinstance(value, dict) else None
            if isinstance(target, (int, float)):
                ok = type(value) in (float, int) and math.isclose(value, target, rel_tol=1e-9, abs_tol=1e-10)
            else:
                ok = value == target
            items.append((label, display(target, unit), display(value, unit), ok))
        section = TABLES['querschnitte'][params['s_index']-1]
        rows.append(dict(group=group, p=params, section=section, items_list=items,
                         ok=all(x[3] for x in items), negative=any(x[1]=='NOT OK' for x in items)))
    return dict(rows=rows, passed=sum(r['ok'] for r in rows),
                negative=sum(r['negative'] for r in rows),
                stamp=datetime.now(timezone.utc).strftime('%d.%m.%Y · %H:%M UTC'))
