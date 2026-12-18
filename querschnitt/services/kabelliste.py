"""Port der VBA-Prozeduren aus Modul 'Programmcode' (Excel-Makros Kabelliste).

VBA ``Übernahme_KListe``  -> :func:`uebernahme`   (Berechnung in Kabelliste übernehmen)
VBA ``KListe_rückstellen`` -> :func:`zuruecksetzen` (Kabelliste leeren, Musterzeile)
"""
from __future__ import annotations

from typing import Any

from .calc_engine import CalcInput, Calculation, evaluate
from .excel_compat import XlError

MUSTER = "MUSTERBERECHNUNG"

#: Spalten der Kabelliste in Reihenfolge des VBA-Makros (Excel-Spalte -> Feldname)
COLUMNS: dict[str, str] = {
    "A": "sortierung", "B": "kennzeichnung", "C": "isolation", "D": "material", "E": "n_par", "F": "querschnitt", "G": "schutzleiter",
    "H": "laenge", "I": "nennstrom", "J": "schutzorgan", "K": "verlegeart", "L": "t_umgebung", "M": "faktoren_summe",
    "N": "iz", "O": "ib", "P": "auslastung", "Q": "du_max", "R": "du_volt", "S": "du_ist", "T": "du_status",
    "U": "reserve_laenge", "V": "ausloeseregel", "W": "abschaltzeit", "X": "abschaltstrom", "Y": "ik1",
    "Z": "z_vor", "AA": "z_schleife", "AB": "schaltregel", "AC": "u_n", "AD": "s_n", "AE": "p_zu", "AF": "pruefanmerkung",
}


def uebernahme(entries: list[dict[str, Any]], kennzeichnung: str, inp: CalcInput) -> list[dict[str, Any]]:
    """Fügt die aktuelle Berechnung als NEUE oberste Zeile ein (VBA: Rows(4).Insert).

    Ist die oberste Zeile die Musterzeile ``MUSTERBERECHNUNG``, wird sie überschrieben statt eingefügt.
    Es werden Werte kopiert (Momentaufnahme), keine Verknüpfungen - wie im VBA-Original.
    ``R`` (DU in V) entspricht der Formel ``=RC[11]*RC[1]`` = ``u_n * du_ist``.
    """
    c = Calculation(inp)
    r = evaluate(inp)
    sr, ar = r["schaltregel"], r["ausloeseregel"]
    row: dict[str, Any] = {
        "isolation": c.t["leitertemperatur"]["namen"][inp.leitertemp - 1],
        "kennzeichnung": kennzeichnung, "motor": c.t["motor"]["namen"][inp.motor - 1], "material": c.mat,
        "n_par": inp.n_par, "querschnitt": r["s"], "schutzleiter": r["pe_text"], "laenge": inp.length,
        "nennstrom": inp.i_n, "schutzorgan": c.t["ueberstromschutz"]["namen"][inp.schutz - 1],
        "verlegeart": r["letter"], "t_umgebung": inp.t_amb, "faktoren_summe": r["f_total"], "iz": r["i_z"],
        "ib": r["i_b"], "auslastung": r["utilization"], "du_max": inp.du_max, "du_ist": r["du"],
        "du_status": r["du_status"], "reserve_laenge": r["reserve_length"], "ausloeseregel": ar["H25"],
        "abschaltzeit": r["ta_vorgabe"], "abschaltstrom": r["ia"], "ik1": r["ik1"], "z_vor": inp.z_v,
        "z_schleife": r["z_g"], "schaltregel": sr["H3"], "u_n": inp.u_n, "s_n": r["s_n"], "p_zu": r["p_zu"],
        "pruefanmerkung": None,
    }
    try:
        row["du_volt"] = inp.u_n * row["du_ist"]
    except TypeError:
        row["du_volt"] = XlError("#VALUE!")
    out = list(entries)
    if out and out[0].get("kennzeichnung") == MUSTER:
        out[0] = row
    else:
        out.insert(0, row)
    return out


def zuruecksetzen() -> list[dict[str, Any]]:
    """VBA ``KListe_rückstellen``: Liste leeren; zurück bleibt nur die Musterzeile."""
    return [{"kennzeichnung": MUSTER}]

