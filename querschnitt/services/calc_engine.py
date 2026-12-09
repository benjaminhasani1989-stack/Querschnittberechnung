"""Berechnungskern: 1:1-Portierung der Excel-Blätter 'Berechnung' + 'Daten' (Querschnittsberechnung NN).

Jede Methode trägt im Docstring die Excel-Quellzelle. Die Reihenfolge der Rechenoperationen entspricht
den Excel-Formeln (Gleitkomma-identisch). Excel-Fehler (#N/A, #VALUE! ...) werden als XlError-Werte
zurückgegeben statt Exceptions nach außen zu werfen - wie in Excel.
Bekannte Auffälligkeiten der Vorlage sind mit "QUIRK" markiert und bewusst übernommen.
"""
from __future__ import annotations

import json
import math
from dataclasses import dataclass, field
from functools import cached_property
from pathlib import Path
from typing import Any

from .excel_compat import (NA, VALUE, XlError, lookup, num, text_num, xl_cmp, xl_div, xl_eq,
                           xl_round, xl_sqrt)

TABLES_FILE = Path(__file__).resolve().parent.parent / "tables.json"


def load_tables(path: Path = TABLES_FILE) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


@dataclass
class CalcInput:
    """Alle Eingabezellen. Excel-Zelle in Kommentar."""
    material: int = 1             # Daten!B4   1=CU 2=AL
    system: int = 3               # Daten!G4   1=DC 2=AC 3=Drehstrom
    n_loaded: int = 3             # Daten!I4   Anzahl belasteter Leiter
    leitungsart: int = 1          # Daten!K4   1 Kabel, 2 Freileitung, 3 Schiene (->Reaktanz)
    s_index: int = 6              # Daten!L8   Index Querschnitt 1..16
    verlegeart: int = 6           # Daten!BZ4  1..8
    haeufung_anzahl: int = 1      # Daten!BA3  1..20
    haeufung_typ: int = 1         # Daten!BA5  1..5
    oberschwingung: int = 1       # Daten!BW4  1/2
    verteilung: int = 1           # Daten!CC4  1..5
    schutz: int = 6               # Daten!CF4  1..8
    motor: int = 2                # Daten!CL4  1/2
    leitertemp: int = 4           # Daten!CO4  1..7
    pe_wahl: int = 1              # Daten!AP4  1=voll 2=reduziert
    du_basis: int = 1             # Daten!AU8  1=Nennstrom 2=Betriebsstrom
    du_max: float = 0.03          # Berechnung!C4
    u_n: float = 400.0            # Berechnung!C5
    p_n: float = 18.0             # Berechnung!C6
    eta: float = 1.0              # Berechnung!C7
    cos_phi: float = 0.9          # Berechnung!C8
    i_n: float = 50.0             # Berechnung!C9
    n_par: float = 1.0            # Berechnung!C12
    length: float = 30.0          # Berechnung!C13
    t_amb: float = 25.0           # Berechnung!C17
    z_v: float = 0.5              # Berechnung!C23
    f2: float = 1.0               # Berechnung!I17 (in Excel fest 1)


def _safe(fn):
    """Cacht Wert ODER Excel-Fehler pro Zelle (wie Excel: Fehler pflanzt sich fort)."""
    name = fn.__name__

    def wrapper(self):
        cache = self._cache
        if name not in cache:
            try:
                cache[name] = fn(self)
            except XlError as e:
                cache[name] = e
        v = cache[name]
        if isinstance(v, XlError):
            raise v
        return v
    wrapper.__name__ = name
    wrapper.__doc__ = fn.__doc__
    return property(wrapper)


class Calculation:
    def __init__(self, inp: CalcInput, tables: dict[str, Any] | None = None) -> None:
        self.i = inp
        self.t = tables or load_tables()
        self._cache: dict[str, Any] = {}

    # ---- Auswahl-Lookups (Daten!A4:CP4) ---------------------------------------------------
    @property
    def mat(self) -> str:
        """Daten!P4 =IF(B4=1,"CU","AL")"""
        return "CU" if self.i.material == 1 else "AL"

    @_safe
    def s(self) -> float:
        """Daten!M4 =LOOKUP(L8,L9:L24,M9:M24)"""
        return lookup(self.i.s_index, list(range(1, 17)), self.t["querschnitte"])

    @_safe
    def sys_name(self) -> str:
        """Daten!F4 / Berechnung!E5"""
        return lookup(self.i.system, self.t["spannungssystem"]["codes"], self.t["spannungssystem"]["names"])

    @_safe
    def x_km(self) -> float:
        """Daten!L4 Reaktanz Ohm/km"""
        t = self.t["leitungsart"]
        return lookup(self.i.leitungsart, t["codes"], t["x_ohm_per_km"])

    @_safe
    def letter(self) -> str:
        """Daten!CA4 / N4"""
        t = self.t["verlegeart"]
        return lookup(self.i.verlegeart, t["codes"], t["letters"])

    @_safe
    def t_max(self) -> float:
        """Daten!CP4"""
        t = self.t["leitertemperatur"]
        return lookup(self.i.leitertemp, t["codes"], t["tmax"])

    # ---- Leistung / Strom (Berechnung!I6:I9) ---------------------------------------------
    @_safe
    def p_zu(self) -> float:
        """Berechnung!I6 =C6/C7"""
        return xl_div(self.i.p_n, self.i.eta)

    @_safe
    def s_n(self) -> Any:
        """Berechnung!I7 =IF(E5="Gleichstrom","-",I6/C8)"""
        if xl_eq(self.sys_name, "Gleichstrom"):
            return "-"
        return xl_div(self.p_zu, self.i.cos_phi)

    @_safe
    def i_b(self) -> float:
        """Berechnung!I9  (Textvergleich case-insensitiv wie Excel)"""
        i = self.i
        if xl_eq(self.sys_name, "drehstrom"):
            return xl_div(self.p_zu * 1000, math.sqrt(3) * i.u_n * i.cos_phi)
        if xl_eq(self.sys_name, "Wechselstrom"):
            return xl_div(self.p_zu * 1000, i.u_n * i.cos_phi)
        return xl_div(self.p_zu * 1000, i.u_n)

    # ---- Strombelastbarkeit ---------------------------------------------------------------
    @_safe
    def ir_table(self) -> float:
        """Daten!Q4 =IF(B4=1,SUM(N5:AK5),SUM(N26:AK26)); 'X' zählt als 0 (SUM ignoriert Text)."""
        col = lookup(self.i.n_loaded, [1, 2, 3], [0, 1, 2])
        v = self.t["ir"][self.mat][self.letter][int(self.s_idx)][col]
        return float(v) if isinstance(v, (int, float)) else 0.0

    @_safe
    def s_idx(self) -> int:
        return self.t["querschnitte"].index(self.s)

    @_safe
    def i_r(self) -> Any:
        """Berechnung!I10 =IF(Daten!Q4=0,"KEINE Norm Werte!",Daten!Q4*C12)"""
        q = self.ir_table
        return "KEINE Norm Werte!" if q == 0 else q * self.i.n_par

    @_safe
    def f1(self) -> float:
        """Berechnung!I15 =ROUND(SQRT((Daten!CP4-C17)/(70-30)),4)  QUIRK: Basis 70-30 für alle Isolationen"""
        return xl_round(xl_sqrt((self.t_max - self.i.t_amb) / (70 - 30)), 4)

    @_safe
    def f3(self) -> float:
        """Berechnung!I18 =Daten!BX4"""
        t = self.t["oberschwingung"]
        return lookup(self.i.oberschwingung, t["codes"], t["f3"])

    @_safe
    def f4_raw(self) -> Any:
        """Daten!BB4 =LOOKUP(BA3,BB3:BU3,BB5:BU5)"""
        h = self.t["haeufung"]
        row = h["faktoren"][int(lookup(self.i.haeufung_typ, h["typen"], list(range(len(h["typen"])))))]
        return lookup(self.i.haeufung_anzahl, h["anzahl"], row)

    @_safe
    def f4(self) -> Any:
        """Berechnung!I19"""
        v = self.f4_raw
        return "> Häuffung,\nweniger Kabeln!" if xl_eq(v, "X") else v

    @_safe
    def i_z(self) -> Any:
        """Berechnung!I12 =IF(I10="andere...","NOT OK",I10*I15*I17*I19*I18)  (Text*Zahl -> #VALUE!)"""
        i10 = self.i_r
        if xl_eq(i10, "andere Verlege-\nlegeart wählen!"):
            return "NOT OK"
        return num(i10) if False else _mul(i10, self.f1, self.i.f2, self.f4, self.f3)

    @_safe
    def f_total(self) -> float:
        """Daten!EU4 =EU5*EU6*EU7*EU8 (ungerundetes f1*f2*f3*f4)"""
        return _mul(self.f1, self.i.f2, self.f3, self.f4)

    @_safe
    def utilization(self) -> float:
        """Berechnung!I14 =I9/I12"""
        return xl_div(self.i_b, self.i_z)

    # ---- Leitertemperatur / Widerstände --------------------------------------------------
    @_safe
    def t_cond(self) -> float:
        """Daten!EW4 =ROUND(EW5*EW10/EW6+EW8,0)  (EW5=IB, EW6=Iz, EW10=Tmax-Tamb, EW8=Tamb)"""
        dt = self.t_max - self.i.t_amb
        return xl_round(xl_div(self.i_b * dt, self.i_z) + self.i.t_amb, 0)

    @_safe
    def t_cond_status(self) -> Any:
        """Berechnung!J14 =Daten!EX4 =IF(EW4<=EW9,EW4,"NOTOK")"""
        return self.t_cond if self.t_cond <= self.t_max else "NOTOK"

    def _r20(self, idx: int) -> Any:
        return self.t["r20_ohm_km"][self.mat][idx]

    def _rx(self, idx: int) -> float:
        """Daten!AM9.. =AL*(1+alpha*(AM8-20)); AM8=EW4 (Alu: AM29=AM8)"""
        return num(self._r20(idx)) * (1 + self.t["material"]["alpha"][self.mat] * (self.t_cond - 20))

    def _zs(self, idx: int) -> float:
        """Daten!AN9.. =ROUND(SQRT(AM^2+L4^2),6)"""
        return xl_round(math.sqrt(self._rx(idx) ** 2 + self.x_km ** 2), 6)

    @_safe
    def rx4(self) -> float:
        """Daten!AM4 (zeigt Tabellentext 'X' unverändert, Fehler erst bei Weiterverwendung)"""
        raw = self._r20(int(self.s_idx))
        return raw if isinstance(raw, str) and not raw.replace(".", "", 1).isdigit() else self._rx(int(self.s_idx))

    @_safe
    def r20_4(self) -> float:
        """Daten!AL4 (Alu 1,5 mm2 = 'X' -> #VALUE! bei Weiterverwendung)"""
        return num(self._r20(int(self.s_idx)))

    @_safe
    def z_outer(self) -> float:
        """Daten!AN4 =1/C12*C13*(IF(B4=1,AN5,AN26)/1000)"""
        return (1 / num(self.i.n_par)) * self.i.length * (self._zs(int(self.s_idx)) / 1000)

    @_safe
    def z_pe(self) -> float:
        """Daten!AR4 =LOOKUP(AP4,AP5:AP6,AR5:AR6); AR5=AN4; AR6 = reduzierter PE (AN der Zeile mit Querschnitt AQ)"""
        if self.i.pe_wahl == 1:
            return self.z_outer
        s_red = self.t["pe_reduziert"][self.mat][int(self.s_idx)]
        idx = self.t["querschnitte"].index(s_red)
        return (1 / num(self.i.n_par)) * self.i.length * (self._zs(idx) / 1000)

    @_safe
    def pe_text(self) -> str:
        """Daten!AO4 =LOOKUP(AP4,AP5:AP6,AO5:AO6)"""
        if self.i.pe_wahl == 1:
            return f"VOLL \n{text_num(self.s)}mm2"
        return f"REDUZIERT \n{text_num(self.t['pe_reduziert'][self.mat][int(self.s_idx)])}mm2"

    # ---- Fehlerschleife / Kurzschluss ----------------------------------------------------
    @_safe
    def z_g(self) -> float:
        """Daten!EJ7 =ROUND(AN4+AR4+C23,5)"""
        return xl_round(self.z_outer + self.z_pe + self.i.z_v, 5)

    @_safe
    def ik1(self) -> Any:
        """Daten!EL5 (EJ5 AC / EJ6 3~)"""
        if xl_eq(self.sys_name, "Drehstrom"):
            return xl_div(0.95 * self.i.u_n, math.sqrt(3) * self.z_g)
        if xl_eq(self.sys_name, "Wechselstrom"):
            return xl_div(0.95 * self.i.u_n, self.z_g)
        return "X"

    @_safe
    def ta_vorgabe(self) -> Any:
        """Daten!CD4 (=DK4)"""
        t = self.t["verteilung"]
        return lookup(self.i.verteilung, t["codes"], t["ta_vorgabe"])

    @_safe
    def ia_gg(self) -> Any:
        """Daten!DL4 =IF(DK4=5,DH4,IF(DK4=0.4,DI4,IF(DK4=0.2,DJ4,"X")))
        QUIRK: DH4 sucht in DG8:DG32 (nicht DG5) -> In<10 A gibt #N/A bei ta=5s."""
        g = self.t["gg_ausschaltstrom"]
        k = self.ta_vorgabe
        n = self.i.i_n
        if xl_eq(k, 5):
            return lookup(n, g["in"][3:], g["ta5"][3:])
        if xl_eq(k, 0.4):
            return lookup(n, g["in"], g["ta04"])
        if xl_eq(k, 0.2):
            return lookup(n, g["in"], g["ta02"])
        return "X"

    @_safe
    def ia(self) -> Any:
        """Daten!CG4/EJ8 Abschaltstrom Schutzorgan =LOOKUP(CF4,CF5:CF12,CG5:CG12)"""
        c, n = self.i.schutz, self.i.i_n
        dt4_x = not (self.i.verteilung > 2)           # Daten!DT4
        lss = self.t["lss"]["ia_faktor"]
        opts = {
            1: lambda: self.ia_gg,
            2: lambda: "X" if dt4_x else num(lss[0]) * n,
            3: lambda: "X" if dt4_x else num(lss[1]) * n,
            4: lambda: "X" if dt4_x else num(lss[2]) * n,
            5: lambda: 11.5 * n * 1.2,
            6: lambda: 8 * n * 1.2,
            7: lambda: 6 * n * 1.1,
            8: lambda: 4 * n * 1.1,
        }
        return opts[int(lookup(c, [1, 2, 3, 4, 5, 6, 7, 8], [1, 2, 3, 4, 5, 6, 7, 8]))]()

    def _zs_rule(self) -> dict[str, Any]:
        """Daten!EH9:EM10, EO9:ER9 (Zs x 1,6 / 2,5 x In <= U0); Text und U0 hängen nicht von Zg ab."""
        hi = self.i.u_n > 400
        f = 2.5 if hi else 1.6
        out: dict[str, Any] = {"text": "Zs x 2,5 x In  ≤U0" if hi else "Zs x 1,6 x In  ≤U0",
                               "u0": xl_round(self.i.u_n / math.sqrt(3), 1)}
        try:
            eh = xl_round(self.z_g * f * self.i.i_n, 1)
            out["value"] = eh
            out["status"] = "NOT OK" if eh > out["u0"] else "OK"
        except XlError as e:
            out["value"] = out["status"] = e
        return out

    # ---- Ausgabe wie Blatt 'Berechnung' -------------------------------------------------
    def schaltregel(self) -> dict[str, Any]:
        """Berechnung!H1:J3 - jede Zelle einzeln ausgewertet (Excel: Fehler bleibt in der eigenen Zelle)."""
        def cell(fn):
            try:
                return fn()
            except XlError as e:
                return e
        try:
            ia = self.ia
        except XlError as e:
            return {k: e for k in ("H1", "H2", "I2", "J1", "J2", "H3", "J3")}
        if xl_eq(ia, "X"):
            r = self._zs_rule()
            return {"H1": r["text"], "H2": r["value"], "I2": r["u0"], "J1": "", "J2": "", "H3": r["status"], "J3": ""}
        return {"H1": "Ik1p        ≥ Isd",
                "H2": cell(lambda: self.ik1),
                "I2": ia,
                "J1": "ta <",
                "J2": cell(lambda: f"{text_num(self.ta_vorgabe)} sec"),
                "H3": cell(lambda: "NOT OK" if xl_cmp(self.ik1, ia) < 0 else "OK"),
                "J3": "OK"}

    @_safe
    def nennstromregel(self) -> str:
        """Daten!EF4 (IB<=In und In<=Iz)"""
        ok1 = xl_cmp(self.i_b, self.i.i_n) <= 0
        ok2 = xl_cmp(self.i.i_n, self.i_z) <= 0
        return "NOT OK" if (not ok1) + (not ok2) > 0 else "OK"

    @_safe
    def i2_factor(self) -> float:
        """Daten!CJ4 =LOOKUP(CF4,CF5:CF9,CJ5:CJ9)  QUIRK: Bereich nur bis CF9 -> CF>=5 liefert CJ9"""
        g = self.t["gg_faktoren"]
        n = self.i.i_n
        cv = 0.0
        for lo, hi, v in zip(g["von"], g["bis"], g["i2"]):
            if not (n < lo or n > hi):
                cv += float(v)
        lss_i2 = self.t["lss"]["i2"]
        lsch_i2 = self.t["lsch"]["i2"][0]
        row = [cv, lss_i2[0], lss_i2[1], lss_i2[2], lsch_i2]
        return num(lookup(self.i.schutz, [1, 2, 3, 4, 5], row))

    def ausloeseregel(self) -> dict[str, Any]:
        """Berechnung!H24,I24,H25 - jede Zelle einzeln ausgewertet."""
        def cell(fn):
            try:
                return fn()
            except XlError as e:
                return e
        h24 = cell(lambda: self.i2_factor * self.i.i_n)
        i24 = cell(lambda: 1.45 * num(self.i_z))
        def h25():
            for v in (h24, i24):
                if isinstance(v, XlError):
                    raise v
            return "OK" if i24 >= h24 else "NOT OK"
        return {"H24": h24, "I24": i24, "H25": cell(h25)}

    # ---- Spannungsfall ---------------------------------------------------------------
    def _blind(self) -> float:
        c = self.i.cos_phi
        return num(self.rx4) * c + self.x_km * math.sin(math.acos(c))

    @_safe
    def du(self) -> Any:
        """Daten!AY4 -> Berechnung!I4 (relativer Spannungsfall). QUIRK: 3~ nutzt R20 (AL4), AC nutzt Rx (AM4)."""
        i = self.i
        base = self.i_b if i.du_basis == 2 else i.i_n
        sysn = lookup(i.system, [1, 2, 3], ["x", "AC", "3"])
        if sysn == "x":
            return "x"
        if sysn == "AC":
            return xl_div(2 * base * i.length * self._blind(), 1000 * i.u_n * i.n_par)
        return xl_div(math.sqrt(3) * base * i.length * self.r20_4, 1000 * i.u_n * i.n_par)

    @_safe
    def reserve_length(self) -> Any:
        """Daten!AW4 -> Berechnung!I13 (Reserve bis DUmax). QUIRK: Nenner nutzt immer IB (Berechnung!I9)."""
        i = self.i
        sysn = lookup(i.system, [1, 2, 3], ["x", "AC", "3"])
        if sysn == "x":
            return "x"
        k = 2 if sysn == "AC" else math.sqrt(3)
        return xl_div(1000 * i.u_n * i.n_par * (i.du_max - num(self.du)), k * self.i_b * self._blind())

    @_safe
    def du_status(self) -> str:
        """Berechnung!J4 =IF(I4<C4,"OK","NOT OK")  (Text 'x' > Zahl -> NOT OK)"""
        return "OK" if xl_cmp(self.du, self.i.du_max) < 0 else "NOT OK"

    @_safe
    def ta_max(self) -> float:
        """Daten!EH12 maximal zulässige Abschaltzeit (adiabatisch), k aus Tabelle Leitertemperatur"""
        t = self.t["leitertemperatur"]
        k = lookup(self.t_max, t["tmax"], t["k_cu"] if self.i.material == 1 else t["k_al"])
        return xl_round((num(k) * self.s / num(self.ik1)) ** 2, 2)


def _mul(*factors: Any) -> float:
    acc = num(factors[0])
    for f in factors[1:]:
        acc = acc * num(f)
    return acc


def evaluate(inp: CalcInput, tables: dict[str, Any] | None = None) -> dict[str, Any]:
    """Wertet alle Ausgabezellen aus; Fehler bleiben als XlError im Ergebnis (wie Excel)."""
    c = Calculation(inp, tables)

    def g(name: str) -> Any:
        try:
            return getattr(c, name)
        except XlError as e:
            return e
    out = {k: g(k) for k in ["s", "sys_name", "x_km", "letter", "t_max", "p_zu", "s_n", "i_b", "ir_table", "i_r", "f1", "f3",
                             "f4", "i_z", "f_total", "utilization", "t_cond", "t_cond_status", "rx4", "r20_4", "z_outer", "z_pe",
                             "pe_text", "z_g", "ik1", "ta_vorgabe", "ia", "nennstromregel", "i2_factor", "du", "reserve_length",
                             "du_status", "ta_max", "ia_gg"]}
    out["schaltregel"] = c.schaltregel()
    out["ausloeseregel"] = c.ausloeseregel()
    return out

