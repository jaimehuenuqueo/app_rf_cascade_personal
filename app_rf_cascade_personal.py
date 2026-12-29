"""
Simulador Personal de Cascada de RF (FER) - Versión 3.5 (+ Fórmulas + Exportar Esquemático SVG + Salida RF)
Autor: Jaime Huenuqueo Salazar
URL: https://apprfcascadepersonal-nf6niultcavodwtpnr2u7v.streamlit.app/
"""

import html as html_lib
import io
import json
import os
import re
import uuid
import numpy as np
import pandas as pd
import plotly.graph_objects as go
import qrcode
import streamlit as st
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

st.set_page_config(
    page_title="Simulador FER Personal V3.5 - Respuesta en Frecuencia",
    page_icon="📡",
    layout="wide",
)

APP_URL = "https://apprfcascadepersonal-nf6niultcavodwtpnr2u7v.streamlit.app/"
LIBRARY_FILE = "components_library.json"
CHAIN_FORMAT_VERSION = "1.0"
K_BOLTZMANN = 1.380649e-23  # J/K

COMPONENT_TYPES = [
    "LNA",
    "Amplificador Driver",
    "Downconverter",
    "UpConverter",
    "Antena",
    "Cable RF",
    "Atenuador",
    "Divisor 1:2",
    "Divisor 1:4",
    "Switch SPDT",
    "Switch SP3T",
    "Switch SP4T",
    "Diplexer",
    "Triplexer",
    "Filtro",
    "Diodo Limitador",
    "Diodo PIN",
    "Acoplador",
    "Otro Pasivo",
    "Otro Activo",
]

GENERIC_TEMPLATES = {
    "Cable Coaxial RF": {"type": "Cable RF", "pn": "RG-142", "manufacturer": "Genérico", "gain_db": -2.5, "nf_db": 2.5, "op1db_dbm": 45.0,
                         "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
    "Atenuador Fijo/Variable": {"type": "Atenuador", "pn": "PE4302", "manufacturer": "Pasternack", "gain_db": -6.0, "nf_db": 6.0,
                                "op1db_dbm": 35.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
    "Power Divider 1:2": {"type": "Divisor 1:2", "pn": "PE2000", "manufacturer": "Pasternack", "gain_db": -3.5, "nf_db": 3.5, "op1db_dbm": 40.0,
                          "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
    "Power Divider 1:4": {"type": "Divisor 1:4", "pn": "PE2002", "manufacturer": "Pasternack", "gain_db": -7.0, "nf_db": 7.0, "op1db_dbm": 40.0,
                          "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
    "Conmutador SPDT": {"type": "Switch SPDT", "pn": "PE42420", "manufacturer": "pSemi", "gain_db": -1.2, "nf_db": 1.2, "op1db_dbm": 30.0,
                        "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
    "Conmutador SP3T": {"type": "Switch SP3T", "pn": "HMC245A", "manufacturer": "Analog Devices", "gain_db": -1.6, "nf_db": 1.6, "op1db_dbm": 28.0,
                        "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
    "Conmutador SP4T": {"type": "Switch SP4T", "pn": "PE42441", "manufacturer": "pSemi", "gain_db": -2.0, "nf_db": 2.0, "op1db_dbm": 27.0,
                        "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
    "Diplexer (Multiplexor 2 Vías)": {"type": "Diplexer", "pn": "DPX-2000", "manufacturer": "Genérico", "gain_db": -1.5, "nf_db": 1.5,
                                      "op1db_dbm": 40.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
    "Triplexer (Multiplexor 3 Vías)": {"type": "Triplexer", "pn": "TPX-3000", "manufacturer": "Genérico", "gain_db": -2.2, "nf_db": 2.2,
                                       "op1db_dbm": 40.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
    "Filtro Preselector": {"type": "Filtro", "pn": "BPF-0218", "manufacturer": "Genérico", "gain_db": -2.0, "nf_db": 2.0, "op1db_dbm": 35.0,
                           "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
    "Diodo Limitador": {"type": "Diodo Limitador", "pn": "LM-0218", "manufacturer": "Genérico", "gain_db": -1.0, "nf_db": 1.0,
                        "op1db_dbm": 24.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 15.0},
    "Diodo PIN": {"type": "Diodo PIN", "pn": "MA4P7104F", "manufacturer": "MACOM", "gain_db": -1.2, "nf_db": 1.2,
                  "op1db_dbm": 33.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
    "Antena ESM (Espiral / Bocina)": {"type": "Antena", "pn": "ANT-ESM-01", "manufacturer": "Genérico", "gain_db": 6.0, "nf_db": 0.0,
                                      "op1db_dbm": 50.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
    "Amplificador LNA (GaN/GaAs)": {"type": "LNA", "pn": "CMD283C3", "manufacturer": "Qorvo", "gain_db": 20.0, "nf_db": 2.2,
                                    "op1db_dbm": 20.0, "oip3_dbm": 32.0, "oip2_dbm": 52.0, "opmax_dbm": 249.0},
    "Módulo Downconverter (Activo)": {"type": "Downconverter", "pn": "HMC7044-DC", "manufacturer": "Analog Devices", "gain_db": 12.0, "nf_db": 6.5,
                                      "op1db_dbm": 7.0, "oip3_dbm": 17.0, "oip2_dbm": 37.0, "opmax_dbm": 10.0},
    "Módulo UpConverter": {"type": "UpConverter", "pn": "HMC7044-UC", "manufacturer": "Analog Devices", "gain_db": 10.0, "nf_db": 7.0,
                           "op1db_dbm": 8.0, "oip3_dbm": 18.0, "oip2_dbm": 38.0, "opmax_dbm": 12.0},
}

PASSIVE_KEYWORDS = [
    "cable", "atenuador", "divisor", "divider", "filtro",
    "switch", "spdt", "sp3t", "sp4t", "diplexer", "triplexer",
    "diodo limitador", "diodo pin", "limitador", "acoplador", "otro pasivo",
]

FREQ_COLS = ["freq_ghz", "gain_db", "nf_db", "op1db_dbm", "oip3_dbm", "oip2_dbm", "opmax_dbm"]


def is_cable_rf(comp_type: str) -> bool:
    return comp_type.strip().lower() == "cable rf"


def is_passive_component(comp_type: str, comp_name: str = "") -> bool:
    target = f"{comp_type} {comp_name}".lower()
    return any(k in target for k in PASSIVE_KEYWORDS)


def db_to_lin(val_db):
    return 10.0 ** (val_db / 10.0)


def lin_to_db(val_lin):
    return 10.0 * np.log10(np.maximum(val_lin, 1e-20))


def dbm_to_mw(val_dbm):
    return 10.0 ** (val_dbm / 10.0)


def mw_to_dbm(val_mw):
    return 10.0 * np.log10(np.maximum(val_mw, 1e-20))


def compute_noise_power_density_dbm_mhz(temp_kelvin):
    p_noise_mw_per_hz = (K_BOLTZMANN * temp_kelvin) * 1e3
    return 10.0 * np.log10(np.maximum(p_noise_mw_per_hz, 1e-30)) + 60.0


def normalize_freq_table(item: dict) -> list:
    raw_table = item.get("freq_table")
    is_pas = is_passive_component(item.get("type", ""), item.get("name", ""))
    is_cbl = is_cable_rf(item.get("type", ""))
    length_m = max(float(item.get("length_m", 1.0)), 0.0)

    if isinstance(raw_table, list) and len(raw_table) > 0:
        cleaned = []
        for r in raw_table:
            try:
                f = float(r.get("freq_ghz", 3.0))
                if is_cbl:
                    if "il_db_per_m" in r and r.get("il_db_per_m") is not None and not (isinstance(r.get("il_db_per_m"), float) and np.isnan(r.get("il_db_per_m"))):
                        il = max(float(r.get("il_db_per_m")), 0.0)
                    else:
                        g_raw = abs(float(r.get("gain_db", item.get("gain_db", 0.0))))
                        il = g_raw / length_m if length_m > 0 else 0.0
                    total_loss = il * length_m
                    g = -total_loss
                    nf = total_loss
                    cleaned.append({
                        "freq_ghz": round(f, 6),
                        "il_db_per_m": round(il, 4),
                        "gain_db": round(g, 4),
                        "nf_db": round(nf, 4),
                        "op1db_dbm": round(float(r.get("op1db_dbm", item.get("op1db_dbm", 30.0))), 4),
                        "oip3_dbm": round(float(r.get("oip3_dbm", item.get("oip3_dbm", 249.0))), 4),
                        "oip2_dbm": round(float(r.get("oip2_dbm", item.get("oip2_dbm", 249.0))), 4),
                        "opmax_dbm": round(float(r.get("opmax_dbm", item.get("opmax_dbm", 249.0))), 4),
                    })
                else:
                    g = float(r.get("gain_db", item.get("gain_db", 0.0)))
                    if is_pas and g > 0:
                        g = -abs(g)
                    nf = abs(g) if is_pas else float(r.get("nf_db", item.get("nf_db", 0.0)))
                    cleaned.append({
                        "freq_ghz": round(f, 6),
                        "gain_db": round(g, 4),
                        "nf_db": round(max(nf, 0.0), 4),
                        "op1db_dbm": round(float(r.get("op1db_dbm", item.get("op1db_dbm", 30.0))), 4),
                        "oip3_dbm": round(float(r.get("oip3_dbm", item.get("oip3_dbm", 249.0))), 4),
                        "oip2_dbm": round(float(r.get("oip2_dbm", item.get("oip2_dbm", 249.0))), 4),
                        "opmax_dbm": round(float(r.get("opmax_dbm", item.get("opmax_dbm", 249.0))), 4),
                    })
            except Exception:
                continue
        if cleaned:
            cleaned.sort(key=lambda x: x["freq_ghz"])
            return cleaned

    g = float(item.get("gain_db", 0.0))
    if is_pas and g > 0:
        g = -abs(g)
    nf = abs(g) if is_pas else float(item.get("nf_db", 0.0))
    if is_cbl:
        il = abs(g) / length_m if length_m > 0 else 0.0
        total_loss = il * length_m
        return [{
            "freq_ghz": 3.0,
            "il_db_per_m": round(il, 4),
            "gain_db": round(-total_loss, 4),
            "nf_db": round(total_loss, 4),
            "op1db_dbm": round(float(item.get("op1db_dbm", 30.0)), 4),
            "oip3_dbm": round(float(item.get("oip3_dbm", 249.0)), 4),
            "oip2_dbm": round(float(item.get("oip2_dbm", 249.0)), 4),
            "opmax_dbm": round(float(item.get("opmax_dbm", 249.0)), 4),
        }]
    return [{
        "freq_ghz": 3.0,
        "gain_db": round(g, 4),
        "nf_db": round(max(nf, 0.0), 4),
        "op1db_dbm": round(float(item.get("op1db_dbm", 30.0)), 4),
        "oip3_dbm": round(float(item.get("oip3_dbm", 249.0)), 4),
        "oip2_dbm": round(float(item.get("oip2_dbm", 249.0)), 4),
        "opmax_dbm": round(float(item.get("opmax_dbm", 249.0)), 4),
    }]


def evaluate_component_at_freq(comp: dict, freq_ghz: float) -> dict:
    table = normalize_freq_table(comp)
    is_pas = is_passive_component(comp.get("type", ""), comp.get("name", ""))

    if len(table) == 1:
        row = table[0]
        g = -abs(row["gain_db"]) if is_pas and row["gain_db"] > 0 else row["gain_db"]
        nf = abs(g) if is_pas else row["nf_db"]
        return {
            "gain_db": g, "nf_db": nf,
            "op1db_dbm": row["op1db_dbm"], "oip3_dbm": row["oip3_dbm"],
            "oip2_dbm": row["oip2_dbm"], "opmax_dbm": row["opmax_dbm"],
            "interp_status": "Constante",
            "f_min": row["freq_ghz"], "f_max": row["freq_ghz"],
        }

    freqs = np.array([r["freq_ghz"] for r in table], dtype=float)
    f_min, f_max = float(freqs[0]), float(freqs[-1])

    exact_idx = np.where(np.isclose(freqs, freq_ghz, rtol=0.0, atol=1e-4))[0]
    if len(exact_idx) > 0:
        row = table[int(exact_idx[0])]
        g = -abs(row["gain_db"]) if is_pas and row["gain_db"] > 0 else row["gain_db"]
        nf = abs(g) if is_pas else row["nf_db"]
        return {
            "gain_db": g, "nf_db": nf,
            "op1db_dbm": row["op1db_dbm"], "oip3_dbm": row["oip3_dbm"],
            "oip2_dbm": row["oip2_dbm"], "opmax_dbm": row["opmax_dbm"],
            "interp_status": "Exacto",
            "f_min": f_min, "f_max": f_max,
        }

    if freq_ghz < f_min:
        row = table[0]
        g = -abs(row["gain_db"]) if is_pas and row["gain_db"] > 0 else row["gain_db"]
        nf = abs(g) if is_pas else row["nf_db"]
        return {
            "gain_db": g, "nf_db": nf,
            "op1db_dbm": row["op1db_dbm"], "oip3_dbm": row["oip3_dbm"],
            "oip2_dbm": row["oip2_dbm"], "opmax_dbm": row["opmax_dbm"],
            "interp_status": "Fuera de rango (bajo)",
            "f_min": f_min, "f_max": f_max,
        }
    if freq_ghz > f_max:
        row = table[-1]
        g = -abs(row["gain_db"]) if is_pas and row["gain_db"] > 0 else row["gain_db"]
        nf = abs(g) if is_pas else row["nf_db"]
        return {
            "gain_db": g, "nf_db": nf,
            "op1db_dbm": row["op1db_dbm"], "oip3_dbm": row["oip3_dbm"],
            "oip2_dbm": row["oip2_dbm"], "opmax_dbm": row["opmax_dbm"],
            "interp_status": "Fuera de rango (alto)",
            "f_min": f_min, "f_max": f_max,
        }

    def interp(col):
        vals = np.array([r[col] for r in table], dtype=float)
        return float(np.interp(freq_ghz, freqs, vals))

    g = interp("gain_db")
    if is_pas and g > 0:
        g = -abs(g)
    nf = abs(g) if is_pas else interp("nf_db")
    return {
        "gain_db": round(g, 4),
        "nf_db": round(max(nf, 0.0), 4),
        "op1db_dbm": round(interp("op1db_dbm"), 4),
        "oip3_dbm": round(interp("oip3_dbm"), 4),
        "oip2_dbm": round(interp("oip2_dbm"), 4),
        "opmax_dbm": round(interp("opmax_dbm"), 4),
        "interp_status": "Interpolado",
        "f_min": f_min, "f_max": f_max,
    }


def collect_chain_frequencies(stages: list) -> list:
    freq_set = set()
    for s in stages:
        for r in normalize_freq_table(s):
            freq_set.add(round(float(r["freq_ghz"]), 4))
    return sorted(freq_set) if freq_set else [3.0]


def parse_s2p_file(raw_bytes: bytes, comp_type: str, comp_name: str, defaults: dict) -> list:
    text = raw_bytes.decode("utf-8", errors="replace")
    freq_unit = "ghz"
    fmt = "db"
    rows = []

    for line in text.splitlines():
        s = line.strip()
        if not s or s.startswith("!"):
            continue
        if s.startswith("#"):
            tokens = s[1:].lower().split()
            for t in tokens:
                if t in ("hz", "khz", "mhz", "ghz"):
                    freq_unit = t
                elif t in ("db", "ma", "ri"):
                    fmt = t
            continue
        parts = s.split()
        if len(parts) < 9:
            continue
        try:
            f_val = float(parts[0])
            s21_a, s21_b = float(parts[3]), float(parts[4])
        except ValueError:
            continue

        scale = {"hz": 1e-9, "khz": 1e-6, "mhz": 1e-3, "ghz": 1.0}[freq_unit]
        f_ghz = f_val * scale

        if fmt == "db":
            gain_db = s21_a
        elif fmt == "ma":
            gain_db = 20.0 * np.log10(max(s21_a, 1e-20))
        else:
            mag = np.sqrt(s21_a ** 2 + s21_b ** 2)
            gain_db = 20.0 * np.log10(max(mag, 1e-20))

        is_pas = is_passive_component(comp_type, comp_name)
        if is_pas and gain_db > 0:
            gain_db = -abs(gain_db)
        nf_db = abs(gain_db) if is_pas else float(defaults.get("nf_db", 2.0))

        row = {
            "freq_ghz": round(f_ghz, 6),
            "gain_db": round(gain_db, 4),
            "nf_db": round(max(nf_db, 0.0), 4),
            "op1db_dbm": float(defaults.get("op1db_dbm", 45.0)),
            "oip3_dbm": float(defaults.get("oip3_dbm", 249.0)),
            "oip2_dbm": float(defaults.get("oip2_dbm", 249.0)),
            "opmax_dbm": float(defaults.get("opmax_dbm", 249.0)),
        }
        if is_cable_rf(comp_type):
            row["il_db_per_m"] = round(abs(gain_db), 4)
        rows.append(row)

    rows.sort(key=lambda x: x["freq_ghz"])
    return rows


def parse_freq_table_upload(uploaded_file, comp_type: str, comp_name: str, defaults: dict) -> list:
    name = uploaded_file.name.lower()
    raw = uploaded_file.getvalue()
    if name.endswith(".s2p"):
        rows = parse_s2p_file(raw, comp_type, comp_name, defaults)
        if not rows:
            raise ValueError("No se encontraron puntos válidos en el archivo .s2p")
        return rows

    if name.endswith((".xlsx", ".xls")):
        df = pd.read_excel(io.BytesIO(raw))
    else:
        text = raw.decode("utf-8-sig", errors="replace")
        first = text.splitlines()[0] if text.splitlines() else ""
        sep = ";" if first.count(";") >= first.count(",") else ","
        dec = "," if sep == ";" else "."
        df = pd.read_csv(io.StringIO(text), sep=sep, decimal=dec)

    col_map = {c.strip().lower(): c for c in df.columns}
    def get_col(candidates):
        for cand in candidates:
            if cand in col_map:
                return col_map[cand]
        return None

    c_f = get_col(["freq_ghz", "frecuencia (ghz)", "frecuencia", "freq", "ghz"])
    c_il = get_col(["il_db_per_m", "insertion loss (db/m)", "db/m"])
    c_g = get_col(["gain_db", "g [db]", "g (db)", "ganancia", "gain", "perdida", "s21"])
    c_nf = get_col(["nf_db", "nf [db]", "nf (db)", "nf", "figura de ruido"])
    c_op1 = get_col(["op1db_dbm", "op1db", "op1 [dbm]", "op1", "p1db"])
    c_oip3 = get_col(["oip3_dbm", "oip3 [dbm]", "oip3", "ip3"])
    c_oip2 = get_col(["oip2_dbm", "oip2 [dbm]", "oip2", "ip2"])
    c_opmax = get_col(["opmax_dbm", "opmax [dbm]", "opmax", "psat"])

    if not c_f or (not c_g and not c_il):
        raise ValueError("El archivo debe tener al menos columnas de frecuencia ('freq_ghz') y ganancia ('gain_db' o 'il_db_per_m').")

    is_pas = is_passive_component(comp_type, comp_name)
    is_cbl = is_cable_rf(comp_type)
    rows = []
    for _, r in df.iterrows():
        try:
            f = float(r[c_f])
            g = float(r[c_g]) if c_g and pd.notna(r[c_g]) else (-abs(float(r[c_il])) if c_il and pd.notna(r[c_il]) else 0.0)
            if is_pas and g > 0:
                g = -abs(g)
            nf = abs(g) if is_pas else (float(r[c_nf]) if c_nf and pd.notna(r[c_nf]) else float(defaults.get("nf_db", 2.0)))
            row = {
                "freq_ghz": round(f, 6),
                "gain_db": round(g, 4),
                "nf_db": round(max(nf, 0.0), 4),
                "op1db_dbm": float(r[c_op1]) if c_op1 and pd.notna(r[c_op1]) else float(defaults.get("op1db_dbm", 30.0)),
                "oip3_dbm": float(r[c_oip3]) if c_oip3 and pd.notna(r[c_oip3]) else float(defaults.get("oip3_dbm", 249.0)),
                "oip2_dbm": float(r[c_oip2]) if c_oip2 and pd.notna(r[c_oip2]) else float(defaults.get("oip2_dbm", 249.0)),
                "opmax_dbm": float(r[c_opmax]) if c_opmax and pd.notna(r[c_opmax]) else float(defaults.get("opmax_dbm", 249.0)),
            }
            if is_cbl:
                row["il_db_per_m"] = round(float(r[c_il]) if c_il and pd.notna(r[c_il]) else abs(g), 4)
            rows.append(row)
        except Exception:
            continue

    if not rows:
        raise ValueError("No se pudieron leer filas numéricas válidas.")
    rows.sort(key=lambda x: x["freq_ghz"])
    return rows


def load_library_from_disk() -> list:
    if os.path.exists(LIBRARY_FILE):
        try:
            with open(LIBRARY_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, list) and len(data) > 0:
                    for item in data:
                        if "manufacturer" not in item:
                            item["manufacturer"] = "N/A"
                        if is_cable_rf(item.get("type", "")) and "length_m" not in item:
                            item["length_m"] = 1.0
                        item["freq_table"] = normalize_freq_table(item)
                    return data
        except Exception:
            pass
    return [
        {
            "id": "lib_ant_esm", "name": "Antena Espiral ESM", "pn": "ANT-ESM-01", "manufacturer": "Genérico", "type": "Antena",
            "gain_db": 6.0, "nf_db": 0.0, "op1db_dbm": 50.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0,
            "freq_table": [
                {"freq_ghz": 2.0, "gain_db": 4.5, "nf_db": 0.0, "op1db_dbm": 50.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
                {"freq_ghz": 6.0, "gain_db": 6.0, "nf_db": 0.0, "op1db_dbm": 50.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
                {"freq_ghz": 12.0, "gain_db": 6.5, "nf_db": 0.0, "op1db_dbm": 50.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
                {"freq_ghz": 18.0, "gain_db": 5.5, "nf_db": 0.0, "op1db_dbm": 50.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
            ],
        },
        {
            "id": "lib_cable_iw2801", "name": "Cable RF IW2801", "pn": "IW2801", "manufacturer": "Insulated Wire", "type": "Cable RF",
            "length_m": 3.0,
            "gain_db": -1.5, "nf_db": 1.5, "op1db_dbm": 45.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0,
            "freq_table": [
                {"freq_ghz": 2.0, "il_db_per_m": 0.50, "gain_db": -1.50, "nf_db": 1.50, "op1db_dbm": 45.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
                {"freq_ghz": 10.0, "il_db_per_m": 1.20, "gain_db": -3.60, "nf_db": 3.60, "op1db_dbm": 45.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
            ],
        },
        {
            "id": "lib_lim_0218", "name": "Diodo Limitador", "pn": "LM-0218", "manufacturer": "Genérico", "type": "Diodo Limitador",
            "gain_db": -1.0, "nf_db": 1.0, "op1db_dbm": 24.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 15.0,
            "freq_table": [
                {"freq_ghz": 2.0, "gain_db": -0.7, "nf_db": 0.7, "op1db_dbm": 24.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 15.0},
                {"freq_ghz": 18.0, "gain_db": -1.4, "nf_db": 1.4, "op1db_dbm": 24.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 15.0},
            ],
        },
        {
            "id": "lib_lna_wla611", "name": "LNA WLA611", "pn": "WLA611", "manufacturer": "WanTcom", "type": "LNA",
            "gain_db": 20.0, "nf_db": 1.8, "op1db_dbm": 18.0, "oip3_dbm": 30.0, "oip2_dbm": 50.0, "opmax_dbm": 20.0,
            "freq_table": [
                {"freq_ghz": 2.0, "gain_db": 21.5, "nf_db": 1.5, "op1db_dbm": 19.0, "oip3_dbm": 31.0, "oip2_dbm": 51.0, "opmax_dbm": 21.0},
                {"freq_ghz": 6.0, "gain_db": 20.2, "nf_db": 1.8, "op1db_dbm": 18.0, "oip3_dbm": 30.0, "oip2_dbm": 50.0, "opmax_dbm": 20.0},
                {"freq_ghz": 12.0, "gain_db": 18.5, "nf_db": 2.2, "op1db_dbm": 17.0, "oip3_dbm": 29.0, "oip2_dbm": 49.0, "opmax_dbm": 19.0},
                {"freq_ghz": 18.0, "gain_db": 16.8, "nf_db": 2.7, "op1db_dbm": 15.5, "oip3_dbm": 27.5, "oip2_dbm": 47.5, "opmax_dbm": 18.0},
            ],
        },
    ]


def save_library_to_disk(library: list):
    try:
        with open(LIBRARY_FILE, "w", encoding="utf-8") as f:
            json.dump(library, f, indent=2, ensure_ascii=False)
    except Exception:
        pass


def make_stage_from_dict(item: dict) -> dict:
    ft = normalize_freq_table(item)
    first = ft[0]
    stg = {
        "id": str(uuid.uuid4())[:8],
        "lib_id": item.get("id"),
        "name": item["name"],
        "pn": item.get("pn", "N/A"),
        "manufacturer": item.get("manufacturer", "N/A"),
        "type": item["type"],
        "gain_db": float(first["gain_db"]),
        "nf_db": float(first["nf_db"]),
        "op1db_dbm": float(first["op1db_dbm"]),
        "oip3_dbm": float(first["oip3_dbm"]),
        "oip2_dbm": float(first["oip2_dbm"]),
        "opmax_dbm": float(first["opmax_dbm"]),
        "freq_table": [dict(r) for r in ft],
    }
    if is_cable_rf(item["type"]):
        stg["length_m"] = float(item.get("length_m", 1.0))
    return stg


def sync_stages_with_library_item(stages: list, updated_item: dict) -> int:
    """Actualiza todas las instancias en la cadena que referencien updated_item (por lib_id o PN)."""
    count = 0
    upd_id = updated_item.get("id")
    upd_pn = updated_item.get("pn")
    for stg in stages:
        matches_id = upd_id is not None and stg.get("lib_id") == upd_id
        matches_pn = stg.get("lib_id") is None and upd_pn and stg.get("pn") == upd_pn
        if matches_id or matches_pn:
            inst_len = stg.get("length_m", updated_item.get("length_m", 1.0))
            stg["lib_id"] = upd_id
            stg["name"] = updated_item["name"]
            stg["pn"] = updated_item.get("pn", "N/A")
            stg["manufacturer"] = updated_item.get("manufacturer", "N/A")
            stg["type"] = updated_item["type"]
            if is_cable_rf(updated_item["type"]):
                stg["length_m"] = float(inst_len)
                merged = {**updated_item, "length_m": float(inst_len)}
                stg["freq_table"] = normalize_freq_table(merged)
            else:
                stg.pop("length_m", None)
                stg["freq_table"] = normalize_freq_table(updated_item)
            first = stg["freq_table"][0]
            stg["gain_db"] = float(first["gain_db"])
            stg["nf_db"] = float(first["nf_db"])
            stg["op1db_dbm"] = float(first["op1db_dbm"])
            stg["oip3_dbm"] = float(first["oip3_dbm"])
            stg["oip2_dbm"] = float(first["oip2_dbm"])
            stg["opmax_dbm"] = float(first["opmax_dbm"])
            count += 1
    return count


def _component_signature(item: dict) -> str:
    ft = normalize_freq_table(item)
    payload = {
        "name": item.get("name"),
        "pn": item.get("pn"),
        "manufacturer": item.get("manufacturer", "N/A"),
        "type": item.get("type"),
        "freq_table": [
            {k: r.get(k) for k in ("freq_ghz", "il_db_per_m", "gain_db", "nf_db", "op1db_dbm", "oip3_dbm", "oip2_dbm", "opmax_dbm")}
            for r in ft
        ],
    }
    return json.dumps(payload, sort_keys=True)


def build_chain_json_bytes() -> bytes:
    payload = {
        "version": CHAIN_FORMAT_VERSION,
        "analysis_params": {
            "b_rf_mhz": float(st.session_state["b_rf_mhz_val"]),
            "f_calc_ghz": float(st.session_state["f_calc_val"]),
            "temp_kelvin": float(st.session_state["temp_kelvin_val"]),
            "b_video_mhz": float(st.session_state["b_video_val"]),
            "snr_min_db": float(st.session_state["snr_min_val"]),
            "pin_rf_dbm": float(st.session_state["pin_rf_val"]),
        },
        "view_settings": {
            "sync_freq_views": bool(st.session_state["sync_freq_views"]),
        },
        "stages": st.session_state.stages,
    }
    return json.dumps(payload, indent=2, ensure_ascii=False).encode("utf-8")


def validate_and_parse_chain_json(raw_bytes: bytes):
    try:
        data = json.loads(raw_bytes.decode("utf-8"))
    except Exception as e:
        raise ValueError(f"El archivo JSON está dañado o no es válido: {e}")

    if not isinstance(data, dict):
        raise ValueError("El archivo de cadena debe ser un objeto JSON.")
    if data.get("version") != CHAIN_FORMAT_VERSION:
        raise ValueError(
            f"Versión de formato incompatible: '{data.get('version')}' (se esperaba '{CHAIN_FORMAT_VERSION}')."
        )
    if "stages" not in data or not isinstance(data["stages"], list):
        raise ValueError("El archivo no contiene una lista válida de 'stages'.")
    if "analysis_params" not in data or not isinstance(data["analysis_params"], dict):
        raise ValueError("El archivo no contiene 'analysis_params'.")
    for idx, stg in enumerate(data["stages"]):
        if not isinstance(stg, dict) or "name" not in stg or "type" not in stg:
            raise ValueError(f"La etapa #{idx + 1} no tiene la estructura esperada ('name', 'type').")
    return data


def detect_library_conflicts(loaded_stages: list, library: list) -> list:
    lib_by_id = {it.get("id"): it for it in library if it.get("id")}
    lib_by_pn = {it.get("pn"): it for it in library if it.get("pn")}
    conflicts = []
    for idx, stg in enumerate(loaded_stages):
        lib_item = lib_by_id.get(stg.get("lib_id")) or lib_by_pn.get(stg.get("pn"))
        if lib_item:
            sig_file = _component_signature({**stg, "length_m": lib_item.get("length_m", stg.get("length_m", 1.0))})
            sig_lib = _component_signature(lib_item)
            if sig_file != sig_lib:
                conflicts.append((idx, stg, lib_item))
    return conflicts


def apply_loaded_chain(data: dict, use_library_version: bool):
    ap = data["analysis_params"]
    st.session_state["b_rf_mhz_val"] = float(ap.get("b_rf_mhz", 850.0))
    st.session_state["f_calc_val"] = float(ap.get("f_calc_ghz", 6.0))
    st.session_state["temp_kelvin_val"] = float(ap.get("temp_kelvin", 290.0))
    st.session_state["b_video_val"] = float(ap.get("b_video_mhz", 10.0))
    st.session_state["snr_min_val"] = float(ap.get("snr_min_db", 12.0))
    st.session_state["pin_rf_val"] = float(ap.get("pin_rf_dbm", -40.0))
    vs = data.get("view_settings", {})
    st.session_state["sync_freq_views"] = bool(vs.get("sync_freq_views", True))

    new_stages = [dict(s) for s in data["stages"]]
    for s in new_stages:
        if "manufacturer" not in s:
            s["manufacturer"] = "N/A"
        s["freq_table"] = normalize_freq_table(s)

    if use_library_version:
        lib_by_id = {it.get("id"): it for it in st.session_state.library if it.get("id")}
        lib_by_pn = {it.get("pn"): it for it in st.session_state.library if it.get("pn")}
        for s in new_stages:
            lib_item = lib_by_id.get(s.get("lib_id")) or lib_by_pn.get(s.get("pn"))
            if lib_item:
                sync_stages_with_library_item([s], lib_item)

    st.session_state.stages = new_stages
    st.session_state["chain_dirty"] = False
    st.session_state["pending_chain_data"] = None


def generate_qr_code_bytes(url: str):
    qr = qrcode.QRCode(version=1, error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=8, border=2)
    qr.add_data(url)
    qr.make(fit=True)
    img = qr.make_image(fill_color="#1A365D", back_color="#FFFFFF").convert("RGB")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf


def compute_cascade(stages, b_rf_mhz, b_video_mhz, snr_min_db, pin_rf_dbm, temp_kelvin, f_calc_ghz):
    if not stages:
        return pd.DataFrame(), {}

    n = len(stages)
    cum_gain_db = np.zeros(n)
    cum_nf_db = np.zeros(n)
    cum_iip3_dbm = np.zeros(n)
    cum_oip3_dbm = np.zeros(n)
    cum_iip2_dbm = np.zeros(n)
    cum_oip2_dbm = np.zeros(n)
    cum_ip1db_dbm = np.zeros(n)
    cum_op1db_dbm = np.zeros(n)

    sig_level_dbm = np.zeros(n)
    sig_real_dbm = np.zeros(n)
    noise_floor_dbm = np.zeros(n)
    snr_stage_db = np.zeros(n)
    snr_real_db = np.zeros(n)
    pmax_limited_dbm = np.zeros(n)
    mds_stage_dbm = np.zeros(n)
    tss_stage_dbm = np.zeros(n)
    is_saturated = [False] * n
    interp_statuses = []

    g_list, nf_list, op1_list, oip3_list, oip2_list, opmax_list = [], [], [], [], [], []
    calc_ip1_list = np.zeros(n)
    calc_iip3_list = np.zeros(n)
    calc_iip2_list = np.zeros(n)

    kt0_dbm_mhz = compute_noise_power_density_dbm_mhz(temp_kelvin)
    radicand = max(2.0 * b_rf_mhz * b_video_mhz - (b_video_mhz ** 2), 1e-6)
    tss_term = 10.0 * np.log10(max(2.5 * b_video_mhz + 4.0 * np.sqrt(radicand), 1e-6))

    g_lin_cum = 1.0
    f_lin_cum = 0.0
    inv_iip3_mw = 0.0
    inv_iip2_mw = 0.0
    inv_ip1db_mw = 0.0
    running_pmax_limited = 999.0
    current_sig_real = pin_rf_dbm

    for i, stg in enumerate(stages):
        ev = evaluate_component_at_freq(stg, f_calc_ghz)
        g_i_db = ev["gain_db"]
        nf_i_db = ev["nf_db"]
        op1_i_dbm = ev["op1db_dbm"]
        oip3_i_dbm = ev["oip3_dbm"]
        oip2_i_dbm = ev["oip2_dbm"]
        opmax_stage = ev["opmax_dbm"]
        interp_statuses.append(ev["interp_status"])

        g_list.append(g_i_db)
        nf_list.append(nf_i_db)
        op1_list.append(op1_i_dbm)
        oip3_list.append(oip3_i_dbm)
        oip2_list.append(oip2_i_dbm)
        opmax_list.append(opmax_stage)

        ip1db_i_dbm = op1_i_dbm - g_i_db
        iip3_i_dbm = oip3_i_dbm - g_i_db
        iip2_i_dbm = oip2_i_dbm - g_i_db

        calc_ip1_list[i] = ip1db_i_dbm
        calc_iip3_list[i] = iip3_i_dbm
        calc_iip2_list[i] = iip2_i_dbm

        g_i_lin = db_to_lin(g_i_db)
        f_i_lin = db_to_lin(nf_i_db)
        iip3_i_mw = dbm_to_mw(iip3_i_dbm)
        iip2_i_mw = dbm_to_mw(iip2_i_dbm)
        ip1db_i_mw = dbm_to_mw(ip1db_i_dbm)

        if i == 0:
            g_lin_cum = g_i_lin
            f_lin_cum = f_i_lin
            inv_iip3_mw = 1.0 / iip3_i_mw
            inv_iip2_mw = 1.0 / iip2_i_mw
            inv_ip1db_mw = 1.0 / ip1db_i_mw
        else:
            f_lin_cum += (f_i_lin - 1.0) / g_lin_cum
            inv_iip3_mw += g_lin_cum / iip3_i_mw
            inv_iip2_mw += (g_lin_cum ** 2) / iip2_i_mw
            inv_ip1db_mw += g_lin_cum / ip1db_i_mw
            g_lin_cum *= g_i_lin

        cum_gain_db[i] = lin_to_db(g_lin_cum)
        cum_nf_db[i] = lin_to_db(f_lin_cum)
        cum_iip3_dbm[i] = mw_to_dbm(1.0 / inv_iip3_mw)
        cum_oip3_dbm[i] = cum_iip3_dbm[i] + cum_gain_db[i]
        cum_iip2_dbm[i] = mw_to_dbm(1.0 / inv_iip2_mw)
        cum_oip2_dbm[i] = cum_iip2_dbm[i] + cum_gain_db[i]
        cum_ip1db_dbm[i] = mw_to_dbm(1.0 / inv_ip1db_mw)
        cum_op1db_dbm[i] = cum_ip1db_dbm[i] + cum_gain_db[i]

        sig_level_dbm[i] = pin_rf_dbm + cum_gain_db[i]
        p_out_unclipped = current_sig_real + g_i_db
        stage_ceiling = min(op1_i_dbm, opmax_stage) if opmax_stage < 200.0 else op1_i_dbm

        if p_out_unclipped >= stage_ceiling:
            is_saturated[i] = True
            current_sig_real = stage_ceiling
        else:
            current_sig_real = p_out_unclipped

        sig_real_dbm[i] = current_sig_real
        noise_floor_dbm[i] = kt0_dbm_mhz + 10.0 * np.log10(b_rf_mhz) + cum_nf_db[i] + cum_gain_db[i]
        snr_stage_db[i] = sig_level_dbm[i] - noise_floor_dbm[i]
        snr_real_db[i] = sig_real_dbm[i] - noise_floor_dbm[i]
        mds_stage_dbm[i] = kt0_dbm_mhz + 10.0 * np.log10(b_rf_mhz) + cum_nf_db[i] + snr_min_db
        tss_stage_dbm[i] = kt0_dbm_mhz + cum_nf_db[i] + tss_term

        if opmax_stage < 200.0:
            running_pmax_limited = min(running_pmax_limited + g_i_db, opmax_stage)
        else:
            running_pmax_limited = running_pmax_limited + g_i_db
        pmax_limited_dbm[i] = min(running_pmax_limited, cum_op1db_dbm[i])

    total_nf = cum_nf_db[-1]
    total_gain = cum_gain_db[-1]
    total_iip3 = cum_iip3_dbm[-1]
    total_oip3 = cum_oip3_dbm[-1]
    total_iip2 = cum_iip2_dbm[-1]
    total_oip2 = cum_oip2_dbm[-1]
    total_ip1db = cum_ip1db_dbm[-1]
    total_op1db = cum_op1db_dbm[-1]

    mds_rf_dbm = mds_stage_dbm[-1]
    tss_video_dbm = tss_stage_dbm[-1]
    sfdr_db = (2.0 / 3.0) * (total_iip3 - (kt0_dbm_mhz + 10.0 * np.log10(b_rf_mhz) + total_nf))
    idr_db = total_ip1db - mds_rf_dbm

    df_results = pd.DataFrame({
        "Etapa": [f"{i + 1}. {s['name']}" for i, s in enumerate(stages)],
        "Fabricante": [s.get("manufacturer", "N/A") for s in stages],
        "PN": [s.get("pn", "N/A") for s in stages],
        "Tipo": [s["type"] for s in stages],
        "Frecuencia (GHz)": [f_calc_ghz] * n,
        "Origen Dato": interp_statuses,
        "Temp (K)": [temp_kelvin] * n,
        "G [dB]": np.round(g_list, 2),
        "NF Etapa [dB]": np.round(nf_list, 2),
        "OP1 [dBm]": np.round(op1_list, 2),
        "OIP3 [dBm]": np.round(oip3_list, 2),
        "OIP2 [dBm]": np.round(oip2_list, 2),
        "OPmax [dBm]": np.round(opmax_list, 2),
        "IP1dB Entrada [dBm]": np.round(calc_ip1_list, 2),
        "IIP3 Entrada [dBm]": np.round(calc_iip3_list, 2),
        "IIP2 Entrada [dBm]": np.round(calc_iip2_list, 2),
        "Gain Acum [dB]": np.round(cum_gain_db, 2),
        "NF Acum Friis [dB]": np.round(cum_nf_db, 2),
        "OP1 Acum [dBm]": np.round(cum_op1db_dbm, 2),
        "OIP3 Acum [dBm]": np.round(cum_oip3_dbm, 2),
        "OIP2 Acum [dBm]": np.round(cum_oip2_dbm, 2),
        "Psig Lineal [dBm]": np.round(sig_level_dbm, 2),
        "Psig Real (Sat) [dBm]": np.round(sig_real_dbm, 2),
        "Pnoise [dBm]": np.round(noise_floor_dbm, 2),
        "SNR Lineal [dB]": np.round(snr_stage_db, 2),
        "SNR Real (Sat) [dB]": np.round(snr_real_db, 2),
        "MDS [dBm]": np.round(mds_stage_dbm, 2),
        "TSS [dBm]": np.round(tss_stage_dbm, 2),
        "PMaxLimited [dBm]": np.round(pmax_limited_dbm, 2),
        "Estado": ["⚠️ SATURADO" if sat else "✅ Lineal" for sat in is_saturated],
    })

    summary = {
        "total_gain_db": total_gain,
        "total_nf_db": total_nf,
        "total_ip1db_dbm": total_ip1db,
        "total_op1db_dbm": total_op1db,
        "total_iip3_dbm": total_iip3,
        "total_oip3_dbm": total_oip3,
        "total_iip2_dbm": total_iip2,
        "total_oip2_dbm": total_oip2,
        "mds_rf_dbm": mds_rf_dbm,
        "tss_video_dbm": tss_video_dbm,
        "sfdr_db": sfdr_db,
        "idr_db": idr_db,
        "sig_real_dbm": sig_real_dbm,
        "is_saturated": is_saturated,
        "interp_statuses": interp_statuses,
        "g_list": g_list,
        "nf_list": nf_list,
    }
    return df_results, summary


def frequency_selector_widget(label: str, key_prefix: str, avail_freqs: list, sync_enabled: bool) -> float:
    if sync_enabled:
        current = float(st.session_state["f_calc_val"])
    else:
        k_val = f"{key_prefix}_val"
        if k_val not in st.session_state:
            st.session_state[k_val] = float(st.session_state["f_calc_val"])
        current = float(st.session_state[k_val])

    options = [f"{f:.3f} GHz" for f in avail_freqs] + ["Valor personalizado..."]
    default_opt = f"{current:.3f} GHz" if f"{current:.3f} GHz" in options else "Valor personalizado..."

    c1, c2 = st.columns([2, 1.5])
    with c1:
        chosen = st.selectbox(
            f"{label}:",
            options=options,
            index=options.index(default_opt),
            key=f"{key_prefix}_sel_{'sync' if sync_enabled else 'ind'}",
        )
    with c2:
        if chosen == "Valor personalizado...":
            new_f = st.number_input(
                "Frec. libre (GHz)",
                min_value=0.001, max_value=300.0, value=current, step=0.5, format="%.3f",
                key=f"{key_prefix}_num_{'sync' if sync_enabled else 'ind'}",
            )
        else:
            new_f = float(chosen.replace(" GHz", ""))

    if sync_enabled:
        st.session_state["f_calc_val"] = float(new_f)
    else:
        st.session_state[f"{key_prefix}_val"] = float(new_f)
    return float(new_f)


def _get_rf_symbol_primitives(stype: str) -> str:
    """Primitivas SVG internas (sin tag <svg>) para reutilizar tanto en HTML como en la exportación SVG."""
    t = (stype or "").lower()
    stroke = "#90CDF4"
    accent = "#F6AD55"

    if "antena" in t:
        return (
            f'<line x1="26" y1="32" x2="26" y2="12" stroke="{stroke}" stroke-width="2.2"/>'
            f'<polygon points="16,4 36,4 26,18" fill="none" stroke="{stroke}" stroke-width="2.2"/>'
            f'<line x1="26" y1="22" x2="58" y2="22" stroke="{stroke}" stroke-width="2"/>'
        )
    if "lna" in t or "amplificador" in t or "driver" in t:
        return (
            f'<line x1="4" y1="18" x2="18" y2="18" stroke="{stroke}" stroke-width="2"/>'
            f'<polygon points="18,4 18,32 48,18" fill="rgba(49,130,206,0.22)" stroke="{stroke}" stroke-width="2.2"/>'
            f'<line x1="48" y1="18" x2="60" y2="18" stroke="{stroke}" stroke-width="2"/>'
        )
    if "converter" in t:
        return (
            f'<line x1="4" y1="16" x2="19" y2="16" stroke="{stroke}" stroke-width="2"/>'
            f'<circle cx="32" cy="16" r="12" fill="rgba(49,130,206,0.18)" stroke="{stroke}" stroke-width="2.2"/>'
            f'<line x1="23.5" y1="7.5" x2="40.5" y2="24.5" stroke="{accent}" stroke-width="2"/>'
            f'<line x1="40.5" y1="7.5" x2="23.5" y2="24.5" stroke="{accent}" stroke-width="2"/>'
            f'<line x1="44" y1="16" x2="60" y2="16" stroke="{stroke}" stroke-width="2"/>'
            f'<line x1="32" y1="28" x2="32" y2="35" stroke="{accent}" stroke-width="1.8"/>'
        )
    if "cable" in t:
        return (
            f'<path d="M 4 18 C 16 6, 26 30, 32 18 C 38 6, 48 30, 60 18" fill="none" stroke="{stroke}" stroke-width="2.4"/>'
            f'<circle cx="6" cy="18" r="2.5" fill="{accent}"/>'
            f'<circle cx="58" cy="18" r="2.5" fill="{accent}"/>'
        )
    if "atenuador" in t:
        return (
            f'<polyline points="4,18 14,18 18,9 24,27 30,9 36,27 42,9 46,18 60,18" fill="none" stroke="{stroke}" stroke-width="2.2" stroke-linejoin="round"/>'
        )
    if "filtro" in t:
        return (
            f'<rect x="10" y="3" width="44" height="30" rx="3" fill="rgba(49,130,206,0.12)" stroke="{stroke}" stroke-width="1.8"/>'
            f'<path d="M 16 11 Q 24 6, 32 11 T 48 11" fill="none" stroke="{stroke}" stroke-width="1.8"/>'
            f'<path d="M 16 18 Q 24 13, 32 18 T 48 18" fill="none" stroke="{accent}" stroke-width="2.0"/>'
            f'<path d="M 16 25 Q 24 20, 32 25 T 48 25" fill="none" stroke="{stroke}" stroke-width="1.8"/>'
            f'<line x1="27" y1="7" x2="37" y2="14" stroke="#FC8181" stroke-width="1.8"/>'
            f'<line x1="27" y1="21" x2="37" y2="28" stroke="#FC8181" stroke-width="1.8"/>'
        )
    if "switch" in t or "spdt" in t or "sp3t" in t or "sp4t" in t:
        return (
            f'<line x1="4" y1="18" x2="18" y2="18" stroke="{stroke}" stroke-width="2"/>'
            f'<circle cx="20" cy="18" r="2.8" fill="{accent}"/>'
            f'<line x1="22" y1="17" x2="43" y2="9" stroke="{accent}" stroke-width="2.2"/>'
            f'<circle cx="44" cy="9" r="2.5" fill="{stroke}"/>'
            f'<circle cx="44" cy="27" r="2.5" fill="{stroke}"/>'
            f'<line x1="46" y1="9" x2="60" y2="9" stroke="{stroke}" stroke-width="1.8"/>'
            f'<line x1="46" y1="27" x2="60" y2="27" stroke="{stroke}" stroke-width="1.8"/>'
        )
    if "divisor" in t or "divider" in t or "plexer" in t:
        return (
            f'<line x1="4" y1="18" x2="22" y2="18" stroke="{stroke}" stroke-width="2.2"/>'
            f'<line x1="22" y1="18" x2="40" y2="8" stroke="{stroke}" stroke-width="2"/>'
            f'<line x1="22" y1="18" x2="40" y2="28" stroke="{stroke}" stroke-width="2"/>'
            f'<line x1="40" y1="8" x2="60" y2="8" stroke="{stroke}" stroke-width="2"/>'
            f'<line x1="40" y1="28" x2="60" y2="28" stroke="{stroke}" stroke-width="2"/>'
            f'<circle cx="22" cy="18" r="2.5" fill="{accent}"/>'
        )
    if "limitador" in t or "diodo pin" in t or "diodo" in t:
        return (
            f'<line x1="4" y1="18" x2="22" y2="18" stroke="{stroke}" stroke-width="2"/>'
            f'<polygon points="22,8 22,28 40,18" fill="rgba(246,173,85,0.22)" stroke="{accent}" stroke-width="2.2"/>'
            f'<line x1="40" y1="8" x2="40" y2="28" stroke="{accent}" stroke-width="2.4"/>'
            f'<line x1="40" y1="18" x2="60" y2="18" stroke="{stroke}" stroke-width="2"/>'
        )
    if "acoplador" in t:
        return (
            f'<line x1="4" y1="13" x2="60" y2="13" stroke="{stroke}" stroke-width="2.2"/>'
            f'<path d="M 12 29 L 22 20 L 42 20 L 52 29" fill="none" stroke="{accent}" stroke-width="2"/>'
        )
    return (
        f'<line x1="4" y1="18" x2="14" y2="18" stroke="{stroke}" stroke-width="2"/>'
        f'<rect x="14" y="6" width="36" height="24" rx="4" fill="rgba(49,130,206,0.18)" stroke="{stroke}" stroke-width="2"/>'
        f'<line x1="50" y1="18" x2="60" y2="18" stroke="{stroke}" stroke-width="2"/>'
    )


def get_rf_symbol_svg(stype: str) -> str:
    """Devuelve un símbolo vectorial SVG compacto de ingeniería RF según el tipo de componente."""
    return (
        '<svg width="64" height="36" viewBox="0 0 64 36" xmlns="http://www.w3.org/2000/svg">'
        + _get_rf_symbol_primitives(stype)
        + '</svg>'
    )


def build_schematic_svg(stages, summary, f_calc_ghz, b_rf_mhz, temp_kelvin) -> bytes:
    """Genera un archivo vectorial SVG exportable con el esquemático completo de la cadena RF."""
    is_saturated = summary.get("is_saturated", [False] * len(stages))
    statuses = summary.get("interp_statuses", ["Constante"] * len(stages))
    g_list = summary.get("g_list", [s["gain_db"] for s in stages])
    nf_list = summary.get("nf_list", [s["nf_db"] for s in stages])

    card_w = 172
    card_h = 186
    gap = 28
    pad_x = 24
    pad_y = 24
    dest_w = 148
    n = len(stages)
    total_w = pad_x * 2 + n * (card_w + gap) + dest_w
    total_h = pad_y * 2 + card_h + 26

    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{total_w}" height="{total_h}" viewBox="0 0 {total_w} {total_h}" '
        f'style="font-family: Arial, Helvetica, sans-serif;">',
        f'<rect x="0" y="0" width="{total_w}" height="{total_h}" rx="10" fill="#1A202C" stroke="#2D3748" stroke-width="1.5"/>',
        f'<text x="{pad_x}" y="18" fill="#A0AEC0" font-size="11" font-weight="bold">'
        f'Esquemático de Cadena RF  |  f = {f_calc_ghz:.3f} GHz  |  B_RF = {b_rf_mhz:,.1f} MHz  |  T = {temp_kelvin:.1f} K'
        f'</text>',
    ]

    base_y = pad_y + 12
    for i, s in enumerate(stages):
        x = pad_x + i * (card_w + gap)
        cx = x + card_w / 2
        sat = is_saturated[i]
        bg = "#4A1515" if sat else "#1A365D"
        border = "#E53E3E" if sat else "#3182CE"
        badge = "SATURADO" if sat else "Lineal"
        bcolor = "#FEB2B2" if sat else "#9AE6B4"

        st_status = statuses[i]
        if st_status == "Interpolado":
            ib_bg, ib_fg, ib_txt = "#744210", "#FAF089", "INTERPOLADO"
        elif "Fuera de rango" in st_status:
            ib_bg, ib_fg, ib_txt = "#742A2A", "#FEB2B2", "FUERA RANGO"
        elif st_status == "Exacto":
            ib_bg, ib_fg, ib_txt = "#22543D", "#C6F6D5", "Exacto"
        else:
            ib_bg, ib_fg, ib_txt = "#2D3748", "#CBD5E0", "Constante"

        name_esc = html_lib.escape(str(s["name"]))[:22]
        mfg_val = str(s.get("manufacturer", "")).strip()
        mfg_esc = html_lib.escape(mfg_val)[:24] if mfg_val and mfg_val != "N/A" else ""
        pn_esc = html_lib.escape(str(s.get("pn", "N/A")))[:22]
        type_esc = html_lib.escape(str(s["type"]))[:22]

        parts.append(f'<rect x="{x}" y="{base_y}" width="{card_w}" height="{card_h}" rx="8" fill="{bg}" stroke="{border}" stroke-width="2"/>')
        parts.append(f'<text x="{cx}" y="{base_y + 16}" text-anchor="middle" fill="#A0AEC0" font-size="10" font-weight="bold">ETAPA {i + 1}</text>')
        parts.append(f'<g transform="translate({cx - 32}, {base_y + 22})">{_get_rf_symbol_primitives(s["type"])}</g>')
        parts.append(f'<text x="{cx}" y="{base_y + 74}" text-anchor="middle" fill="#FFFFFF" font-size="12" font-weight="bold">{name_esc}</text>')
        if mfg_esc:
            parts.append(f'<text x="{cx}" y="{base_y + 89}" text-anchor="middle" fill="#A0AEC0" font-size="9.5">{mfg_esc}</text>')
        parts.append(f'<text x="{cx}" y="{base_y + 104}" text-anchor="middle" fill="#F6AD55" font-size="10" font-weight="bold">PN: {pn_esc}</text>')
        parts.append(f'<rect x="{x + 12}" y="{base_y + 111}" width="{card_w - 24}" height="17" rx="4" fill="rgba(0,0,0,0.28)"/>')
        parts.append(f'<text x="{cx}" y="{base_y + 123}" text-anchor="middle" fill="#CBD5E0" font-size="9.5">{type_esc}</text>')
        parts.append(f'<text x="{cx}" y="{base_y + 142}" text-anchor="middle" fill="#90CDF4" font-size="10" font-family="monospace">G:{g_list[i]:+.2f}dB | NF:{nf_list[i]:.2f}dB</text>')
        parts.append(f'<text x="{cx}" y="{base_y + 157}" text-anchor="middle" fill="{bcolor}" font-size="10" font-weight="bold">{badge}</text>')
        parts.append(f'<rect x="{x + 28}" y="{base_y + 163}" width="{card_w - 56}" height="15" rx="4" fill="{ib_bg}"/>')
        parts.append(f'<text x="{cx}" y="{base_y + 174}" text-anchor="middle" fill="{ib_fg}" font-size="8.5" font-weight="bold">{ib_txt}</text>')

        # Flecha conectora
        ax1 = x + card_w + 4
        ay = base_y + card_h / 2
        parts.append(f'<polygon points="{ax1},{ay - 7} {ax1 + 18},{ay} {ax1},{ay + 7}" fill="#63B3ED"/>')

    # Bloque Salida RF
    dx = pad_x + n * (card_w + gap)
    dcx = dx + dest_w / 2
    parts.append(f'<rect x="{dx}" y="{base_y + 38}" width="{dest_w}" height="96" rx="8" fill="#2D3748" stroke="#4A5568" stroke-width="1.5"/>')
    parts.append(f'<text x="{dcx}" y="{base_y + 58}" text-anchor="middle" fill="#A0AEC0" font-size="10" font-weight="bold">DESTINO</text>')
    parts.append(f'<text x="{dcx}" y="{base_y + 79}" text-anchor="middle" fill="#FFFFFF" font-size="13" font-weight="bold">Salida RF</text>')
    parts.append(f'<text x="{dcx}" y="{base_y + 98}" text-anchor="middle" fill="#90CDF4" font-size="9.5">@{f_calc_ghz:.3f} GHz</text>')
    parts.append(f'<text x="{dcx}" y="{base_y + 112}" text-anchor="middle" fill="#90CDF4" font-size="9.5">B: {b_rf_mhz:,.0f} MHz</text>')
    parts.append(f'<text x="{dcx}" y="{base_y + 125}" text-anchor="middle" fill="#CBD5E0" font-size="9.5">T = {temp_kelvin:.1f} K</text>')

    parts.append('</svg>')
    return "\n".join(parts).encode("utf-8")


def render_block_diagram(stages, summary, f_calc_ghz, b_rf_mhz, temp_kelvin):
    if not stages:
        return
    is_saturated = summary.get("is_saturated", [False] * len(stages))
    statuses = summary.get("interp_statuses", ["Constante"] * len(stages))
    g_list = summary.get("g_list", [s["gain_db"] for s in stages])
    nf_list = summary.get("nf_list", [s["nf_db"] for s in stages])

    cards = []
    for i, s in enumerate(stages):
        sat = is_saturated[i]
        bg = "#4A1515" if sat else "#1A365D"
        border = "#E53E3E" if sat else "#3182CE"
        badge = "⚠️ SATURADO" if sat else "✅ Lineal"
        bcolor = "#FEB2B2" if sat else "#9AE6B4"

        st_status = statuses[i]
        if st_status == "Interpolado":
            interp_badge = "<div style='font-size:9px; background:#744210; color:#FAF089; border-radius:4px; padding:1px 4px; margin-top:3px;'>🔀 INTERPOLADO</div>"
        elif "Fuera de rango" in st_status:
            interp_badge = "<div style='font-size:9px; background:#742A2A; color:#FEB2B2; border-radius:4px; padding:1px 4px; margin-top:3px;'>⛔ FUERA RANGO</div>"
        elif st_status == "Exacto":
            interp_badge = "<div style='font-size:9px; background:#22543D; color:#C6F6D5; border-radius:4px; padding:1px 4px; margin-top:3px;'>● Exacto</div>"
        else:
            interp_badge = "<div style='font-size:9px; background:#2D3748; color:#CBD5E0; border-radius:4px; padding:1px 4px; margin-top:3px;'>═ Constante</div>"

        stype = s["type"]
        mfg_val = s.get("manufacturer", "").strip()
        mfg_str = f"<div style='font-size:9.5px; color:#A0AEC0;'>{mfg_val}</div>" if mfg_val and mfg_val != "N/A" else ""
        pn_str = f"<div style='font-size:10px; color:#F6AD55; font-weight:bold;'>PN: {s.get('pn', '')}</div>" if s.get("pn") else ""
        svg_sym = get_rf_symbol_svg(stype)

        cards.append(
            f'<div style="display:inline-block; vertical-align:top; background:{bg}; '
            f'border:2px solid {border}; border-radius:8px; padding:10px 12px; min-width:158px; '
            f'text-align:center; box-shadow:0 4px 6px rgba(0,0,0,0.3); margin:0 4px;">'
            f'<div style="font-size:10px; color:#A0AEC0; font-weight:bold; text-transform:uppercase;">ETAPA {i + 1}</div>'
            f'<div style="margin:4px 0;">{svg_sym}</div>'
            f'<div style="font-size:12.5px; color:#FFFFFF; font-weight:bold; margin:2px 0;">{s["name"]}</div>'
            f'{mfg_str}'
            f'{pn_str}'
            f'<div style="font-size:10px; color:#CBD5E0; background:rgba(0,0,0,0.25); padding:2px 4px; border-radius:4px; margin-bottom:4px;">{stype}</div>'
            f'<div style="font-size:11px; color:#90CDF4; font-family:monospace;">G:{g_list[i]:+.2f}dB | NF:{nf_list[i]:.2f}dB</div>'
            f'<div style="font-size:10px; font-weight:bold; color:{bcolor}; margin-top:4px;">{badge}</div>'
            f'{interp_badge}'
            f'</div>'
        )

    arrow = '<div style="display:inline-block; vertical-align:middle; color:#63B3ED; font-weight:bold; font-size:16px; margin:0 2px;">▶</div>'
    html = (
        '<div style="display:block; overflow-x:auto; white-space:nowrap; padding:15px; '
        'background:#1A202C; border-radius:10px; border:1px solid #2D3748; margin-bottom:20px;">'
        + arrow.join(cards)
        + arrow
        + '<div style="display:inline-block; vertical-align:top; background:#2D3748; border:1px solid #4A5568; '
        'border-radius:8px; padding:10px 14px; min-width:130px; text-align:center;">'
        '<div style="font-size:10px; color:#A0AEC0; font-weight:bold;">DESTINO</div>'
        '<div style="font-size:13px; color:#FFFFFF; font-weight:bold; margin-top:3px;">🎯 Salida RF</div>'
        f'<div style="font-size:10px; color:#90CDF4;">@{f_calc_ghz:.3f} GHz | B:{b_rf_mhz:,.0f} MHz</div>'
        f'<div style="font-size:10px; color:#CBD5E0;">T = {temp_kelvin:.1f} K</div>'
        '</div></div>'
    )
    st.markdown(html, unsafe_allow_html=True)


def build_enriched_csv(results_df: pd.DataFrame, op_params: dict, summary: dict) -> bytes:
    buf = io.StringIO()
    results_df.to_csv(buf, index=False, sep=";", decimal=",")
    buf.write("\n")
    df_params = pd.DataFrame([
        {"Parámetro de Operación": "Ancho de Banda RF (B_RF) [MHz]", "Valor": op_params["b_rf_mhz"]},
        {"Parámetro de Operación": "Frecuencia de Operación f_calc [GHz]", "Valor": op_params["f_calc_ghz"]},
        {"Parámetro de Operación": "Temperatura del Sistema T [K]", "Valor": op_params["temp_kelvin"]},
        {"Parámetro de Operación": "Ancho de Banda de Video (B_v) [MHz]", "Valor": op_params["b_video_mhz"]},
        {"Parámetro de Operación": "SNR Mínimo de Detección [dB]", "Valor": op_params["snr_min_db"]},
        {"Parámetro de Operación": "Potencia de Entrada Pin [dBm]", "Valor": op_params["pin_rf_dbm"]},
    ])
    df_params.to_csv(buf, index=False, sep=";", decimal=",")
    buf.write("\n")
    df_metrics = pd.DataFrame([
        {"Métrica Clave Global": "Ganancia Total de Cascada [dB]", "Valor": round(summary["total_gain_db"], 2)},
        {"Métrica Clave Global": "Figura de Ruido Friis Total [dB]", "Valor": round(summary["total_nf_db"], 2)},
        {"Métrica Clave Global": "IP1dB Acumulado Entrada [dBm]", "Valor": round(summary["total_ip1db_dbm"], 2)},
        {"Métrica Clave Global": "OP1dB Acumulado Salida [dBm]", "Valor": round(summary["total_op1db_dbm"], 2)},
        {"Métrica Clave Global": "OIP3 Acumulado Salida [dBm]", "Valor": round(summary["total_oip3_dbm"], 2)},
        {"Métrica Clave Global": "OIP2 Acumulado Salida [dBm]", "Valor": round(summary["total_oip2_dbm"], 2)},
        {"Métrica Clave Global": "Sensibilidad MDS (Canal RF) [dBm]", "Valor": round(summary["mds_rf_dbm"], 2)},
        {"Métrica Clave Global": "Sensibilidad Tangencial TSS (DLVA) [dBm]", "Valor": round(summary["tss_video_dbm"], 2)},
        {"Métrica Clave Global": "SFDR [dB]", "Valor": round(summary["sfdr_db"], 2)},
        {"Métrica Clave Global": "IDR [dB]", "Valor": round(summary["idr_db"], 2)},
    ])
    df_metrics.to_csv(buf, index=False, sep=";", decimal=",")
    return buf.getvalue().encode("utf-8-sig")


def build_excel_report(results_df: pd.DataFrame, op_params: dict, summary: dict) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Cascada y Métricas"
    header_fill = PatternFill(start_color="1A365D", end_color="1A365D", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    thin = Border(
        left=Side(style="thin", color="CBD5E0"), right=Side(style="thin", color="CBD5E0"),
        top=Side(style="thin", color="CBD5E0"), bottom=Side(style="thin", color="CBD5E0"),
    )
    cols = list(results_df.columns)
    for c_idx, name in enumerate(cols, start=1):
        cell = ws.cell(row=1, column=c_idx, value=name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin
    for r_idx, row in enumerate(results_df.itertuples(index=False), start=2):
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.border = thin
            if isinstance(val, (int, float)):
                cell.number_format = "0.00"
    out_buf = io.BytesIO()
    wb.save(out_buf)
    out_buf.seek(0)
    return out_buf.getvalue()


def init_session_state():
    if "library" not in st.session_state:
        st.session_state.library = load_library_from_disk()
    if "b_rf_mhz_val" not in st.session_state:
        st.session_state["b_rf_mhz_val"] = 850.0
    if "f_calc_val" not in st.session_state:
        st.session_state["f_calc_val"] = 6.0
    if "temp_kelvin_val" not in st.session_state:
        st.session_state["temp_kelvin_val"] = 290.0
    if "b_video_val" not in st.session_state:
        st.session_state["b_video_val"] = 10.0
    if "snr_min_val" not in st.session_state:
        st.session_state["snr_min_val"] = 12.0
    if "pin_rf_val" not in st.session_state:
        st.session_state["pin_rf_val"] = -40.0
    if "sync_freq_views" not in st.session_state:
        st.session_state["sync_freq_views"] = True
    if "chain_dirty" not in st.session_state:
        st.session_state["chain_dirty"] = False
    if "pending_chain_data" not in st.session_state:
        st.session_state["pending_chain_data"] = None
    if "stages" not in st.session_state:
        st.session_state.stages = [make_stage_from_dict(item) for item in st.session_state.library]


def add_avg_annotation(fig: go.Figure, entries: list, freq_min: float, freq_max: float):
    """
    Agrega una anotación discreta en el gráfico Plotly con el promedio aritmético (en dB/dBm)
    de cada curva graficada, excluyendo valores NaN.
    entries: lista de tuplas (etiqueta_curva, promedio, unidad, color_hex)
    """
    if not entries:
        return
    lines = [f"<b>Promedio ({freq_min:.3f}–{freq_max:.3f} GHz)</b>"]
    for label, avg_val, unit, color in entries:
        lines.append(
            f"<span style='color:{color};'>●</span> {label}: <b>{avg_val:.2f} {unit}</b>"
        )
    fig.add_annotation(
        xref="paper",
        yref="paper",
        x=0.01,
        y=0.98,
        xanchor="left",
        yanchor="top",
        align="left",
        text="<br>".join(lines),
        showarrow=False,
        font=dict(size=10, color="#E2E8F0"),
        bgcolor="rgba(20, 25, 35, 0.78)",
        bordercolor="rgba(148, 163, 184, 0.45)",
        borderwidth=1,
        borderpad=6,
    )


def render_formulas_tab():
    st.subheader("📐 Fórmulas Utilizadas en los Cálculos de Cascada RF")
    st.markdown("Resumen de las ecuaciones implementadas en `compute_cascade()`, `evaluate_component_at_freq()` y `normalize_freq_table()`.")

    with st.expander("1. Ganancia Acumulada y Figura de Ruido (Fórmula de Friis)", expanded=True):
        st.markdown("**Conversiones lineales:**")
        st.latex(r"G_i = 10^{G_{i,\text{dB}}/10}, \qquad F_i = 10^{\text{NF}_{i,\text{dB}}/10}")
        st.markdown("**Ganancia acumulada hasta la etapa $n$:**")
        st.latex(r"G_{\text{acum},n} = \prod_{i=1}^{n} G_i, \qquad G_{\text{acum},n\text{ [dB]}} = 10\log_{10}(G_{\text{acum},n})")
        st.markdown("**Factor de ruido acumulado (Friis):**")
        st.latex(r"F_{\text{acum},n} = F_1 + \sum_{i=2}^{n} \frac{F_i - 1}{\prod_{k=1}^{i-1} G_k}, \qquad \text{NF}_{\text{acum},n\text{ [dB]}} = 10\log_{10}(F_{\text{acum},n})")
        st.markdown("Para **componentes pasivos** (cables, atenuadores, filtros, switches, divisores, limitadores, etc.), se impone pérdida no positiva ($G_{i,\text{dB}} \le 0$) y $\text{NF}_{i,\text{dB}} = |G_{i,\text{dB}}|$.")

    with st.expander("2. Cable RF (Pérdida por Longitud)", expanded=False):
        st.latex(r"L_{\text{total [dB]}} = \text{IL}_{\text{dB/m}}(f) \cdot L_{\text{m}}")
        st.latex(r"G_{i,\text{dB}} = -L_{\text{total [dB]}}, \qquad \text{NF}_{i,\text{dB}} = L_{\text{total [dB]}}")

    with st.expander("3. Linealidad en Cascada (IP1dB, IIP3, IIP2 y sus equivalentes de salida)", expanded=False):
        st.markdown("A partir de los parámetros de salida de cada etapa (en dBm), se obtienen sus equivalentes de entrada y se convierten a miliwatts ($P_{\text{mW}} = 10^{P_{\text{dBm}}/10}$):")
        st.latex(r"\text{IP1dB}_i = \text{OP1dB}_i - G_{i,\text{dB}}, \qquad \text{IIP3}_i = \text{OIP3}_i - G_{i,\text{dB}}, \qquad \text{IIP2}_i = \text{OIP2}_i - G_{i,\text{dB}}")
        st.markdown("Cascada hasta la etapa $n$ (con $G_{\text{prev},i} = \prod_{k=1}^{i-1} G_k$, y $G_{\text{prev},1}=1$):")
        st.latex(r"\frac{1}{\text{IP1dB}_{\text{acum},n}} = \sum_{i=1}^{n} \frac{G_{\text{prev},i}}{\text{IP1dB}_i}")
        st.latex(r"\frac{1}{\text{IIP3}_{\text{acum},n}} = \sum_{i=1}^{n} \frac{G_{\text{prev},i}}{\text{IIP3}_i}")
        st.latex(r"\frac{1}{\text{IIP2}_{\text{acum},n}} = \sum_{i=1}^{n} \frac{G_{\text{prev},i}^{2}}{\text{IIP2}_i}")
        st.markdown("Equivalentes referidos a la salida:")
        st.latex(r"\text{OP1dB}_{\text{acum},n} = \text{IP1dB}_{\text{acum},n} + G_{\text{acum},n}, \qquad \text{OIP3}_{\text{acum},n} = \text{IIP3}_{\text{acum},n} + G_{\text{acum},n}, \qquad \text{OIP2}_{\text{acum},n} = \text{IIP2}_{\text{acum},n} + G_{\text{acum},n}")

    with st.expander("4. Piso de Ruido, Señal Real (Saturación), SNR y PMaxLimited", expanded=False):
        st.markdown("Densidad espectral de ruido térmico ($k_B = 1.380649 \times 10^{-23}\ \text{J/K}$):")
        st.latex(r"(k_B T)_{\text{dBm/MHz}} = 10\log_{10}(k_B \cdot T \cdot 10^3) + 60")
        st.markdown("Piso de ruido y señal lineal a la salida de la etapa $n$:")
        st.latex(r"P_{\text{noise},n} = (k_B T)_{\text{dBm/MHz}} + 10\log_{10}(B_{\text{RF [MHz]}}) + \text{NF}_{\text{acum},n} + G_{\text{acum},n}")
        st.latex(r"P_{\text{sig,lineal},n} = P_{\text{in}} + G_{\text{acum},n}, \qquad \text{SNR}_{\text{lineal},n} = P_{\text{sig,lineal},n} - P_{\text{noise},n}")
        st.markdown("Modelo de saturación por etapa:")
        st.latex(r"P_{\text{techo},i} = \begin{cases} \min(\text{OP1dB}_i, \text{OPmax}_i) & \text{si } \text{OPmax}_i < 200\ \text{dBm} \\ \text{OP1dB}_i & \text{en caso contrario} \end{cases}")
        st.latex(r"P_{\text{sig,real},i} = \min(P_{\text{sig,real},i-1} + G_{i,\text{dB}},\ P_{\text{techo},i}), \qquad \text{SNR}_{\text{real},i} = P_{\text{sig,real},i} - P_{\text{noise},i}")

    with st.expander("5. Sensibilidad (MDS, TSS), SFDR e IDR", expanded=False):
        st.markdown("**MDS (Minimum Detectable Signal — Canal RF):**")
        st.latex(r"\text{MDS}_n = (k_B T)_{\text{dBm/MHz}} + 10\log_{10}(B_{\text{RF [MHz]}}) + \text{NF}_{\text{acum},n} + \text{SNR}_{\min}")
        st.markdown("**TSS (Tangential Signal Sensitivity — DLVA / Detector de Video):**")
        st.latex(r"\text{TSS}_n = (k_B T)_{\text{dBm/MHz}} + \text{NF}_{\text{acum},n} + 10\log_{10}\!\left(2.5\,B_v + 4\sqrt{2\,B_{\text{RF}}\,B_v - B_v^2}\right)")
        st.markdown("**SFDR e IDR globales:**")
        st.latex(r"\text{SFDR} = \frac{2}{3}\left(\text{IIP3}_{\text{total}} - \left[(k_B T)_{\text{dBm/MHz}} + 10\log_{10}(B_{\text{RF}}) + \text{NF}_{\text{total}}\right]\right)")
        st.latex(r"\text{IDR} = \text{IP1dB}_{\text{total}} - \text{MDS}_{\text{RF}}")

    with st.expander("6. Interpolación en Frecuencia (sin extrapolación)", expanded=False):
        st.markdown(
            "Para cada componente con tabla de $m$ puntos ordenados por frecuencia $f_1 < f_2 < \dots < f_m$:\n"
            "- Si $m = 1$: se usa ese punto como **Constante**.\n"
            "- Si $|f - f_k| \le 10^{-4}\ \text{GHz}$: se usa el punto **Exacto**.\n"
            "- Si $f_1 < f < f_m$: **Interpolación lineal** entre los dos puntos adyacentes (`np.interp`).\n"
            "- Si $f < f_1$ o $f > f_m$: **sin extrapolación**, se mantiene el valor del borde más cercano y se marca como *Fuera de rango*."
        )


def main():
    init_session_state()

    st.title("📡 Simulador Personal de Cascada de RF (FER) v3.5")
    st.caption("Parámetros dependientes de la frecuencia + Fabricante + Símbolos SVG RF + Fórmulas | **Jaime Huenuqueo Salazar**")

    # --- BARRA LATERAL ---
    st.sidebar.header("💾 Guardar / Cargar Cadena")
    st.sidebar.download_button(
        label="💾 Guardar cadena (JSON)",
        data=build_chain_json_bytes(),
        file_name=f"cadena_rf_v{CHAIN_FORMAT_VERSION}.json",
        mime="application/json",
        use_container_width=True,
    )
    uploaded_chain = st.sidebar.file_uploader("Cargar cadena (.json):", type=["json"], key="upload_chain_json")
    if uploaded_chain is not None and st.sidebar.button("📂 Cargar cadena", use_container_width=True):
        try:
            parsed_data = validate_and_parse_chain_json(uploaded_chain.getvalue())
            st.session_state["pending_chain_data"] = parsed_data
            st.rerun()
        except Exception as e:
            st.sidebar.error(f"❌ No se pudo cargar la cadena: {e}")

    # Diálogo inline de confirmación (cambios sin guardar y/o conflictos con biblioteca)
    if st.session_state.get("pending_chain_data") is not None:
        pend = st.session_state["pending_chain_data"]
        conflicts = detect_library_conflicts(pend["stages"], st.session_state.library)
        with st.container(border=True):
            if st.session_state.get("chain_dirty", False):
                st.warning("⚠️ **Tienes cambios sin guardar en la cadena actual.** ¿Deseas reemplazarla?")
            if conflicts:
                conf_names = ", ".join(sorted({f"{stg['name']} ({stg.get('pn', 'N/A')})" for _, stg, _ in conflicts}))
                st.info(
                    f"🔄 **Diferencias con la biblioteca:** Los siguientes componentes en el archivo difieren de la biblioteca actual: **{conf_names}**. "
                    "Elige qué versión deseas usar."
                )
            cb1, cb2, cb3 = st.columns(3)
            if conflicts:
                if cb1.button("✅ Cargar usando biblioteca actual", type="primary", use_container_width=True):
                    apply_loaded_chain(pend, use_library_version=True)
                    st.rerun()
                if cb2.button("📄 Cargar versión del archivo", use_container_width=True):
                    apply_loaded_chain(pend, use_library_version=False)
                    st.rerun()
            else:
                if cb1.button("✅ Confirmar y reemplazar cadena", type="primary", use_container_width=True):
                    apply_loaded_chain(pend, use_library_version=False)
                    st.rerun()
            if cb3.button("✖️ Cancelar", use_container_width=True):
                st.session_state["pending_chain_data"] = None
                st.rerun()

    st.sidebar.markdown("---")
    st.sidebar.header("⚙️ Parámetros de Operación")
    b_rf_mhz = st.sidebar.number_input("Ancho de Banda RF, B_RF (MHz)", min_value=0.001, max_value=100000.0,
                                       value=float(st.session_state["b_rf_mhz_val"]), step=50.0, format="%.2f")
    st.session_state["b_rf_mhz_val"] = b_rf_mhz

    f_calc_global = st.sidebar.number_input("Frec. Operación Global (GHz)", min_value=0.001, max_value=300.0,
                                            value=float(st.session_state["f_calc_val"]), step=0.5, format="%.3f")
    st.session_state["f_calc_val"] = f_calc_global

    temp_kelvin = st.sidebar.number_input("Temperatura T (K)", min_value=1.0, max_value=1000.0,
                                          value=float(st.session_state["temp_kelvin_val"]), step=5.0)
    st.session_state["temp_kelvin_val"] = temp_kelvin
    b_video_mhz = st.sidebar.number_input("Ancho Banda Video, B_v (MHz)", min_value=0.01, max_value=1000.0,
                                          value=float(st.session_state["b_video_val"]), step=1.0)
    st.session_state["b_video_val"] = b_video_mhz
    snr_min_db = st.sidebar.number_input("SNR mínimo detección (dB)", min_value=0.0, max_value=40.0,
                                         value=float(st.session_state["snr_min_val"]), step=0.5)
    st.session_state["snr_min_val"] = snr_min_db
    pin_rf_dbm = st.sidebar.number_input("Potencia Entrada Pin (dBm)", min_value=-140.0, max_value=40.0,
                                         value=float(st.session_state["pin_rf_val"]), step=5.0)
    st.session_state["pin_rf_val"] = pin_rf_dbm

    st.sidebar.markdown("---")
    st.sidebar.header("➕ Añadir Etapa")
    add_mode = st.sidebar.radio("Origen:", ["📚 Desde Biblioteca", "🛠️ Genérica / Configurar"])

    if add_mode == "📚 Desde Biblioteca":
        if st.session_state.library:
            lib_labels = [
                f"{item['name']} | {item.get('manufacturer', 'N/A')} | PN: {item.get('pn', 'N/A')} ({len(normalize_freq_table(item))} pts)"
                for item in st.session_state.library
            ]
            sel_idx = st.sidebar.selectbox("Componente:", range(len(lib_labels)), format_func=lambda i: lib_labels[i])
            if st.sidebar.button("➕ Insertar en la Cadena", use_container_width=True, type="primary"):
                st.session_state.stages.append(make_stage_from_dict(st.session_state.library[sel_idx]))
                st.session_state["chain_dirty"] = True
                st.rerun()
        else:
            st.sidebar.info("Biblioteca vacía.")
    else:
        sel_tmpl = st.sidebar.selectbox("Plantilla:", list(GENERIC_TEMPLATES.keys()))
        t_vals = GENERIC_TEMPLATES[sel_tmpl]
        is_pas = is_passive_component(t_vals["type"], sel_tmpl)
        is_cbl = is_cable_rf(t_vals["type"])
        c_name = st.sidebar.text_input("Nombre:", value=sel_tmpl, key=f"gn_{sel_tmpl}")
        c_mfg = st.sidebar.text_input("Fabricante:", value=t_vals.get("manufacturer", "N/A"), key=f"gmfg_{sel_tmpl}")
        c_pn = st.sidebar.text_input("PN:", value=t_vals["pn"], key=f"gpn_{sel_tmpl}")
        if is_cbl:
            c_len = float(st.sidebar.number_input("Longitud (m):", min_value=0.0, value=1.0, step=0.5, key=f"glen_{sel_tmpl}"))
            c_il = float(st.sidebar.number_input("Insertion loss (dB/m):", min_value=0.0, value=abs(float(t_vals["gain_db"])), step=0.1, key=f"gil_{sel_tmpl}"))
            c_gain = -(c_il * c_len)
            c_nf = c_il * c_len
            st.sidebar.caption(f"Pérdida total: **{c_nf:.2f} dB** | G = **{c_gain:.2f} dB** | NF = **{c_nf:.2f} dB**")
        else:
            c_len = 1.0
            c_il = 0.0
            c_gain = float(st.sidebar.number_input("G (dB):", value=float(t_vals["gain_db"]), step=0.5, key=f"gg_{sel_tmpl}"))
            if is_pas and c_gain > 0:
                c_gain = -abs(c_gain)
            c_nf = abs(c_gain) if is_pas else float(st.sidebar.number_input("NF (dB):", value=float(t_vals["nf_db"]), min_value=0.0, step=0.1, key=f"gnf_{sel_tmpl}"))
        c_op1 = float(st.sidebar.number_input("OP1dB (dBm):", value=float(t_vals["op1db_dbm"]), step=1.0, key=f"gop1_{sel_tmpl}"))
        c_oip3 = float(st.sidebar.number_input("OIP3 (dBm):", value=float(t_vals["oip3_dbm"]), step=1.0, key=f"goip3_{sel_tmpl}"))
        c_oip2 = float(st.sidebar.number_input("OIP2 (dBm):", value=float(t_vals["oip2_dbm"]), step=1.0, key=f"goip2_{sel_tmpl}"))
        c_opmax = float(st.sidebar.number_input("OPmax (dBm):", value=float(t_vals["opmax_dbm"]), step=1.0, key=f"gopm_{sel_tmpl}"))

        ft_row = {"freq_ghz": f_calc_global, "gain_db": c_gain, "nf_db": c_nf,
                  "op1db_dbm": c_op1, "oip3_dbm": c_oip3, "oip2_dbm": c_oip2, "opmax_dbm": c_opmax}
        if is_cbl:
            ft_row["il_db_per_m"] = c_il

        payload = {
            "name": c_name.strip() or sel_tmpl,
            "manufacturer": c_mfg.strip() or "N/A",
            "pn": c_pn.strip() or "N/A",
            "type": t_vals["type"],
            "gain_db": c_gain, "nf_db": c_nf, "op1db_dbm": c_op1, "oip3_dbm": c_oip3, "oip2_dbm": c_oip2, "opmax_dbm": c_opmax,
            "freq_table": [ft_row],
        }
        if is_cbl:
            payload["length_m"] = c_len
        if st.sidebar.button("➕ Insertar en Cadena", use_container_width=True):
            st.session_state.stages.append(make_stage_from_dict(payload))
            st.session_state["chain_dirty"] = True
            st.rerun()
        if st.sidebar.button("💾 Guardar en Biblioteca e Insertar", use_container_width=True, type="primary"):
            lib_item = dict(payload)
            lib_item["id"] = f"lib_{str(uuid.uuid4())[:8]}"
            st.session_state.library.append(lib_item)
            save_library_to_disk(st.session_state.library)
            st.session_state.stages.append(make_stage_from_dict(lib_item))
            st.session_state["chain_dirty"] = True
            st.rerun()

    st.sidebar.markdown("---")
    try:
        st.sidebar.image(generate_qr_code_bytes(APP_URL), caption="QR Acceso Directo", use_container_width=True)
    except Exception:
        pass

    avail_freqs = collect_chain_frequencies(st.session_state.stages)

    # --- PESTAÑAS PRINCIPALES ---
    tab_sim, tab_fresp, tab_lib, tab_form = st.tabs([
        "📡 Simulador de Cascada",
        "📈 Respuesta en Frecuencia",
        "📚 Biblioteca de Componentes (Tablas por Frecuencia)",
        "📐 Fórmulas y Referencia",
    ])

    # ==========================================================
    # PESTAÑA 1: SIMULADOR DE CASCADA
    # ==========================================================
    with tab_sim:
        sync_views = st.toggle(
            "🔗 Sincronizar frecuencia entre Diagrama, Métricas Clave y Gráfica de Cascada",
            value=st.session_state["sync_freq_views"],
        )
        st.session_state["sync_freq_views"] = sync_views

        st.subheader("🧩 Diagrama Esquemático de la Cadena")
        f_diag = frequency_selector_widget("Frecuencia del Diagrama", "diag_f", avail_freqs, sync_views)
        df_diag, sum_diag = compute_cascade(st.session_state.stages, b_rf_mhz, b_video_mhz, snr_min_db, pin_rf_dbm, temp_kelvin, f_diag)
        if st.session_state.stages:
            oor = [
                f"{st.session_state.stages[i]['name']} ({st_s})"
                for i, st_s in enumerate(sum_diag["interp_statuses"]) if "Fuera de rango" in st_s
            ]
            if oor:
                st.warning(f"⚠️ **Sin extrapolación:** Las siguientes etapas están fuera de su rango de frecuencia en **{f_diag:.3f} GHz**: {', '.join(oor)}. Se usa el valor de borde más cercano.")
            render_block_diagram(st.session_state.stages, sum_diag, f_diag, b_rf_mhz, temp_kelvin)
            st.download_button(
                "🖼️ Exportar Esquemático de Cadena RF (SVG)",
                data=build_schematic_svg(st.session_state.stages, sum_diag, f_diag, b_rf_mhz, temp_kelvin),
                file_name=f"esquematico_cadena_rf_{f_diag:.3f}GHz.svg",
                mime="image/svg+xml",
            )

        with st.expander("🔀 Reordenar, eliminar o editar tabla de frecuencias de las etapas en la cadena"):
            for i in range(len(st.session_state.stages)):
                stg = st.session_state.stages[i]
                is_stg_cbl = is_cable_rf(stg["type"])
                ft = normalize_freq_table(stg)
                c1, c2, c3, c4 = st.columns([4, 1, 1, 1])
                c1.markdown(f"**E{i + 1}: {stg['name']}** (`{stg.get('manufacturer', 'N/A')}` | `{stg.get('pn', 'N/A')}`) — {stg['type']} | **{len(ft)} punto(s)**")
                if i > 0 and c2.button("⬆️", key=f"up_{stg['id']}"):
                    st.session_state.stages[i], st.session_state.stages[i - 1] = st.session_state.stages[i - 1], st.session_state.stages[i]
                    st.session_state["chain_dirty"] = True
                    st.rerun()
                if i < len(st.session_state.stages) - 1 and c3.button("⬇️", key=f"dn_{stg['id']}"):
                    st.session_state.stages[i], st.session_state.stages[i + 1] = st.session_state.stages[i + 1], st.session_state.stages[i]
                    st.session_state["chain_dirty"] = True
                    st.rerun()
                if c4.button("❌", key=f"rm_{stg['id']}"):
                    st.session_state.stages.pop(i)
                    st.session_state["chain_dirty"] = True
                    st.rerun()

                if is_stg_cbl:
                    new_len = st.number_input(
                        f"Longitud (m) — E{i + 1} {stg['name']}",
                        min_value=0.0,
                        value=float(stg.get("length_m", 1.0)),
                        step=0.5,
                        key=f"stg_len_{stg['id']}",
                    )
                    if new_len != float(stg.get("length_m", 1.0)):
                        stg["length_m"] = float(new_len)
                        stg["freq_table"] = normalize_freq_table(stg)
                        st.session_state["chain_dirty"] = True
                        st.rerun()

                col_cfg = {
                    "freq_ghz": st.column_config.NumberColumn("Frec (GHz)", format="%.3f"),
                    "gain_db": st.column_config.NumberColumn("G (dB)", format="%.2f", disabled=is_stg_cbl),
                    "nf_db": st.column_config.NumberColumn("NF (dB)", format="%.2f", disabled=is_stg_cbl),
                    "op1db_dbm": st.column_config.NumberColumn("OP1dB (dBm)", format="%.2f"),
                    "oip3_dbm": st.column_config.NumberColumn("OIP3 (dBm)", format="%.2f"),
                    "oip2_dbm": st.column_config.NumberColumn("OIP2 (dBm)", format="%.2f"),
                    "opmax_dbm": st.column_config.NumberColumn("OPmax (dBm)", format="%.2f"),
                }
                if is_stg_cbl:
                    col_cfg["il_db_per_m"] = st.column_config.NumberColumn("Insertion loss (dB/m)", min_value=0.0, format="%.3f")

                edited_df = st.data_editor(
                    pd.DataFrame(ft),
                    num_rows="dynamic",
                    use_container_width=True,
                    key=f"stg_ft_{stg['id']}",
                    column_config=col_cfg,
                )
                if st.button(f"💾 Aplicar tabla a E{i + 1}", key=f"save_stg_ft_{stg['id']}"):
                    req_cols = ["freq_ghz", "il_db_per_m"] if is_stg_cbl else ["freq_ghz", "gain_db"]
                    rows = edited_df.dropna(subset=req_cols).to_dict("records")
                    stg["freq_table"] = normalize_freq_table({**stg, "freq_table": rows})
                    st.session_state["chain_dirty"] = True
                    st.success(f"Tabla de E{i + 1} actualizada.")
                    st.rerun()

        if not st.session_state.stages:
            st.info("La cadena está vacía.")
        else:
            st.markdown("---")
            st.subheader("📌 Métricas Clave")
            f_met = frequency_selector_widget("Frecuencia para Métricas Clave", "met_f", avail_freqs, sync_views)
            df_met, sum_met = compute_cascade(st.session_state.stages, b_rf_mhz, b_video_mhz, snr_min_db, pin_rf_dbm, temp_kelvin, f_met)

            m1, m2, m3, m4, m5 = st.columns(5)
            m1.metric("Frecuencia", f"{f_met:.3f} GHz")
            m2.metric("Ganancia Total", f"{sum_met['total_gain_db']:.2f} dB")
            m3.metric("NF Friis Total", f"{sum_met['total_nf_db']:.2f} dB")
            m4.metric("MDS (RF)", f"{sum_met['mds_rf_dbm']:.1f} dBm")
            m5.metric("TSS (DLVA)", f"{sum_met['tss_video_dbm']:.1f} dBm")

            m6, m7, m8, m9, m10 = st.columns(5)
            m6.metric("IP1dB Acum", f"{sum_met['total_ip1db_dbm']:.1f} dBm")
            m7.metric("OP1dB Salida", f"{sum_met['total_op1db_dbm']:.1f} dBm")
            m8.metric("OIP3 Salida", f"{sum_met['total_oip3_dbm']:.1f} dBm")
            m9.metric("SFDR", f"{sum_met['sfdr_db']:.1f} dB")
            m10.metric("IDR", f"{sum_met['idr_db']:.1f} dB")

            st.markdown("---")
            st.subheader("📈 Gráfica de Cascada")
            f_plt = frequency_selector_widget("Frecuencia para Gráfica de Cascada", "plt_f", avail_freqs, sync_views)
            df_plt, sum_plt = compute_cascade(st.session_state.stages, b_rf_mhz, b_video_mhz, snr_min_db, pin_rf_dbm, temp_kelvin, f_plt)

            param_options = {
                "Psig": ("Psig Lineal [dBm]", "Nivel de Señal (dBm)", "#29B6F6"),
                "Psig Real (Sat)": ("Psig Real (Sat) [dBm]", "Señal Real Saturada (dBm)", "#00E676"),
                "NF Friis": ("NF Acum Friis [dB]", "NF Acumulada Friis (dB)", "#FF5252"),
                "Gain": ("Gain Acum [dB]", "Ganancia Acumulada (dB)", "#00E676"),
                "SNR": ("SNR Lineal [dB]", "SNR (dB)", "#FFD600"),
                "OIP3": ("OIP3 Acum [dBm]", "OIP3 Acumulado (dBm)", "#AB47BC"),
                "OIP2": ("OIP2 Acum [dBm]", "OIP2 Acumulado (dBm)", "#E040FB"),
                "Pnoise": ("Pnoise [dBm]", "Piso de Ruido (dBm)", "#90A4AE"),
            }
            sel_p = st.selectbox("Parámetro a graficar:", list(param_options.keys()), index=0)
            col_name, y_lbl, clr = param_options[sel_p]
            xs = [f"E{i + 1}: {s['name']}" for i, s in enumerate(st.session_state.stages)]
            ys = df_plt[col_name].values

            fig = go.Figure()
            fig.add_trace(go.Scatter(x=xs, y=ys, mode="lines+markers+text", name=sel_p,
                                     text=[f"{v:.1f}" for v in ys], textposition="top center",
                                     line=dict(color=clr, width=3), marker=dict(size=10)))
            if sel_p == "Psig":
                fig.add_trace(go.Scatter(x=xs, y=df_plt["Psig Real (Sat) [dBm]"], mode="lines+markers",
                                         name="Psig Real (Sat)", line=dict(color="#00E676", width=3)))
                fig.add_trace(go.Scatter(x=xs, y=df_plt["OP1 Acum [dBm]"], mode="lines+markers",
                                         name="OP1dB Acum", line=dict(color="#FF9800", dash="dash")))
            fig.update_layout(title=f"{y_lbl} @ {f_plt:.3f} GHz", template="plotly_dark", height=460, hovermode="x unified")
            st.plotly_chart(fig, use_container_width=True)

            st.dataframe(df_plt, use_container_width=True)
            op_params = {
                "b_rf_mhz": b_rf_mhz, "f_calc_ghz": f_plt, "temp_kelvin": temp_kelvin,
                "b_video_mhz": b_video_mhz, "snr_min_db": snr_min_db, "pin_rf_dbm": pin_rf_dbm,
            }
            ce1, ce2 = st.columns(2)
            ce1.download_button("📥 Exportar CSV", build_enriched_csv(df_plt, op_params, sum_plt),
                                f"cascada_fer_{f_plt:.3f}GHz.csv", "text/csv", use_container_width=True)
            ce2.download_button("📊 Exportar Excel (.xlsx)", build_excel_report(df_plt, op_params, sum_plt),
                                f"cascada_fer_{f_plt:.3f}GHz.xlsx",
                                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

    # ==========================================================
    # PESTAÑA 2: RESPUESTA EN FRECUENCIA
    # ==========================================================
    with tab_fresp:
        st.subheader("📈 Respuesta en Frecuencia de la Cadena RF")
        if not st.session_state.stages:
            st.info("Agrega al menos una etapa a la cadena para ver su respuesta en frecuencia.")
        else:
            metric_map = {
                "Ganancia Acumulada [dB]": "Gain Acum [dB]",
                "NF Acumulada Friis [dB]": "NF Acum Friis [dB]",
                "Psig Lineal [dBm]": "Psig Lineal [dBm]",
                "Psig Real (Sat) [dBm]": "Psig Real (Sat) [dBm]",
                "SNR Lineal [dB]": "SNR Lineal [dB]",
                "SNR Real (Sat) [dB]": "SNR Real (Sat) [dB]",
                "OIP3 Acum [dBm]": "OIP3 Acum [dBm]",
                "OIP2 Acum [dBm]": "OIP2 Acum [dBm]",
                "OP1 Acum [dBm]": "OP1 Acum [dBm]",
                "Pnoise [dBm]": "Pnoise [dBm]",
                "PMaxLimited [dBm]": "PMaxLimited [dBm]",
            }
            stage_labels = [f"E{i + 1}: {s['name']}" for i, s in enumerate(st.session_state.stages)]

            rc1, rc2, rc3 = st.columns([2, 2, 1])
            sel_metrics = rc1.multiselect(
                "1. Métrica(s) a graficar:",
                options=list(metric_map.keys()),
                default=["Ganancia Acumulada [dB]", "NF Acumulada Friis [dB]"],
            )
            sel_stages = rc2.multiselect(
                "2. Etapa(s) de interés:",
                options=stage_labels,
                default=[stage_labels[-1]],
            )
            show_markers = rc3.checkbox("Mostrar valores", value=True)

            if sel_metrics and sel_stages:
                records = []
                sens_records = []
                for f in avail_freqs:
                    df_f, _ = compute_cascade(st.session_state.stages, b_rf_mhz, b_video_mhz, snr_min_db, pin_rf_dbm, temp_kelvin, f)
                    for stg_lbl in sel_stages:
                        idx = stage_labels.index(stg_lbl)
                        row = df_f.iloc[idx]
                        rec = {"Frecuencia [GHz]": f, "Etapa": stg_lbl, "Origen Dato": row["Origen Dato"]}
                        for m_lbl in sel_metrics:
                            rec[m_lbl] = row[metric_map[m_lbl]]
                        records.append(rec)
                        sens_records.append({
                            "Frecuencia [GHz]": f,
                            "Etapa": stg_lbl,
                            "MDS (RF) [dBm]": row["MDS [dBm]"],
                            "TSS (DLVA) [dBm]": row["TSS [dBm]"],
                        })

                df_resp = pd.DataFrame(records)
                palette = [
                    "#29B6F6", "#00E676", "#FF5252", "#FFD600",
                    "#AB47BC", "#FF9800", "#26C6DA", "#E040FB",
                    "#9CCC65", "#FFA726",
                ]
                f_min_plot = float(df_resp["Frecuencia [GHz]"].min())
                f_max_plot = float(df_resp["Frecuencia [GHz]"].max())

                fig_f = go.Figure()
                avg_entries_resp = []
                color_idx = 0
                for stg_lbl in sel_stages:
                    sub = df_resp[df_resp["Etapa"] == stg_lbl]
                    for m_lbl in sel_metrics:
                        clr = palette[color_idx % len(palette)]
                        color_idx += 1
                        curve_name = f"{m_lbl} — {stg_lbl}"
                        mode = "lines+markers+text" if show_markers else "lines+markers"
                        fig_f.add_trace(go.Scatter(
                            x=sub["Frecuencia [GHz]"],
                            y=sub[m_lbl],
                            mode=mode,
                            name=curve_name,
                            text=[f"{v:.2f}" for v in sub[m_lbl]] if show_markers else None,
                            textposition="top center",
                            marker=dict(size=9, color=clr),
                            line=dict(width=2.5, color=clr),
                        ))
                        vals_clean = pd.to_numeric(sub[m_lbl], errors="coerce").dropna()
                        if len(vals_clean) > 0:
                            unit = "dBm" if "dBm" in m_lbl else "dB"
                            avg_entries_resp.append((curve_name, float(vals_clean.mean()), unit, clr))

                add_avg_annotation(fig_f, avg_entries_resp, f_min_plot, f_max_plot)
                fig_f.update_layout(
                    title="Evolución en Frecuencia de la Cadena RF",
                    xaxis_title="Frecuencia (GHz)",
                    yaxis_title="Valor de la Métrica",
                    template="plotly_dark",
                    hovermode="x unified",
                    height=520,
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                )

                st.plotly_chart(fig_f, use_container_width=True)

                # --- GRÁFICO DE SENSIBILIDAD ---
                st.markdown("---")
                st.subheader("🎯 Sensibilidad del Receptor vs. Frecuencia")
                df_sens = pd.DataFrame(sens_records)
                fig_sens = go.Figure()
                avg_entries_sens = []
                s_color_idx = 0
                for stg_lbl in sel_stages:
                    sub_s = df_sens[df_sens["Etapa"] == stg_lbl]
                    mode = "lines+markers+text" if show_markers else "lines+markers"

                    clr_mds = palette[s_color_idx % len(palette)]
                    s_color_idx += 1
                    name_mds = f"MDS (RF) — {stg_lbl}"
                    fig_sens.add_trace(go.Scatter(
                        x=sub_s["Frecuencia [GHz]"],
                        y=sub_s["MDS (RF) [dBm]"],
                        mode=mode,
                        name=name_mds,
                        text=[f"{v:.1f}" for v in sub_s["MDS (RF) [dBm]"]] if show_markers else None,
                        textposition="top center",
                        marker=dict(size=9, color=clr_mds),
                        line=dict(width=2.5, color=clr_mds),
                    ))
                    mds_clean = pd.to_numeric(sub_s["MDS (RF) [dBm]"], errors="coerce").dropna()
                    if len(mds_clean) > 0:
                        avg_entries_sens.append((name_mds, float(mds_clean.mean()), "dBm", clr_mds))

                    clr_tss = palette[s_color_idx % len(palette)]
                    s_color_idx += 1
                    name_tss = f"TSS (DLVA) — {stg_lbl}"
                    fig_sens.add_trace(go.Scatter(
                        x=sub_s["Frecuencia [GHz]"],
                        y=sub_s["TSS (DLVA) [dBm]"],
                        mode=mode,
                        name=name_tss,
                        text=[f"{v:.1f}" for v in sub_s["TSS (DLVA) [dBm]"]] if show_markers else None,
                        textposition="bottom center",
                        marker=dict(size=8, symbol="diamond", color=clr_tss),
                        line=dict(width=2.0, dash="dash", color=clr_tss),
                    ))
                    tss_clean = pd.to_numeric(sub_s["TSS (DLVA) [dBm]"], errors="coerce").dropna()
                    if len(tss_clean) > 0:
                        avg_entries_sens.append((name_tss, float(tss_clean.mean()), "dBm", clr_tss))

                add_avg_annotation(fig_sens, avg_entries_sens, f_min_plot, f_max_plot)
                fig_sens.update_layout(
                    title=f"Sensibilidad del Receptor (B_RF={b_rf_mhz:,.1f} MHz | B_v={b_video_mhz:,.1f} MHz | SNR_min={snr_min_db:.1f} dB | T={temp_kelvin:.1f} K)",
                    xaxis_title="Frecuencia (GHz)",
                    yaxis_title="Sensibilidad (dBm)",
                    template="plotly_dark",
                    hovermode="x unified",
                    height=460,
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                )

                st.plotly_chart(fig_sens, use_container_width=True)

                df_export = df_resp.merge(df_sens, on=["Frecuencia [GHz]", "Etapa"], how="left")
                st.dataframe(df_export, use_container_width=True)

                ec1, ec2, ec3 = st.columns(3)
                ec1.download_button(
                    "📥 Exportar Respuesta en Frecuencia (CSV)",
                    df_export.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
                    "respuesta_en_frecuencia.csv",
                    "text/csv",
                    use_container_width=True,
                )
                try:
                    png_bytes = fig_f.to_image(format="png", width=1200, height=600)
                    ec2.download_button(
                        "🖼️ Exportar Gráfico Respuesta (PNG)",
                        png_bytes,
                        "respuesta_en_frecuencia.png",
                        "image/png",
                        use_container_width=True,
                    )
                except Exception as e:
                    ec2.error(f"Error PNG: {e}")
                try:
                    png_sens = fig_sens.to_image(format="png", width=1200, height=550)
                    ec3.download_button(
                        "🖼️ Exportar Gráfico Sensibilidad (PNG)",
                        png_sens,
                        "sensibilidad_vs_frecuencia.png",
                        "image/png",
                        use_container_width=True,
                    )
                except Exception:
                    ec3.info("Para PNG instala `kaleido` (o usa 📷 del gráfico).")
            else:
                st.info("Selecciona al menos una métrica y una etapa.")

    # ==========================================================
    # PESTAÑA 3: BIBLIOTECA DE COMPONENTES
    # ==========================================================
    with tab_lib:
        st.subheader("📚 Biblioteca de Componentes con Tablas por Frecuencia")
        col_io1, col_io2 = st.columns(2)
        col_io1.download_button(
            "📥 Descargar Biblioteca completa (components_library.json)",
            json.dumps(st.session_state.library, indent=2, ensure_ascii=False).encode("utf-8"),
            "components_library.json", "application/json", use_container_width=True,
        )
        up_lib = col_io2.file_uploader("Cargar/Restaurar Biblioteca (.json):", type=["json"])
        if up_lib is not None and col_io2.button("🔄 Reemplazar Biblioteca", use_container_width=True):
            loaded = json.loads(up_lib.getvalue().decode("utf-8"))
            if isinstance(loaded, list):
                for it in loaded:
                    if "manufacturer" not in it:
                        it["manufacturer"] = "N/A"
                    if is_cable_rf(it.get("type", "")) and "length_m" not in it:
                        it["length_m"] = 1.0
                    it["freq_table"] = normalize_freq_table(it)
                st.session_state.library = loaded
                save_library_to_disk(st.session_state.library)
                st.success("✅ Biblioteca cargada.")
                st.rerun()

        if st.session_state.library:
            sel_i = st.selectbox(
                "Selecciona un componente para ver/editar su tabla de frecuencias:",
                options=list(range(len(st.session_state.library))),
                format_func=lambda idx: f"{st.session_state.library[idx]['name']} | {st.session_state.library[idx].get('manufacturer', 'N/A')} | PN: {st.session_state.library[idx].get('pn', 'N/A')} ({st.session_state.library[idx]['type']})",
            )
            item = st.session_state.library[sel_i]
            ft = normalize_freq_table(item)

            lc1, lc2, lc3, lc4 = st.columns(4)
            e_name = lc1.text_input("Nombre:", value=item["name"], key=f"lib_n_{item['id']}")
            e_mfg = lc2.text_input("Fabricante:", value=item.get("manufacturer", "N/A"), key=f"lib_mfg_{item['id']}")
            e_pn = lc3.text_input("PN:", value=item.get("pn", "N/A"), key=f"lib_p_{item['id']}")
            t_idx = COMPONENT_TYPES.index(item["type"]) if item["type"] in COMPONENT_TYPES else 0
            e_type = lc4.selectbox("Tipo:", COMPONENT_TYPES, index=t_idx, key=f"lib_t_{item['id']}")

            is_lib_cbl = is_cable_rf(e_type)
            if is_lib_cbl:
                e_len = st.number_input(
                    "Longitud (m):",
                    min_value=0.0,
                    value=float(item.get("length_m", 1.0)),
                    step=0.5,
                    key=f"lib_len_{item['id']}",
                )
                if e_len != float(item.get("length_m", 1.0)):
                    item["length_m"] = float(e_len)
                    item["freq_table"] = normalize_freq_table({**item, "type": e_type, "length_m": float(e_len)})
                    save_library_to_disk(st.session_state.library)
                    sync_stages_with_library_item(st.session_state.stages, item)
                    st.rerun()
            else:
                e_len = None

            st.markdown("#### Tabla editable (frecuencia | parámetros)")
            lib_col_cfg = {
                "freq_ghz": st.column_config.NumberColumn("Frec (GHz)", format="%.3f"),
                "gain_db": st.column_config.NumberColumn("G (dB)", format="%.2f", disabled=is_lib_cbl),
                "nf_db": st.column_config.NumberColumn("NF (dB)", format="%.2f", disabled=is_lib_cbl),
                "op1db_dbm": st.column_config.NumberColumn("OP1dB (dBm)", format="%.2f"),
                "oip3_dbm": st.column_config.NumberColumn("OIP3 (dBm)", format="%.2f"),
                "oip2_dbm": st.column_config.NumberColumn("OIP2 (dBm)", format="%.2f"),
                "opmax_dbm": st.column_config.NumberColumn("OPmax (dBm)", format="%.2f"),
            }
            if is_lib_cbl:
                lib_col_cfg["il_db_per_m"] = st.column_config.NumberColumn("Insertion loss (dB/m)", min_value=0.0, format="%.3f")

            edited_lib_df = st.data_editor(
                pd.DataFrame(ft),
                num_rows="dynamic",
                use_container_width=True,
                key=f"lib_ft_{item['id']}",
                column_config=lib_col_cfg,
            )

            bc1, bc2, bc3 = st.columns(3)
            if bc1.button("💾 Guardar Cambios del Componente", type="primary", use_container_width=True):
                req_cols = ["freq_ghz", "il_db_per_m"] if is_lib_cbl else ["freq_ghz", "gain_db"]
                rows = edited_lib_df.dropna(subset=req_cols).to_dict("records")
                updated = {
                    **item,
                    "name": e_name.strip() or item["name"],
                    "manufacturer": e_mfg.strip() or "N/A",
                    "pn": e_pn.strip() or "N/A",
                    "type": e_type,
                }
                if is_lib_cbl:
                    updated["length_m"] = float(e_len)
                updated["freq_table"] = normalize_freq_table({**updated, "freq_table": rows})
                st.session_state.library[sel_i] = updated
                save_library_to_disk(st.session_state.library)
                synced_cnt = sync_stages_with_library_item(st.session_state.stages, updated)
                if synced_cnt > 0:
                    st.success(f"✅ Componente actualizado y sincronizado en {synced_cnt} instancia(s) de la cadena.")
                else:
                    st.success("✅ Componente actualizado.")
                st.rerun()

            bc2.download_button(
                "📥 Exportar Tabla (CSV)",
                pd.DataFrame(ft).to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
                f"{e_pn}_freq_table.csv",
                "text/csv",
                use_container_width=True,
            )

            if bc3.button("🗑️ Eliminar Componente", use_container_width=True):
                removed = st.session_state.library.pop(sel_i)
                save_library_to_disk(st.session_state.library)
                in_use = 0
                for stg in st.session_state.stages:
                    if stg.get("lib_id") == removed.get("id") or (stg.get("lib_id") is None and stg.get("pn") == removed.get("pn")):
                        stg["lib_id"] = None
                        in_use += 1
                if in_use > 0:
                    st.warning(
                        f"⚠️ Se eliminó '{removed['name']}' de la biblioteca, pero sus datos se conservaron en {in_use} etapa(s) de la cadena para no romperla."
                    )
                st.rerun()

            st.markdown("#### Importar tabla desde CSV, Excel (.xlsx) o Touchstone (.s2p)")
            up_ft = st.file_uploader(
                f"Cargar archivo de frecuencias para {e_name}:",
                type=["csv", "xlsx", "xls", "s2p"],
                key=f"up_ft_{item['id']}",
            )
            if up_ft is not None and st.button("🔄 Importar y reemplazar tabla", key=f"btn_imp_{item['id']}"):
                try:
                    new_rows = parse_freq_table_upload(up_ft, e_type, e_name, ft[0])
                    if is_lib_cbl:
                        st.session_state.library[sel_i]["length_m"] = float(e_len)
                    st.session_state.library[sel_i]["freq_table"] = normalize_freq_table({
                        **st.session_state.library[sel_i],
                        "type": e_type,
                        "freq_table": new_rows,
                    })
                    save_library_to_disk(st.session_state.library)
                    sync_stages_with_library_item(st.session_state.stages, st.session_state.library[sel_i])
                    st.success(f"✅ {len(new_rows)} puntos importados desde `{up_ft.name}` y sincronizados con la cadena.")
                    st.rerun()
                except Exception as e:
                    st.error(f"Error al importar archivo: {e}")

    # ==========================================================
    # PESTAÑA 4: FÓRMULAS Y REFERENCIA
    # ==========================================================
    with tab_form:
        render_formulas_tab()


if __name__ == "__main__":
    main()