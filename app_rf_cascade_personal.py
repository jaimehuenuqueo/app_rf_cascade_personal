"""
Simulador Personal de Cascada de RF (FER) - Versión 3.1
Autor: Jaime Huenuqueo Salazar
URL: https://apprfcascadepersonal-nf6niultcavodwtpnr2u7v.streamlit.app/

Novedades v3.1:
- Soporte específico para "Cable RF": modo "dB/m × longitud" o "Pérdida total (dB)" (retrocompatible).
- Columna "Insertion loss (dB/m)" en tabla de frecuencias del cable con validaciones (>= 0, no vacío).
- Longitud por instancia (no por PN) con selector de unidades (m, cm, ft, in) y pérdida de conectores opcional.
- Cálculo automático de G(f) = -Pérdida_total y NF(f) considerando temperatura física T (290 K por defecto).
- Exportación/importación CSV y Excel con dB/m, longitud, unidad y conectores.
"""

import io
import json
import os
import uuid
import numpy as np
import pandas as pd
import plotly.graph_objects as go
import qrcode
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

st.set_page_config(
    page_title="Simulador FER Personal v3.1 - Cables dB/m × Longitud",
    page_icon="📡",
    layout="wide",
)

APP_URL = "https://apprfcascadepersonal-nf6niultcavodwtpnr2u7v.streamlit.app/"
LIBRARY_FILE = "components_library.json"
K_BOLTZMANN = 1.380649e-23  # J/K
T0_REF = 290.0  # K

LENGTH_TO_METERS = {
    "m": 1.0,
    "cm": 0.01,
    "ft": 0.3048,
    "in": 0.0254,
}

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
    "Cable Coaxial RF (dB/m × longitud)": {
        "type": "Cable RF", "pn": "IW2801", "cable_mode": "dB/m × longitud",
        "gain_db": -1.5, "nf_db": 1.5, "il_db_per_m": 0.75,
        "op1db_dbm": 45.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0,
    },
    "Cable Coaxial RF (Pérdida fija)": {
        "type": "Cable RF", "pn": "RG-142", "cable_mode": "Pérdida total (dB)",
        "gain_db": -2.5, "nf_db": 2.5, "il_db_per_m": 0.0,
        "op1db_dbm": 45.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0,
    },
    "Atenuador Fijo/Variable": {"type": "Atenuador", "pn": "PE4302", "gain_db": -6.0, "nf_db": 6.0,
                                "op1db_dbm": 35.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
    "Power Divider 1:2": {"type": "Divisor 1:2", "pn": "PE2000", "gain_db": -3.5, "nf_db": 3.5, "op1db_dbm": 40.0,
                          "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
    "Power Divider 1:4": {"type": "Divisor 1:4", "pn": "PE2002", "gain_db": -7.0, "nf_db": 7.0, "op1db_dbm": 40.0,
                          "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
    "Conmutador SPDT": {"type": "Switch SPDT", "pn": "PE42420", "gain_db": -1.2, "nf_db": 1.2, "op1db_dbm": 30.0,
                        "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
    "Diplexer (Multiplexor 2 Vías)": {"type": "Diplexer", "pn": "DPX-2000", "gain_db": -1.5, "nf_db": 1.5,
                                      "op1db_dbm": 40.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
    "Filtro Preselector": {"type": "Filtro", "pn": "BPF-0218", "gain_db": -2.0, "nf_db": 2.0, "op1db_dbm": 35.0,
                           "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
    "Diodo Limitador": {"type": "Diodo Limitador", "pn": "LM-0218", "gain_db": -1.0, "nf_db": 1.0,
                        "op1db_dbm": 24.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 15.0},
    "Diodo PIN": {"type": "Diodo PIN", "pn": "MA4P7104F", "gain_db": -1.2, "nf_db": 1.2,
                  "op1db_dbm": 33.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
    "Antena ESM (Espiral / Bocina)": {"type": "Antena", "pn": "ANT-ESM-01", "gain_db": 6.0, "nf_db": 0.0,
                                      "op1db_dbm": 50.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
    "Amplificador LNA (GaN/GaAs)": {"type": "LNA", "pn": "CMD283C3", "gain_db": 20.0, "nf_db": 2.2,
                                    "op1db_dbm": 20.0, "oip3_dbm": 32.0, "oip2_dbm": 52.0, "opmax_dbm": 249.0},
    "Módulo Downconverter (Activo)": {"type": "Downconverter", "pn": "HMC7044-DC", "gain_db": 12.0, "nf_db": 6.5,
                                      "op1db_dbm": 7.0, "oip3_dbm": 17.0, "oip2_dbm": 37.0, "opmax_dbm": 10.0},
}

PASSIVE_KEYWORDS = [
    "cable", "atenuador", "divisor", "divider", "filtro",
    "switch", "spdt", "sp3t", "sp4t", "diplexer", "triplexer",
    "diodo limitador", "diodo pin", "limitador", "acoplador", "otro pasivo",
]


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


def passive_nf_from_loss(loss_db: float, temp_k: float = T0_REF) -> float:
    """NF pasiva a temperatura física temp_k (a 290 K coincide exactamente con loss_db)."""
    loss_db = max(float(loss_db), 0.0)
    if abs(temp_k - T0_REF) < 1e-3:
        return loss_db
    l_lin = db_to_lin(loss_db)
    f_lin = 1.0 + (l_lin - 1.0) * (float(temp_k) / T0_REF)
    return float(lin_to_db(f_lin))


def compute_noise_power_density_dbm_mhz(temp_kelvin):
    p_noise_mw_per_hz = (K_BOLTZMANN * temp_kelvin) * 1e3
    return 10.0 * np.log10(np.maximum(p_noise_mw_per_hz, 1e-30)) + 60.0


def normalize_freq_table(item: dict) -> list:
    raw_table = item.get("freq_table")
    is_pas = is_passive_component(item.get("type", ""), item.get("name", ""))
    is_cbl = is_cable_rf(item.get("type", ""))
    if isinstance(raw_table, list) and len(raw_table) > 0:
        cleaned = []
        for r in raw_table:
            try:
                f = float(r.get("freq_ghz", 3.0))
                g = float(r.get("gain_db", item.get("gain_db", 0.0)))
                if is_pas and g > 0:
                    g = -abs(g)
                nf = abs(g) if is_pas else float(r.get("nf_db", item.get("nf_db", 0.0)))
                row = {
                    "freq_ghz": round(f, 6),
                    "gain_db": round(g, 4),
                    "nf_db": round(max(nf, 0.0), 4),
                    "op1db_dbm": round(float(r.get("op1db_dbm", item.get("op1db_dbm", 30.0))), 4),
                    "oip3_dbm": round(float(r.get("oip3_dbm", item.get("oip3_dbm", 249.0))), 4),
                    "oip2_dbm": round(float(r.get("oip2_dbm", item.get("oip2_dbm", 249.0))), 4),
                    "opmax_dbm": round(float(r.get("opmax_dbm", item.get("opmax_dbm", 249.0))), 4),
                }
                if is_cbl:
                    il_val = r.get("il_db_per_m", abs(g))
                    row["il_db_per_m"] = None if il_val is None or (isinstance(il_val, float) and np.isnan(il_val)) else round(float(il_val), 4)
                cleaned.append(row)
            except Exception:
                continue
        if cleaned:
            cleaned.sort(key=lambda x: x["freq_ghz"])
            return cleaned

    g = float(item.get("gain_db", 0.0))
    if is_pas and g > 0:
        g = -abs(g)
    nf = abs(g) if is_pas else float(item.get("nf_db", 0.0))
    row = {
        "freq_ghz": 3.0,
        "gain_db": round(g, 4),
        "nf_db": round(max(nf, 0.0), 4),
        "op1db_dbm": round(float(item.get("op1db_dbm", 30.0)), 4),
        "oip3_dbm": round(float(item.get("oip3_dbm", 249.0)), 4),
        "oip2_dbm": round(float(item.get("oip2_dbm", 249.0)), 4),
        "opmax_dbm": round(float(item.get("opmax_dbm", 249.0)), 4),
    }
    if is_cbl:
        row["il_db_per_m"] = round(float(item.get("il_db_per_m", abs(g))), 4)
    return [row]


def evaluate_component_at_freq(comp: dict, freq_ghz: float, temp_k: float = T0_REF) -> dict:
    table = normalize_freq_table(comp)
    is_cbl = is_cable_rf(comp.get("type", ""))
    is_pas = is_passive_component(comp.get("type", ""), comp.get("name", ""))
    cable_mode = comp.get("cable_mode", "Pérdida total (dB)")
    length_val = max(float(comp.get("cable_length", 1.0)), 0.0)
    length_unit = comp.get("cable_unit", "m")
    length_m = length_val * LENGTH_TO_METERS.get(length_unit, 1.0)
    conn_loss_db = max(float(comp.get("connector_loss_db", 0.0)), 0.0)

    freqs = np.array([r["freq_ghz"] for r in table], dtype=float)
    f_min, f_max = float(freqs[0]), float(freqs[-1])

    def _finalize(row_or_interp: dict, status: str) -> dict:
        il_out = None
        if is_cbl and cable_mode == "dB/m × longitud":
            raw_il = row_or_interp.get("il_db_per_m", 0.0)
            il_val = max(float(raw_il if raw_il is not None else 0.0), 0.0)
            total_loss_db = il_val * length_m + conn_loss_db
            g = -total_loss_db
            nf = passive_nf_from_loss(total_loss_db, temp_k)
            il_out = round(il_val, 4)
        else:
            g = float(row_or_interp["gain_db"])
            if is_pas and g > 0:
                g = -abs(g)
            if is_pas:
                nf = passive_nf_from_loss(abs(g), temp_k)
            else:
                nf = max(float(row_or_interp["nf_db"]), 0.0)
        return {
            "gain_db": round(g, 4),
            "nf_db": round(nf, 4),
            "il_db_per_m": il_out,
            "total_loss_db": round(-g if is_pas else 0.0, 4),
            "op1db_dbm": float(row_or_interp["op1db_dbm"]),
            "oip3_dbm": float(row_or_interp["oip3_dbm"]),
            "oip2_dbm": float(row_or_interp["oip2_dbm"]),
            "opmax_dbm": float(row_or_interp["opmax_dbm"]),
            "interp_status": status,
            "f_min": f_min,
            "f_max": f_max,
        }

    if len(table) == 1:
        return _finalize(table[0], "Constante")

    exact_idx = np.where(np.isclose(freqs, freq_ghz, rtol=0.0, atol=1e-4))[0]
    if len(exact_idx) > 0:
        return _finalize(table[int(exact_idx[0])], "Exacto")

    if freq_ghz < f_min:
        return _finalize(table[0], "Fuera de rango (bajo)")
    if freq_ghz > f_max:
        return _finalize(table[-1], "Fuera de rango (alto)")

    def interp_col(col):
        vals = np.array([float(r.get(col) if r.get(col) is not None else 0.0) for r in table], dtype=float)
        return float(np.interp(freq_ghz, freqs, vals))

    interp_row = {
        "gain_db": interp_col("gain_db"),
        "nf_db": interp_col("nf_db"),
        "op1db_dbm": interp_col("op1db_dbm"),
        "oip3_dbm": interp_col("oip3_dbm"),
        "oip2_dbm": interp_col("oip2_dbm"),
        "opmax_dbm": interp_col("opmax_dbm"),
    }
    if is_cbl:
        interp_row["il_db_per_m"] = interp_col("il_db_per_m")
    return _finalize(interp_row, "Interpolado")


def validate_cable_table(table: list) -> list:
    warnings = []
    for r in table:
        f = r.get("freq_ghz", "?")
        il = r.get("il_db_per_m")
        if il is None or (isinstance(il, float) and np.isnan(il)):
            warnings.append(f"f = {f} GHz: Insertion loss (dB/m) está vacío.")
        elif float(il) < 0:
            warnings.append(f"f = {f} GHz: Insertion loss (dB/m) es negativo ({il}). Debe ser ≥ 0.")
    return warnings


def collect_chain_frequencies(stages: list) -> list:
    freq_set = set()
    for s in stages:
        for r in normalize_freq_table(s):
            freq_set.add(round(float(r["freq_ghz"]), 4))
    return sorted(freq_set) if freq_set else [3.0]


def load_library_from_disk() -> list:
    if os.path.exists(LIBRARY_FILE):
        try:
            with open(LIBRARY_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, list) and len(data) > 0:
                    for item in data:
                        item["freq_table"] = normalize_freq_table(item)
                    return data
        except Exception:
            pass
    return [
        {
            "id": "lib_ant_esm", "name": "Antena Espiral ESM", "pn": "ANT-ESM-01", "type": "Antena",
            "gain_db": 6.0, "nf_db": 0.0, "op1db_dbm": 50.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0,
            "freq_table": [
                {"freq_ghz": 2.0, "gain_db": 4.5, "nf_db": 0.0, "op1db_dbm": 50.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
                {"freq_ghz": 6.0, "gain_db": 6.0, "nf_db": 0.0, "op1db_dbm": 50.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
                {"freq_ghz": 12.0, "gain_db": 6.5, "nf_db": 0.0, "op1db_dbm": 50.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
                {"freq_ghz": 18.0, "gain_db": 5.5, "nf_db": 0.0, "op1db_dbm": 50.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
            ],
        },
        {
            "id": "lib_cable_iw2801", "name": "Cable RF IW2801", "pn": "IW2801", "type": "Cable RF",
            "cable_mode": "dB/m × longitud", "cable_length": 2.0, "cable_unit": "m", "connector_loss_db": 0.2,
            "gain_db": -1.5, "nf_db": 1.5, "op1db_dbm": 45.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0,
            "freq_table": [
                {"freq_ghz": 2.0, "il_db_per_m": 0.42, "gain_db": -0.42, "nf_db": 0.42, "op1db_dbm": 45.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
                {"freq_ghz": 6.0, "il_db_per_m": 0.78, "gain_db": -0.78, "nf_db": 0.78, "op1db_dbm": 45.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
                {"freq_ghz": 12.0, "il_db_per_m": 1.15, "gain_db": -1.15, "nf_db": 1.15, "op1db_dbm": 45.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
                {"freq_ghz": 18.0, "il_db_per_m": 1.52, "gain_db": -1.52, "nf_db": 1.52, "op1db_dbm": 45.0, "oip3_dbm": 249.0, "oip2_dbm": 249.0, "opmax_dbm": 249.0},
            ],
        },
        {
            "id": "lib_lna_wla611", "name": "LNA WLA611", "pn": "WLA611", "type": "LNA",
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
        "name": item["name"],
        "pn": item.get("pn", "N/A"),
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
        stg["cable_mode"] = item.get("cable_mode", "dB/m × longitud")
        stg["cable_length"] = float(item.get("cable_length", 1.0))
        stg["cable_unit"] = item.get("cable_unit", "m")
        stg["connector_loss_db"] = float(item.get("connector_loss_db", 0.0))
    return stg


def parse_freq_table_upload(uploaded_file, comp_type: str, comp_name: str, defaults: dict) -> list:
    name = uploaded_file.name.lower()
    raw = uploaded_file.getvalue()
    if name.endswith((".xlsx", ".xls")):
        df = pd.read_excel(io.BytesIO(raw))
    else:
        text = raw.decode("utf-8-sig", errors="replace")
        first = text.splitlines()[0] if text.splitlines() else ""
        sep = ";" if first.count(";") >= first.count(",") else ","
        dec = "," if sep == ";" else "."
        df = pd.read_csv(io.StringIO(text), sep=sep, decimal=dec)

    col_map = {c.strip().lower(): c for c in df.columns}
    def get_col(cands):
        for cand in cands:
            if cand in col_map:
                return col_map[cand]
        return None

    c_f = get_col(["freq_ghz", "frecuencia (ghz)", "frecuencia", "freq", "ghz"])
    c_il = get_col(["il_db_per_m", "insertion loss (db/m)", "db/m", "il", "perdida/m"])
    c_g = get_col(["gain_db", "g [db]", "g (db)", "ganancia", "gain", "perdida"])
    c_nf = get_col(["nf_db", "nf [db]", "nf (db)", "nf"])
    c_op1 = get_col(["op1db_dbm", "op1db", "op1"])
    c_oip3 = get_col(["oip3_dbm", "oip3"])
    c_oip2 = get_col(["oip2_dbm", "oip2"])
    c_opmax = get_col(["opmax_dbm", "opmax"])

    is_cbl = is_cable_rf(comp_type)
    is_pas = is_passive_component(comp_type, comp_name)
    if not c_f or (not c_g and not c_il):
        raise ValueError("El archivo debe incluir 'freq_ghz' y ('gain_db' o 'il_db_per_m').")

    rows = []
    for _, r in df.iterrows():
        try:
            f = float(r[c_f])
            il_val = float(r[c_il]) if c_il and pd.notna(r[c_il]) else None
            if c_g and pd.notna(r[c_g]):
                g = float(r[c_g])
            elif il_val is not None:
                g = -abs(il_val)
            else:
                g = 0.0
            if is_pas and g > 0:
                g = -abs(g)
            nf = abs(g) if is_pas else (float(r[c_nf]) if c_nf and pd.notna(r[c_nf]) else float(defaults.get("nf_db", 2.0)))
            row = {
                "freq_ghz": round(f, 6),
                "gain_db": round(g, 4),
                "nf_db": round(max(nf, 0.0), 4),
                "op1db_dbm": float(r[c_op1]) if c_op1 and pd.notna(r[c_op1]) else float(defaults.get("op1db_dbm", 45.0)),
                "oip3_dbm": float(r[c_oip3]) if c_oip3 and pd.notna(r[c_oip3]) else float(defaults.get("oip3_dbm", 249.0)),
                "oip2_dbm": float(r[c_oip2]) if c_oip2 and pd.notna(r[c_oip2]) else float(defaults.get("oip2_dbm", 249.0)),
                "opmax_dbm": float(r[c_opmax]) if c_opmax and pd.notna(r[c_opmax]) else float(defaults.get("opmax_dbm", 249.0)),
            }
            if is_cbl:
                row["il_db_per_m"] = round(il_val if il_val is not None else abs(g), 4)
            rows.append(row)
        except Exception:
            continue

    rows.sort(key=lambda x: x["freq_ghz"])
    return rows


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
    is_saturated = [False] * n
    interp_statuses = []
    g_list, nf_list, il_list, len_list, unit_list, conn_list, mode_list = [], [], [], [], [], [], []
    op1_list, oip3_list, oip2_list, opmax_list = [], [], [], []

    kt0_dbm_mhz = compute_noise_power_density_dbm_mhz(temp_kelvin)
    g_lin_cum, f_lin_cum = 1.0, 0.0
    inv_iip3_mw, inv_iip2_mw, inv_ip1db_mw = 0.0, 0.0, 0.0
    running_pmax_limited = 999.0
    current_sig_real = pin_rf_dbm

    for i, stg in enumerate(stages):
        ev = evaluate_component_at_freq(stg, f_calc_ghz, temp_k=temp_kelvin)
        g_i_db, nf_i_db = ev["gain_db"], ev["nf_db"]
        op1_i_dbm, oip3_i_dbm, oip2_i_dbm, opmax_stage = ev["op1db_dbm"], ev["oip3_dbm"], ev["oip2_dbm"], ev["opmax_dbm"]
        interp_statuses.append(ev["interp_status"])

        g_list.append(g_i_db)
        nf_list.append(nf_i_db)
        il_list.append(ev["il_db_per_m"] if ev["il_db_per_m"] is not None else np.nan)
        len_list.append(stg.get("cable_length", np.nan) if is_cable_rf(stg["type"]) else np.nan)
        unit_list.append(stg.get("cable_unit", "") if is_cable_rf(stg["type"]) else "")
        conn_list.append(stg.get("connector_loss_db", np.nan) if is_cable_rf(stg["type"]) else np.nan)
        mode_list.append(stg.get("cable_mode", "") if is_cable_rf(stg["type"]) else "")
        op1_list.append(op1_i_dbm)
        oip3_list.append(oip3_i_dbm)
        oip2_list.append(oip2_i_dbm)
        opmax_list.append(opmax_stage)

        ip1db_i_dbm = op1_i_dbm - g_i_db
        iip3_i_dbm = oip3_i_dbm - g_i_db
        iip2_i_dbm = oip2_i_dbm - g_i_db

        g_i_lin, f_i_lin = db_to_lin(g_i_db), db_to_lin(nf_i_db)
        iip3_i_mw, iip2_i_mw, ip1db_i_mw = dbm_to_mw(iip3_i_dbm), dbm_to_mw(iip2_i_dbm), dbm_to_mw(ip1db_i_dbm)

        if i == 0:
            g_lin_cum, f_lin_cum = g_i_lin, f_i_lin
            inv_iip3_mw, inv_iip2_mw, inv_ip1db_mw = 1.0 / iip3_i_mw, 1.0 / iip2_i_mw, 1.0 / ip1db_i_mw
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
        running_pmax_limited = min(running_pmax_limited + g_i_db, opmax_stage) if opmax_stage < 200.0 else running_pmax_limited + g_i_db
        pmax_limited_dbm[i] = min(running_pmax_limited, cum_op1db_dbm[i])

    total_nf, total_gain = cum_nf_db[-1], cum_gain_db[-1]
    mds_rf_dbm = kt0_dbm_mhz + 10.0 * np.log10(b_rf_mhz) + total_nf + snr_min_db
    radicand = max(2.0 * b_rf_mhz * b_video_mhz - (b_video_mhz ** 2), 1e-6)
    tss_video_dbm = kt0_dbm_mhz + total_nf + 10.0 * np.log10(max(2.5 * b_video_mhz + 4.0 * np.sqrt(radicand), 1e-6))
    sfdr_db = (2.0 / 3.0) * (cum_iip3_dbm[-1] - (kt0_dbm_mhz + 10.0 * np.log10(b_rf_mhz) + total_nf))
    idr_db = cum_ip1db_dbm[-1] - mds_rf_dbm

    df_results = pd.DataFrame({
        "Etapa": [f"{i + 1}. {s['name']}" for i, s in enumerate(stages)],
        "PN": [s.get("pn", "N/A") for s in stages],
        "Tipo": [s["type"] for s in stages],
        "Frecuencia (GHz)": [f_calc_ghz] * n,
        "Origen Dato": interp_statuses,
        "Modo Cable": mode_list,
        "IL [dB/m]": il_list,
        "Longitud": len_list,
        "Unidad": unit_list,
        "Conectores [dB]": conn_list,
        "G [dB]": np.round(g_list, 2),
        "NF Etapa [dB]": np.round(nf_list, 2),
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
        "PMaxLimited [dBm]": np.round(pmax_limited_dbm, 2),
        "Estado": ["⚠️ SATURADO" if sat else "✅ Lineal" for sat in is_saturated],
    })

    summary = {
        "total_gain_db": total_gain, "total_nf_db": total_nf,
        "total_ip1db_dbm": cum_ip1db_dbm[-1], "total_op1db_dbm": cum_op1db_dbm[-1],
        "total_iip3_dbm": cum_iip3_dbm[-1], "total_oip3_dbm": cum_oip3_dbm[-1],
        "total_iip2_dbm": cum_iip2_dbm[-1], "total_oip2_dbm": cum_oip2_dbm[-1],
        "mds_rf_dbm": mds_rf_dbm, "tss_video_dbm": tss_video_dbm,
        "sfdr_db": sfdr_db, "idr_db": idr_db,
        "sig_real_dbm": sig_real_dbm, "is_saturated": is_saturated,
        "interp_statuses": interp_statuses, "g_list": g_list, "nf_list": nf_list,
    }
    return df_results, summary


def frequency_selector_widget(label: str, key_prefix: str, avail_freqs: list, sync_enabled: bool) -> float:
    current = float(st.session_state["f_calc_val"]) if sync_enabled else float(st.session_state.get(f"{key_prefix}_val", st.session_state["f_calc_val"]))
    options = [f"{f:.3f} GHz" for f in avail_freqs] + ["Valor personalizado..."]
    default_opt = f"{current:.3f} GHz" if f"{current:.3f} GHz" in options else "Valor personalizado..."
    c1, c2 = st.columns([2, 1.5])
    chosen = c1.selectbox(f"{label}:", options, index=options.index(default_opt), key=f"{key_prefix}_sel_{'s' if sync_enabled else 'i'}")
    if chosen == "Valor personalizado...":
        new_f = c2.number_input("Frec. libre (GHz)", 0.001, 300.0, current, 0.5, format="%.3f", key=f"{key_prefix}_n_{'s' if sync_enabled else 'i'}")
    else:
        new_f = float(chosen.replace(" GHz", ""))
    if sync_enabled:
        st.session_state["f_calc_val"] = float(new_f)
    else:
        st.session_state[f"{key_prefix}_val"] = float(new_f)
    return float(new_f)


def render_block_diagram(stages, summary, f_calc_ghz, b_rf_mhz, temp_kelvin):
    if not stages:
        return
    is_sat = summary.get("is_saturated", [False] * len(stages))
    statuses = summary.get("interp_statuses", ["Constante"] * len(stages))
    g_list = summary.get("g_list", [s["gain_db"] for s in stages])
    nf_list = summary.get("nf_list", [s["nf_db"] for s in stages])

    cards = []
    for i, s in enumerate(stages):
        bg = "#4A1515" if is_sat[i] else "#1A365D"
        border = "#E53E3E" if is_sat[i] else "#3182CE"
        cbl_info = ""
        if is_cable_rf(s["type"]) and s.get("cable_mode") == "dB/m × longitud":
            cbl_info = f"<div style='font-size:9px; color:#81E6D9;'>L={s.get('cable_length', 1.0)}{s.get('cable_unit', 'm')} | +{s.get('connector_loss_db', 0.0):.2f}dB con.</div>"
        cards.append(
            f'<div style="display:inline-block; vertical-align:top; background:{bg}; border:2px solid {border}; '
            f'border-radius:8px; padding:10px 12px; min-width:155px; text-align:center; margin:0 4px;">'
            f'<div style="font-size:10px; color:#A0AEC0; font-weight:bold;">ETAPA {i + 1}</div>'
            f'<div style="font-size:13px; color:#FFFFFF; font-weight:bold;">{s["name"]}</div>'
            f'<div style="font-size:10px; color:#F6AD55;">PN: {s.get("pn", "N/A")}</div>'
            f'{cbl_info}'
            f'<div style="font-size:11px; color:#90CDF4; font-family:monospace;">G:{g_list[i]:+.2f}dB | NF:{nf_list[i]:.2f}dB</div>'
            f'<div style="font-size:9px; color:#CBD5E0; margin-top:3px;">{statuses[i]}</div></div>'
        )
    arrow = '<div style="display:inline-block; vertical-align:middle; color:#63B3ED; font-size:16px;">▶</div>'
    st.markdown(
        '<div style="overflow-x:auto; white-space:nowrap; padding:14px; background:#1A202C; border-radius:10px; margin-bottom:16px;">'
        + arrow.join(cards) + '</div>', unsafe_allow_html=True,
    )


def init_session_state():
    if "library" not in st.session_state:
        st.session_state.library = load_library_from_disk()
    for k, v in [("b_rf_mhz_val", 850.0), ("f_calc_val", 6.0), ("temp_kelvin_val", 290.0),
                 ("b_video_val", 10.0), ("snr_min_val", 12.0), ("pin_rf_val", -40.0), ("sync_freq_views", True)]:
        if k not in st.session_state:
            st.session_state[k] = v
    if "stages" not in st.session_state:
        st.session_state.stages = [make_stage_from_dict(it) for it in st.session_state.library]


def main():
    init_session_state()
    st.title("📡 Simulador Personal de Cascada de RF (FER) v3.1")
    st.caption("Cables RF `dB/m × longitud` por instancia + Interpolación lineal + Respuesta en Frecuencia")

    st.sidebar.header("⚙️ Parámetros de Operación")
    b_rf_mhz = st.sidebar.number_input("B_RF (MHz)", 0.001, 100000.0, float(st.session_state["b_rf_mhz_val"]), 50.0)
    f_calc_global = st.sidebar.number_input("Frec. Global (GHz)", 0.001, 300.0, float(st.session_state["f_calc_val"]), 0.5, format="%.3f")
    temp_kelvin = st.sidebar.number_input("Temperatura física T (K)", 1.0, 1000.0, float(st.session_state["temp_kelvin_val"]), 5.0,
                                          help="290 K por defecto (referencia estándar IEEE). Afecta el piso térmico y la NF de elementos pasivos.")
    b_video_mhz = st.sidebar.number_input("B_v (MHz)", 0.01, 1000.0, float(st.session_state["b_video_val"]), 1.0)
    snr_min_db = st.sidebar.number_input("SNR mínimo (dB)", 0.0, 40.0, float(st.session_state["snr_min_val"]), 0.5)
    pin_rf_dbm = st.sidebar.number_input("Pin (dBm)", -140.0, 40.0, float(st.session_state["pin_rf_val"]), 5.0)
    st.session_state.update({
        "b_rf_mhz_val": b_rf_mhz, "f_calc_val": f_calc_global, "temp_kelvin_val": temp_kelvin,
        "b_video_val": b_video_mhz, "snr_min_val": snr_min_db, "pin_rf_val": pin_rf_dbm,
    })

    st.sidebar.markdown("---")
    st.sidebar.header("➕ Añadir Etapa")
    if st.session_state.library:
        lib_labels = [f"{it['name']} | PN: {it.get('pn', 'N/A')} ({it['type']})" for it in st.session_state.library]
        sel_lib = st.sidebar.selectbox("Desde Biblioteca:", range(len(lib_labels)), format_func=lambda i: lib_labels[i])
        if st.sidebar.button("➕ Insertar en Cadena", use_container_width=True, type="primary"):
            st.session_state.stages.append(make_stage_from_dict(st.session_state.library[sel_lib]))
            st.rerun()

    avail_freqs = collect_chain_frequencies(st.session_state.stages)
    tab_sim, tab_fresp, tab_lib = st.tabs(["📡 Simulador de Cascada", "📈 Respuesta en Frecuencia", "📚 Biblioteca de Componentes"])

    with tab_sim:
        sync_views = st.toggle("🔗 Sincronizar frecuencia entre vistas", value=st.session_state["sync_freq_views"])
        st.session_state["sync_freq_views"] = sync_views

        st.subheader("🧩 Diagrama Esquemático")
        f_diag = frequency_selector_widget("Frecuencia del Diagrama", "diag_f", avail_freqs, sync_views)
        df_diag, sum_diag = compute_cascade(st.session_state.stages, b_rf_mhz, b_video_mhz, snr_min_db, pin_rf_dbm, temp_kelvin, f_diag)
        if st.session_state.stages:
            render_block_diagram(st.session_state.stages, sum_diag, f_diag, b_rf_mhz, temp_kelvin)

        st.markdown("### 🔌 Configuración de Instancias de `Cable RF` en la Cadena")
        cables_in_chain = [(i, s) for i, s in enumerate(st.session_state.stages) if is_cable_rf(s["type"])]
        if not cables_in_chain:
            st.caption("No hay instancias de tipo 'Cable RF' en la cadena actual.")
        for idx, stg in cables_in_chain:
            sid = stg["id"]
            ev_now = evaluate_component_at_freq(stg, f_diag, temp_k=temp_kelvin)
            with st.container(border=True):
                c0, c1, c2, c3, c4, c5 = st.columns([2, 1.8, 1.2, 1.0, 1.3, 1.5])
                c0.markdown(f"**E{idx + 1}: {stg['name']}**\nPN: `{stg.get('pn', 'N/A')}`")
                mode = c1.selectbox(
                    "Modo de entrada",
                    ["dB/m × longitud", "Pérdida total (dB)"],
                    index=0 if stg.get("cable_mode", "dB/m × longitud") == "dB/m × longitud" else 1,
                    key=f"cmode_{sid}",
                )
                stg["cable_mode"] = mode
                if mode == "dB/m × longitud":
                    l_val = c2.number_input("Longitud total", min_value=0.0, value=float(stg.get("cable_length", 1.0)), step=0.5, key=f"clen_{sid}")
                    u_opts = list(LENGTH_TO_METERS.keys())
                    u_val = c3.selectbox("Unidad", u_opts, index=u_opts.index(stg.get("cable_unit", "m")), key=f"cunit_{sid}")
                    conn_val = c4.number_input("Conectores (dB)", min_value=0.0, value=float(stg.get("connector_loss_db", 0.0)), step=0.1, key=f"cconn_{sid}")
                    stg["cable_length"], stg["cable_unit"], stg["connector_loss_db"] = float(l_val), u_val, float(conn_val)
                else:
                    c2.caption("Longitud no aplica en modo fijo.")
                    c3.caption("—")
                    c4.caption("—")
                c5.metric(f"Pérdida total @ {f_diag:.2f} GHz", f"{ev_now['total_loss_db']:.2f} dB", delta=ev_now["interp_status"], delta_color="off")

        if st.session_state.stages:
            st.markdown("---")
            st.subheader("📌 Métricas Clave")
            f_met = frequency_selector_widget("Frecuencia Métricas Clave", "met_f", avail_freqs, sync_views)
            _, sum_met = compute_cascade(st.session_state.stages, b_rf_mhz, b_video_mhz, snr_min_db, pin_rf_dbm, temp_kelvin, f_met)
            m1, m2, m3, m4, m5 = st.columns(5)
            m1.metric("Ganancia Total", f"{sum_met['total_gain_db']:.2f} dB")
            m2.metric("NF Friis Total", f"{sum_met['total_nf_db']:.2f} dB")
            m3.metric("MDS (RF)", f"{sum_met['mds_rf_dbm']:.1f} dBm")
            m4.metric("TSS (DLVA)", f"{sum_met['tss_video_dbm']:.1f} dBm")
            m5.metric("OIP3 Salida", f"{sum_met['total_oip3_dbm']:.1f} dBm")

            st.markdown("---")
            st.subheader("📈 Gráfica de Cascada")
            f_plt = frequency_selector_widget("Frecuencia Gráfica", "plt_f", avail_freqs, sync_views)
            df_plt, _ = compute_cascade(st.session_state.stages, b_rf_mhz, b_video_mhz, snr_min_db, pin_rf_dbm, temp_kelvin, f_plt)
            st.dataframe(df_plt, use_container_width=True)

            ce1, ce2 = st.columns(2)
            ce1.download_button(
                "📥 Exportar Tabla CSV (incluye dB/m y longitud)",
                df_plt.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
                f"cascada_fer_{f_plt:.3f}GHz.csv", "text/csv", use_container_width=True,
            )
            wb = Workbook()
            ws = wb.active
            ws.title = "Cascada RF"
            ws.append(list(df_plt.columns))
            for r in df_plt.itertuples(index=False):
                ws.append(list(r))
            xbuf = io.BytesIO()
            wb.save(xbuf)
            ce2.download_button(
                "📊 Exportar Tabla Excel (.xlsx)",
                xbuf.getvalue(), f"cascada_fer_{f_plt:.3f}GHz.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True,
            )

    with tab_fresp:
        st.subheader("📈 Respuesta en Frecuencia de la Cadena")
        if st.session_state.stages:
            stage_labels = [f"E{i + 1}: {s['name']}" for i, s in enumerate(st.session_state.stages)]
            metric_map = {
                "Ganancia Acumulada [dB]": "Gain Acum [dB]",
                "NF Acumulada Friis [dB]": "NF Acum Friis [dB]",
                "Psig Lineal [dBm]": "Psig Lineal [dBm]",
                "SNR Lineal [dB]": "SNR Lineal [dB]",
                "OIP3 Acum [dBm]": "OIP3 Acum [dBm]",
            }
            sel_m = st.multiselect("Métricas:", list(metric_map.keys()), default=["Ganancia Acumulada [dB]", "NF Acumulada Friis [dB]"])
            sel_s = st.multiselect("Etapas:", stage_labels, default=[stage_labels[-1]])
            if sel_m and sel_s:
                recs = []
                for f in avail_freqs:
                    dff, _ = compute_cascade(st.session_state.stages, b_rf_mhz, b_video_mhz, snr_min_db, pin_rf_dbm, temp_kelvin, f)
                    for sl in sel_s:
                        row = dff.iloc[stage_labels.index(sl)]
                        rec = {"Frecuencia [GHz]": f, "Etapa": sl}
                        for ml in sel_m:
                            rec[ml] = row[metric_map[ml]]
                        recs.append(rec)
                dfr = pd.DataFrame(recs)
                fig = go.Figure()
                for sl in sel_s:
                    sub = dfr[dfr["Etapa"] == sl]
                    for ml in sel_m:
                        fig.add_trace(go.Scatter(x=sub["Frecuencia [GHz]"], y=sub[ml], mode="lines+markers", name=f"{ml} — {sl}"))
                fig.update_layout(template="plotly_dark", xaxis_title="Frecuencia (GHz)", height=480, hovermode="x unified")
                st.plotly_chart(fig, use_container_width=True)
                st.dataframe(dfr, use_container_width=True)

    with tab_lib:
        st.subheader("📚 Biblioteca de Componentes")
        if st.session_state.library:
            sel_i = st.selectbox("Componente:", range(len(st.session_state.library)),
                                 format_func=lambda i: f"{st.session_state.library[i]['name']} | PN: {st.session_state.library[i].get('pn', 'N/A')} ({st.session_state.library[i]['type']})")
            item = st.session_state.library[sel_i]
            is_cbl = is_cable_rf(item["type"])
            ft = normalize_freq_table(item)
            if is_cbl:
                cbl_warns = validate_cable_table(ft)
                for w in cbl_warns:
                    st.warning(f"⚠️ {w}")
                st.caption("En **Cable RF**, usa la columna **Insertion loss (dB/m)** con valores positivos ≥ 0.")
            col_cfg = {
                "freq_ghz": st.column_config.NumberColumn("Frec (GHz)", format="%.3f"),
                "gain_db": st.column_config.NumberColumn("G (dB)", format="%.2f"),
                "nf_db": st.column_config.NumberColumn("NF (dB)", format="%.2f"),
            }
            if is_cbl:
                col_cfg["il_db_per_m"] = st.column_config.NumberColumn("Insertion loss (dB/m)", min_value=0.0, format="%.3f")
            ed_df = st.data_editor(pd.DataFrame(ft), num_rows="dynamic", use_container_width=True,
                                   key=f"lib_ed_{item['id']}", column_config=col_cfg)
            if st.button("💾 Guardar Tabla en Biblioteca", type="primary"):
                rows = ed_df.dropna(subset=["freq_ghz"]).to_dict("records")
                item["freq_table"] = normalize_freq_table({**item, "freq_table": rows})
                save_library_to_disk(st.session_state.library)
                st.success("✅ Biblioteca guardada.")
                st.rerun()


if __name__ == "__main__":
    main()