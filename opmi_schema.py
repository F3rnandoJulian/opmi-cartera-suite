# -*- coding: utf-8 -*-
"""
Normalizador de esquema y reglas de negocio Invierte.pe / SIAF-MEF / SSI
para análisis de cartera de inversiones públicas OPMI.

Soporta archivos .xlsx, .xlsb (pyxlsb) y .csv (auto-detección de codificación y separador).
"""

from __future__ import annotations

import csv
import re
import sys
import unicodedata
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import numpy as np
import pandas as pd

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

# ---------------------------------------------------------------------------
# Constantes oficiales Invierte.pe / OPMI
# ---------------------------------------------------------------------------
CANONICAL_NUMERIC_COLS: List[str] = [
    "PIA",
    "PIM",
    "Certificacion",
    "Compromiso_Anual",
    "Devengado",
    "Costo_Actualizado",
    "Devengado_Acum_Ant",
]

CANONICAL_TEXT_COLS: List[str] = [
    "CUI",
    "SNIP",
    "Nombre_Inversion",
    "Funcion_Sector",
    "Fuente_Financiamiento",
    "Provincia",
    "Distrito",
    "UEI",
    "Tipo_Inversion",
    "Fase_Estado",
]

CANONICAL_ALL_COLS: List[str] = CANONICAL_TEXT_COLS + CANONICAL_NUMERIC_COLS

DERIVED_COLS: List[str] = [
    "Pct_Certificacion",
    "Pct_Compromiso",
    "Pct_Avance_PIM",
    "Saldo_Por_Certificar",
    "Saldo_Por_Devengar",
    "Saldo_Inversion_Total",
    "Semaforo",
    "Alerta_Cuello_Botella",
]

# Alias normalizados (minúsculas, sin tildes, sin signos) para auto-detección
COLUMN_ALIASES: Dict[str, List[str]] = {
    "CUI": [
        "cui",
        "codigo unico",
        "codigo unico de inversiones",
        "codigo unico cui",
        "cod unico",
        "cod cui",
        "codigo de inversion",
        "producto proyecto",
        "proyecto cui",
        "id inversion",
        "codigo siaf",
    ],
    "SNIP": [
        "snip",
        "codigo snip",
        "cod snip",
        "nro snip",
        "numero snip",
    ],
    "Nombre_Inversion": [
        "nombre inversion",
        "nombre de la inversion",
        "nombre del proyecto",
        "nombre proyecto",
        "denominacion",
        "inversion",
        "proyecto",
        "descripcion proyecto",
        "nombre de inversion",
        "descripcion",
    ],
    "Funcion_Sector": [
        "funcion sector",
        "funcion",
        "sector",
        "cadena funcional",
        "funcion division",
        "programa sectorial",
    ],
    "Fuente_Financiamiento": [
        "fuente financiamiento",
        "fuente de financiamiento",
        "fuente",
        "fto fto",
        "rubro",
        "fte fto",
        "ff",
        "financiamiento",
    ],
    "Provincia": [
        "provincia",
        "prov",
        "ubigeo provincia",
    ],
    "Distrito": [
        "distrito",
        "dist",
        "localidad",
        "ubigeo distrito",
    ],
    "UEI": [
        "uei",
        "unidad ejecutora de inversiones",
        "unidad ejecutora",
        "ue",
        "gerencia ejecutora",
        "organo ejecutor",
        "unidad ejecutora presupuestal",
    ],
    "Tipo_Inversion": [
        "tipo inversion",
        "tipo de inversion",
        "tipo",
        "tipologia",
        "naturaleza",
        "tipo proyecto",
        "categoria inversion",
    ],
    "Fase_Estado": [
        "fase estado",
        "fase",
        "estado",
        "etapa",
        "estado inversion",
        "estado situacional",
        "situacion",
        "fase del ciclo",
        "estado actual",
    ],
    "PIA": [
        "pia",
        "presupuesto institucional de apertura",
        "presupuesto apertura",
        "pia 2026",
        "pia vigente",
        "pia soles",
    ],
    "PIM": [
        "pim",
        "presupuesto institucional modificado",
        "presupuesto modificado",
        "pim 2026",
        "pim vigente",
        "pim actualizado",
        "pim soles",
        "marco presupuestal",
    ],
    "Certificacion": [
        "certificacion",
        "certificado",
        "ccp",
        "certificacion presupuestal",
        "certificacion anual",
        "monto certificado",
        "certificacion 2026",
    ],
    "Compromiso_Anual": [
        "compromiso anual",
        "compromiso",
        "compromiso mensual",
        "monto comprometido",
        "compromiso 2026",
    ],
    "Devengado": [
        "devengado",
        "devengado anual",
        "devengado 2026",
        "devengado vigente",
        "devengado anio vigente",
        "ejecucion devengado",
        "ejecutado",
        "devengado soles",
    ],
    "Costo_Actualizado": [
        "costo actualizado",
        "costo total",
        "costo de inversion actualizado",
        "costo inversion",
        "monto viable",
        "monto actualizado",
        "costo proyecto",
        "inversion total",
    ],
    "Devengado_Acum_Ant": [
        "devengado acum ant",
        "devengado acumulado anterior",
        "devengado acum anterior",
        "devengado acumulado al anio anterior",
        "devengado acumulado",
        "devengado historico",
        "ejecucion acumulada anterior",
        "devengado ant",
        "dev acum ant",
    ],
}

SEMAFORO_OPTIMO = "Óptimo (>=75%)"
SEMAFORO_RIESGO = "En Riesgo (40%-74.9%)"
SEMAFORO_CRITICO = "Crítico (<40%)"

ALERTA_PARALIZADA = "Inversión Paralizada"
ALERTA_SIN_DEVENGADO = "Crítico: PIM > 0 sin Devengado"
ALERTA_FONCOR = "Riesgo FONCOR (<50% avance)"
ALERTA_ET = "Estancado en Expediente Técnico (ET)"
ALERTA_BRECHA = "Brecha Certificación-Devengado > 30%"
ALERTA_NORMAL = "Ejecución Normal"


def _strip_accents(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch))


def _normalize_header(raw: object) -> str:
    if raw is None or (isinstance(raw, float) and np.isnan(raw)):
        return ""
    s = str(raw).strip()
    s = _strip_accents(s).lower()
    # Reemplazar separadores y puntuación por espacios
    s = re.sub(r"[^a-z0-9]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _clean_numeric_series(series: pd.Series) -> pd.Series:
    """Convierte columnas numéricas con formato peruano ('S/', comas, paréntesis) a float."""
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce").fillna(0.0).astype(float)

    def parse_val(val: object) -> float:
        if val is None or (isinstance(val, float) and np.isnan(val)):
            return 0.0
        s = str(val).strip()
        if s == "" or s in {"-", "--", "N/A", "NA", "n/a", "NULL", "None"}:
            return 0.0
        negative = False
        if s.startswith("(") and s.endswith(")"):
            negative = True
            s = s[1:-1].strip()
        # Quitar símbolos monetarios y espacios
        s = re.sub(r"(?i)s/\.?|soles|\s+", "", s)
        # Caso europeo/peruano ambiguo: determinar separador decimal
        if "," in s and "." in s:
            if s.rfind(",") > s.rfind("."):
                # ej. 1.234.567,89
                s = s.replace(".", "").replace(",", ".")
            else:
                # ej. 1,234,567.89
                s = s.replace(",", "")
        elif "," in s:
            parts = s.split(",")
            if len(parts) == 2 and len(parts[1]) in (1, 2):
                s = s.replace(",", ".")
            else:
                s = s.replace(",", "")
        try:
            num = float(s)
            return -num if negative else num
        except ValueError:
            return 0.0

    return series.map(parse_val).astype(float)


def _clean_str_series(series: pd.Series, default: str = "Sin especificar") -> pd.Series:
    out = series.astype(str).str.strip()
    out = out.replace({"nan": "", "None": "", "NaT": "", "<NA>": ""})
    out = out.replace("", default)
    return out


def _extract_cui(series: pd.Series) -> pd.Series:
    """Extrae el código CUI numérico de 7 dígitos como texto."""
    raw = series.astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
    extracted = raw.str.extract(r"(\d{7})", expand=False)
    fallback = raw.replace({"nan": "", "None": "", "NaT": "", "<NA>": ""})
    return extracted.fillna(fallback).astype(str).str.strip()


def _clean_snip(series: pd.Series) -> pd.Series:
    raw = series.astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
    raw = raw.replace({"nan": "", "None": "", "NaT": "", "<NA>": "", "-": ""})
    return raw


def _detect_csv_encoding_and_sep(path: Path) -> Tuple[str, str]:
    """Detecta codificación (utf-8-sig, utf-8, latin-1) y delimitador (';' o ',')."""
    raw_bytes = path.read_bytes()[:65536]
    chosen_enc = "latin-1"
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            sample = raw_bytes.decode(enc)
            chosen_enc = enc
            break
        except UnicodeDecodeError:
            continue
    else:
        sample = raw_bytes.decode("latin-1", errors="replace")

    lines = [ln for ln in sample.splitlines() if ln.strip()][:20]
    joined = "\n".join(lines)
    try:
        dialect = csv.Sniffer().sniff(joined, delimiters=";,\t|")
        sep = dialect.delimiter
    except csv.Error:
        semi_count = sum(ln.count(";") for ln in lines)
        comma_count = sum(ln.count(",") for ln in lines)
        sep = ";" if semi_count >= comma_count else ","
    return chosen_enc, sep


def _score_header_row(values: List[object]) -> int:
    """Puntúa cuántas columnas canónicas coinciden con una fila candidata a encabezado."""
    norms = [_normalize_header(v) for v in values]
    hits = 0
    for canonical, aliases in COLUMN_ALIASES.items():
        alias_set = set(aliases)
        if any(n in alias_set or any(n.startswith(a) for a in aliases if len(a) >= 5) for n in norms if n):
            hits += 1
    return hits


def _read_excel_smart(path: Path, sheet_name: Optional[str] = None, engine: Optional[str] = None) -> Tuple[pd.DataFrame, str]:
    """Lee .xlsx o .xlsb eligiendo la hoja con mayor coincidencia de columnas y fila de encabezado."""
    read_kwargs: Dict[str, object] = {}
    if engine:
        read_kwargs["engine"] = engine

    xl = pd.ExcelFile(path, **read_kwargs)
    sheets = [sheet_name] if sheet_name else xl.sheet_names

    best_sheet = sheets[0]
    best_header_row = 0
    best_score = -1

    for sh in sheets:
        preview = pd.read_excel(xl, sheet_name=sh, header=None, nrows=12)
        if preview.empty:
            continue
        for r_idx in range(min(len(preview), 10)):
            row_vals = preview.iloc[r_idx].tolist()
            score = _score_header_row(row_vals)
            if score > best_score:
                best_score = score
                best_sheet = sh
                best_header_row = r_idx

    df = pd.read_excel(xl, sheet_name=best_sheet, header=best_header_row)
    return df, str(best_sheet)


def map_columns(df: pd.DataFrame) -> Tuple[pd.DataFrame, Dict[str, str]]:
    """
    Detecta y renombra columnas de forma flexible hacia el esquema canónico OPMI.
    Devuelve (df_mapeado, diccionario {canonico: columna_original}).
    """
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    col_norms = {col: _normalize_header(col) for col in df.columns}
    used_cols = set()
    mapping: Dict[str, str] = {}

    # 1ra pasada: coincidencia exacta contra aliases normalizados
    for canonical, aliases in COLUMN_ALIASES.items():
        alias_set = set(aliases)
        for col, norm in col_norms.items():
            if col in used_cols or not norm:
                continue
            if norm in alias_set:
                mapping[canonical] = col
                used_cols.add(col)
                break

    # 2da pasada: coincidencia parcial (para encabezados tipo "DEVENGADO ACUMULADO 2025 (S/)")
    # Ordenar alias más largos primero para evitar colisiones genéricas (ej. 'devengado' vs 'devengado acum ant')
    partial_candidates: List[Tuple[str, str]] = []
    for canonical, aliases in COLUMN_ALIASES.items():
        if canonical in mapping:
            continue
        for a in aliases:
            if len(a) >= 4:
                partial_candidates.append((canonical, a))
    partial_candidates.sort(key=lambda x: len(x[1]), reverse=True)

    for canonical, alias in partial_candidates:
        if canonical in mapping:
            continue
        pattern = re.compile(rf"\b{re.escape(alias)}\b")
        for col, norm in col_norms.items():
            if col in used_cols or not norm:
                continue
            if pattern.search(norm):
                mapping[canonical] = col
                used_cols.add(col)
                break

    out = pd.DataFrame(index=df.index)
    for canonical in CANONICAL_TEXT_COLS:
        if canonical in mapping:
            out[canonical] = df[mapping[canonical]]
        else:
            out[canonical] = ""

    for canonical in CANONICAL_NUMERIC_COLS:
        if canonical in mapping:
            out[canonical] = _clean_numeric_series(df[mapping[canonical]])
        else:
            out[canonical] = 0.0

    # Normalizar campos de texto clave
    out["CUI"] = _extract_cui(out["CUI"])
    out["SNIP"] = _clean_snip(out["SNIP"])
    out["Nombre_Inversion"] = _clean_str_series(out["Nombre_Inversion"], "Sin denominación")
    out["Funcion_Sector"] = _clean_str_series(out["Funcion_Sector"], "Otros Sectores")
    out["Fuente_Financiamiento"] = _clean_str_series(out["Fuente_Financiamiento"], "Sin Fuente")
    out["Provincia"] = _clean_str_series(out["Provincia"], "Sin Provincia")
    out["Distrito"] = _clean_str_series(out["Distrito"], "Sin Distrito")
    out["UEI"] = _clean_str_series(out["UEI"], "Sin UEI")
    out["Tipo_Inversion"] = _clean_str_series(out["Tipo_Inversion"], "Proyecto de Inversión")
    out["Fase_Estado"] = _clean_str_series(out["Fase_Estado"], "No Especificado")

    # Filtrar filas totalmente vacías o filas de "TOTAL" exportadas por el MEF
    name_upper = out["Nombre_Inversion"].str.upper()
    is_total_row = (
        (out["CUI"] == "")
        & (
            name_upper.str.startswith("TOTAL")
            | name_upper.str.contains("TOTAL GENERAL", na=False)
            | (out["Nombre_Inversion"] == "Sin denominación")
        )
    )
    out = out.loc[~is_total_row].copy().reset_index(drop=True)

    return out, mapping


def compute_inviertepe_metrics(df: pd.DataFrame) -> pd.DataFrame:
    """Calcula métricas oficiales Invierte.pe, semáforo y alertas de cuello de botella."""
    out = df.copy()

    pim = out["PIM"].astype(float)
    pia = out["PIA"].astype(float)
    cert = out["Certificacion"].astype(float)
    comp = out["Compromiso_Anual"].astype(float)
    dev = out["Devengado"].astype(float)
    costo_act = out["Costo_Actualizado"].astype(float)
    dev_ant = out["Devengado_Acum_Ant"].astype(float)

    out["PIA"] = pia
    out["PIM"] = pim
    out["Certificacion"] = cert
    out["Compromiso_Anual"] = comp
    out["Devengado"] = dev
    out["Costo_Actualizado"] = costo_act
    out["Devengado_Acum_Ant"] = dev_ant

    # División segura cuando PIM == 0
    out["Pct_Certificacion"] = np.where(pim > 0, cert / pim, 0.0)
    out["Pct_Compromiso"] = np.where(pim > 0, comp / pim, 0.0)
    out["Pct_Avance_PIM"] = np.where(pim > 0, dev / pim, 0.0)

    out["Saldo_Por_Certificar"] = pim - cert
    out["Saldo_Por_Devengar"] = pim - dev
    out["Saldo_Inversion_Total"] = np.maximum(0.0, costo_act - dev_ant - dev)

    # Semáforo oficial de ejecución financiera (% Devengado / PIM)
    avance = out["Pct_Avance_PIM"]
    out["Semaforo"] = np.select(
        [
            (pim > 0) & (avance >= 0.75),
            (pim > 0) & (avance >= 0.40),
        ],
        [
            SEMAFORO_OPTIMO,
            SEMAFORO_RIESGO,
        ],
        default=SEMAFORO_CRITICO,
    )

    # Alertas de cuello de botella (prioridad operativa OPMI)
    fase_norm = out["Fase_Estado"].map(_normalize_header)
    fuente_norm = out["Fuente_Financiamiento"].map(_normalize_header)

    is_paralizada = fase_norm.str.contains("paraliz", na=False)
    is_sin_dev = (pim > 0) & (dev <= 0.0)
    is_foncor_riesgo = fuente_norm.str.contains("foncor", na=False) & (pim > 0) & (avance < 0.50)
    is_et_estancado = (
        fase_norm.str.contains(r"expediente tecnico|\bet\b|documento equivalente", regex=True, na=False)
        & (pim > 0)
        & (avance < 0.50)
    )
    is_brecha = (pim > 0) & ((out["Pct_Certificacion"] - avance) > 0.30)

    out["Alerta_Cuello_Botella"] = np.select(
        [
            is_paralizada,
            is_sin_dev,
            is_foncor_riesgo,
            is_et_estancado,
            is_brecha,
        ],
        [
            ALERTA_PARALIZADA,
            ALERTA_SIN_DEVENGADO,
            ALERTA_FONCOR,
            ALERTA_ET,
            ALERTA_BRECHA,
        ],
        default=ALERTA_NORMAL,
    )

    return out


def load_and_normalize_cartera(
    input_path: str | Path,
    sheet_name: Optional[str] = None,
) -> Tuple[pd.DataFrame, Dict[str, object]]:
    """
    Carga una cartera desde .xlsx, .xlsb o .csv, normaliza encabezados,
    extrae CUI de 7 dígitos y calcula métricas Invierte.pe.
    """
    path = Path(input_path)
    if not path.exists():
        raise FileNotFoundError(f"No se encontró el archivo de entrada: {path}")

    suffix = path.suffix.lower()
    meta: Dict[str, object] = {
        "archivo_entrada": str(path.resolve()),
        "nombre_archivo": path.name,
        "formato": suffix,
        "hoja_o_encoding": "",
    }

    if suffix == ".xlsb":
        raw_df, used_sheet = _read_excel_smart(path, sheet_name=sheet_name, engine="pyxlsb")
        meta["hoja_o_encoding"] = f"Hoja: {used_sheet} (pyxlsb)"
    elif suffix in (".xlsx", ".xlsm"):
        raw_df, used_sheet = _read_excel_smart(path, sheet_name=sheet_name, engine="openpyxl")
        meta["hoja_o_encoding"] = f"Hoja: {used_sheet} (openpyxl)"
    elif suffix == ".csv":
        enc, sep = _detect_csv_encoding_and_sep(path)
        raw_df = pd.read_csv(path, encoding=enc, sep=sep, dtype=str)
        meta["hoja_o_encoding"] = f"CSV ({enc}, sep='{sep}')"
    else:
        raise ValueError(
            f"Formato no soportado '{suffix}'. Use .xlsx, .xlsb o .csv."
        )

    mapped_df, col_mapping = map_columns(raw_df)
    normalized_df = compute_inviertepe_metrics(mapped_df)

    # Orden estable por PIM descendente y Saldo por Devengar descendente
    normalized_df = normalized_df.sort_values(
        by=["PIM", "Saldo_Por_Devengar", "CUI"],
        ascending=[False, False, True],
    ).reset_index(drop=True)

    meta["filas_originales"] = int(len(raw_df))
    meta["filas_validas"] = int(len(normalized_df))
    meta["columnas_mapeadas"] = col_mapping
    meta["columnas_faltantes"] = [c for c in CANONICAL_ALL_COLS if c not in col_mapping]

    return normalized_df, meta


if __name__ == "__main__":
    print("opmi_schema.py listo. Columnas canónicas:", len(CANONICAL_ALL_COLS))
    print("Métricas derivadas:", DERIVED_COLS)
