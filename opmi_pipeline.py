# -*- coding: utf-8 -*-
"""
Pipeline Automatizado OPMI / Invierte.pe / SIAF-MEF.

Ejecución:
    python opmi_pipeline.py --input data/cartera_gorell_demo.xlsx --outdir output \
        --entidad "Gobierno Regional La Libertad - OPMI"

Entregables generados en --outdir:
    - figuras/01_embudo_presupuestal.png (300 DPI)
    - figuras/02_avance_por_sector.png (300 DPI)
    - figuras/03_semaforo_provincial.png (300 DPI)
    - figuras/04_alertas_y_foncor.png (300 DPI)
    - Reporte_Ejecutivo_OPMI.xlsx (4 hojas con fórmulas dinámicas)
    - Dashboard_Cartera_OPMI.html (dashboard interactivo 100% offline)
    - Informe_Seguimiento_OPMI.docx (informe técnico institucional con 4 gráficos)
"""

from __future__ import annotations

import argparse
import html
import json
import sys
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Tuple

import duckdb
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import seaborn as sns
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

# Permitir importación local desde el mismo directorio
SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from opmi_schema import (  # noqa: E402
    ALERTA_BRECHA,
    ALERTA_ET,
    ALERTA_FONCOR,
    ALERTA_NORMAL,
    ALERTA_PARALIZADA,
    ALERTA_SIN_DEVENGADO,
    SEMAFORO_CRITICO,
    SEMAFORO_OPTIMO,
    SEMAFORO_RIESGO,
    load_and_normalize_cartera,
)

# ---------------------------------------------------------------------------
# Paleta institucional y utilitarios de formato
# ---------------------------------------------------------------------------
NAVY = "#1B365D"
STEEL = "#2B579A"
TEAL = "#0F766E"
SLATE = "#64748B"
LIGHT_BG = "#F8FAFC"
TOTAL_BG = "#E2E8F0"
BORDER_GRAY = "#D1D5DB"

GREEN_BG, GREEN_TXT, GREEN_BAR = "#D4EDDA", "#155724", "#1E7E34"
AMBER_BG, AMBER_TXT, AMBER_BAR = "#FFF3CD", "#856404", "#D97706"
RED_BG, RED_TXT, RED_BAR = "#F8D7DA", "#721C24", "#B91C1C"

ACCIONES_RECOMENDADAS: Dict[str, str] = {
    ALERTA_PARALIZADA: "Reactivar mediante adenda/resolución contractual, inventario de obra y cronograma de reinicio o liquidación de saldo.",
    ALERTA_SIN_DEVENGADO: "Priorizar habilitación de CCP, convocatoria SEACE o reasignación presupuestal urgente para evitar reversión de recursos.",
    ALERTA_FONCOR: "Sesión semanal de seguimiento con UEI y contratista; acelerar valorizaciones y mitigar riesgo de subejecución FONCOR.",
    ALERTA_ET: "Destrabar revisión de Expediente Técnico (ET), absolución de consultas y levantamiento de observaciones en fase de evaluación.",
    ALERTA_BRECHA: "Agilizar compromiso mensual, conformidades de servicio/obra y registro SIAF del devengado sobre montos ya certificados.",
    ALERTA_NORMAL: "Mantener monitoreo regular de hitos físicos y financieros en el SSI.",
}


def fmt_soles(value: float, millions: bool = False) -> str:
    if millions:
        return f"S/ {value / 1e6:,.2f} M"
    return f"S/ {value:,.2f}"


def fmt_pct(value: float) -> str:
    return f"{value * 100:.1f}%"


def semaforo_colors(pct: float, pim: float = 1.0) -> Tuple[str, str, str]:
    if pim <= 0:
        return RED_BG, RED_TXT, RED_BAR
    if pct >= 0.75:
        return GREEN_BG, GREEN_TXT, GREEN_BAR
    if pct >= 0.40:
        return AMBER_BG, AMBER_TXT, AMBER_BAR
    return RED_BG, RED_TXT, RED_BAR


# ---------------------------------------------------------------------------
# 1. Agregaciones SQL en memoria con DuckDB
# ---------------------------------------------------------------------------
def run_duckdb_aggregations(df: pd.DataFrame) -> Dict[str, pd.DataFrame]:
    con = duckdb.connect(database=":memory:")
    con.register("cartera", df)

    kpi_df = con.execute(
        """
        SELECT
            COUNT(*)::INT AS n_inversiones,
            SUM(CASE WHEN PIM > 0 THEN 1 ELSE 0 END)::INT AS n_con_pim,
            SUM(CASE WHEN PIM = 0 THEN 1 ELSE 0 END)::INT AS n_pim_cero,
            SUM(CASE WHEN PIM > 0 AND Devengado <= 0 THEN 1 ELSE 0 END)::INT AS n_sin_devengado,
            SUM(CASE WHEN Alerta_Cuello_Botella <> 'Ejecución Normal' THEN 1 ELSE 0 END)::INT AS n_alertas,
            SUM(Costo_Actualizado) AS costo_actualizado,
            SUM(Devengado_Acum_Ant) AS devengado_acum_ant,
            SUM(PIA) AS pia,
            SUM(PIM) AS pim,
            SUM(Certificacion) AS certificacion,
            SUM(Compromiso_Anual) AS compromiso_anual,
            SUM(Devengado) AS devengado,
            SUM(Saldo_Por_Certificar) AS saldo_por_certificar,
            SUM(Saldo_Por_Devengar) AS saldo_por_devengar,
            SUM(Saldo_Inversion_Total) AS saldo_inversion_total,
            CASE WHEN SUM(PIM) > 0 THEN SUM(Certificacion) / SUM(PIM) ELSE 0.0 END AS pct_certificacion,
            CASE WHEN SUM(PIM) > 0 THEN SUM(Compromiso_Anual) / SUM(PIM) ELSE 0.0 END AS pct_compromiso,
            CASE WHEN SUM(PIM) > 0 THEN SUM(Devengado) / SUM(PIM) ELSE 0.0 END AS pct_avance_pim,
            SUM(CASE WHEN UPPER(Fuente_Financiamiento) LIKE '%FONCOR%' THEN PIM ELSE 0.0 END) AS foncor_pim,
            SUM(CASE WHEN UPPER(Fuente_Financiamiento) LIKE '%FONCOR%' THEN Devengado ELSE 0.0 END) AS foncor_devengado,
            SUM(CASE WHEN UPPER(Fuente_Financiamiento) LIKE '%FONCOR%' THEN 1 ELSE 0 END)::INT AS foncor_n
        FROM cartera
        """
    ).df()

    agg_sector = con.execute(
        """
        SELECT
            Funcion_Sector,
            COUNT(*)::INT AS n_inversiones,
            SUM(PIA) AS pia,
            SUM(PIM) AS pim,
            SUM(Certificacion) AS certificacion,
            SUM(Compromiso_Anual) AS compromiso_anual,
            SUM(Devengado) AS devengado,
            SUM(Saldo_Por_Devengar) AS saldo_por_devengar,
            CASE WHEN SUM(PIM) > 0 THEN SUM(Certificacion) / SUM(PIM) ELSE 0.0 END AS pct_certificacion,
            CASE WHEN SUM(PIM) > 0 THEN SUM(Devengado) / SUM(PIM) ELSE 0.0 END AS pct_avance_pim
        FROM cartera
        GROUP BY Funcion_Sector
        ORDER BY pct_avance_pim DESC, pim DESC
        """
    ).df()

    agg_provincia = con.execute(
        """
        SELECT
            Provincia,
            COUNT(*)::INT AS n_inversiones,
            SUM(PIA) AS pia,
            SUM(PIM) AS pim,
            SUM(Certificacion) AS certificacion,
            SUM(Compromiso_Anual) AS compromiso_anual,
            SUM(Devengado) AS devengado,
            SUM(Saldo_Por_Devengar) AS saldo_por_devengar,
            CASE WHEN SUM(PIM) > 0 THEN SUM(Certificacion) / SUM(PIM) ELSE 0.0 END AS pct_certificacion,
            CASE WHEN SUM(PIM) > 0 THEN SUM(Devengado) / SUM(PIM) ELSE 0.0 END AS pct_avance_pim
        FROM cartera
        GROUP BY Provincia
        ORDER BY pct_avance_pim DESC, pim DESC
        """
    ).df()

    agg_fuente = con.execute(
        """
        SELECT
            Fuente_Financiamiento,
            COUNT(*)::INT AS n_inversiones,
            SUM(PIA) AS pia,
            SUM(PIM) AS pim,
            SUM(Certificacion) AS certificacion,
            SUM(Compromiso_Anual) AS compromiso_anual,
            SUM(Devengado) AS devengado,
            SUM(Saldo_Por_Devengar) AS saldo_por_devengar,
            CASE WHEN SUM(PIM) > 0 THEN SUM(Certificacion) / SUM(PIM) ELSE 0.0 END AS pct_certificacion,
            CASE WHEN SUM(PIM) > 0 THEN SUM(Devengado) / SUM(PIM) ELSE 0.0 END AS pct_avance_pim
        FROM cartera
        GROUP BY Fuente_Financiamiento
        ORDER BY CASE WHEN UPPER(Fuente_Financiamiento) LIKE '%FONCOR%' THEN 0 ELSE 1 END, pim DESC
        """
    ).df()

    agg_uei = con.execute(
        """
        SELECT
            UEI,
            COUNT(*)::INT AS n_inversiones,
            SUM(PIA) AS pia,
            SUM(PIM) AS pim,
            SUM(Certificacion) AS certificacion,
            SUM(Compromiso_Anual) AS compromiso_anual,
            SUM(Devengado) AS devengado,
            SUM(Saldo_Por_Devengar) AS saldo_por_devengar,
            CASE WHEN SUM(PIM) > 0 THEN SUM(Certificacion) / SUM(PIM) ELSE 0.0 END AS pct_certificacion,
            CASE WHEN SUM(PIM) > 0 THEN SUM(Devengado) / SUM(PIM) ELSE 0.0 END AS pct_avance_pim
        FROM cartera
        GROUP BY UEI
        ORDER BY pct_avance_pim DESC, pim DESC
        """
    ).df()

    agg_semaforo = con.execute(
        """
        SELECT
            Semaforo,
            COUNT(*)::INT AS n_inversiones,
            SUM(PIM) AS pim,
            SUM(Devengado) AS devengado,
            SUM(Saldo_Por_Devengar) AS saldo_por_devengar,
            CASE WHEN SUM(PIM) > 0 THEN SUM(Devengado) / SUM(PIM) ELSE 0.0 END AS pct_avance_pim
        FROM cartera
        GROUP BY Semaforo
        ORDER BY CASE Semaforo
            WHEN 'Óptimo (>=75%)' THEN 1
            WHEN 'En Riesgo (40%-74.9%)' THEN 2
            ELSE 3
        END
        """
    ).df()

    agg_alertas = con.execute(
        """
        SELECT
            Alerta_Cuello_Botella,
            COUNT(*)::INT AS n_inversiones,
            SUM(PIM) AS pim,
            SUM(Certificacion) AS certificacion,
            SUM(Devengado) AS devengado,
            SUM(Saldo_Por_Devengar) AS saldo_por_devengar,
            CASE WHEN SUM(PIM) > 0 THEN SUM(Devengado) / SUM(PIM) ELSE 0.0 END AS pct_avance_pim
        FROM cartera
        GROUP BY Alerta_Cuello_Botella
        ORDER BY CASE Alerta_Cuello_Botella
            WHEN 'Inversión Paralizada' THEN 1
            WHEN 'Crítico: PIM > 0 sin Devengado' THEN 2
            WHEN 'Riesgo FONCOR (<50% avance)' THEN 3
            WHEN 'Estancado en Expediente Técnico (ET)' THEN 4
            WHEN 'Brecha Certificación-Devengado > 30%' THEN 5
            ELSE 6
        END
        """
    ).df()

    agg_fase = con.execute(
        """
        SELECT
            Fase_Estado,
            COUNT(*)::INT AS n_inversiones,
            SUM(PIM) AS pim,
            SUM(Devengado) AS devengado,
            CASE WHEN SUM(PIM) > 0 THEN SUM(Devengado) / SUM(PIM) ELSE 0.0 END AS pct_avance_pim
        FROM cartera
        GROUP BY Fase_Estado
        ORDER BY pim DESC
        """
    ).df()

    top_criticos = con.execute(
        """
        SELECT
            CUI, SNIP, Nombre_Inversion, Funcion_Sector, Fuente_Financiamiento,
            Provincia, Distrito, UEI, Tipo_Inversion, Fase_Estado,
            Costo_Actualizado, Devengado_Acum_Ant, PIA, PIM, Certificacion,
            Compromiso_Anual, Devengado, Pct_Certificacion, Pct_Compromiso,
            Pct_Avance_PIM, Saldo_Por_Certificar, Saldo_Por_Devengar,
            Saldo_Inversion_Total, Semaforo, Alerta_Cuello_Botella
        FROM cartera
        WHERE Alerta_Cuello_Botella <> 'Ejecución Normal'
        ORDER BY
            CASE Alerta_Cuello_Botella
                WHEN 'Crítico: PIM > 0 sin Devengado' THEN 1
                WHEN 'Inversión Paralizada' THEN 2
                WHEN 'Riesgo FONCOR (<50% avance)' THEN 3
                WHEN 'Estancado en Expediente Técnico (ET)' THEN 4
                WHEN 'Brecha Certificación-Devengado > 30%' THEN 5
                ELSE 6
            END,
            Saldo_Por_Devengar DESC,
            PIM DESC
        """
    ).df()

    con.close()

    return {
        "kpi": kpi_df,
        "sector": agg_sector,
        "provincia": agg_provincia,
        "fuente": agg_fuente,
        "uei": agg_uei,
        "semaforo": agg_semaforo,
        "alertas": agg_alertas,
        "fase": agg_fase,
        "criticos": top_criticos,
    }


# ---------------------------------------------------------------------------
# 2. Gráficos de alta resolución (300 DPI)
# ---------------------------------------------------------------------------
def _configure_mpl() -> None:
    plt.rcParams["font.sans-serif"] = ["Segoe UI", "DejaVu Sans", "Arial"]
    plt.rcParams["axes.unicode_minus"] = False
    plt.rcParams["figure.facecolor"] = "white"
    plt.rcParams["axes.facecolor"] = "white"
    plt.rcParams["axes.edgecolor"] = "#CBD5E1"
    plt.rcParams["axes.linewidth"] = 0.8


def generate_charts(aggs: Dict[str, pd.DataFrame], fig_dir: Path, entidad: str) -> List[Path]:
    _configure_mpl()
    fig_dir.mkdir(parents=True, exist_ok=True)
    generated: List[Path] = []

    kpi = aggs["kpi"].iloc[0]
    pim_total = float(kpi["pim"])

    # --- Figura 1: Embudo Presupuestal ---
    stages = ["PIA", "PIM", "Certificación", "Compromiso\nAnual", "Devengado"]
    values_m = [
        float(kpi["pia"]) / 1e6,
        float(kpi["pim"]) / 1e6,
        float(kpi["certificacion"]) / 1e6,
        float(kpi["compromiso_anual"]) / 1e6,
        float(kpi["devengado"]) / 1e6,
    ]
    pcts_pim = [
        (float(kpi["pia"]) / pim_total * 100.0) if pim_total > 0 else 0.0,
        100.0 if pim_total > 0 else 0.0,
        (float(kpi["certificacion"]) / pim_total * 100.0) if pim_total > 0 else 0.0,
        (float(kpi["compromiso_anual"]) / pim_total * 100.0) if pim_total > 0 else 0.0,
        (float(kpi["devengado"]) / pim_total * 100.0) if pim_total > 0 else 0.0,
    ]
    colors_f1 = [SLATE, NAVY, STEEL, "#0284C7", TEAL]

    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    x = np.arange(len(stages))
    bars = ax.bar(x, values_m, width=0.62, color=colors_f1, edgecolor="white", linewidth=1.2, zorder=3)
    sns.despine(ax=ax, top=True, right=True)
    ax.grid(axis="y", alpha=0.25, linestyle="--", zorder=0)
    ax.set_xticks(x)
    ax.set_xticklabels(stages, fontsize=10.5, fontweight="bold", color="#1E293B")
    ax.set_ylabel("Millones de Soles (S/ M)", fontsize=10.5, color="#334155")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("S/ {x:,.0f} M"))
    max_v = max(values_m) if values_m else 1.0
    ax.set_ylim(0, max_v * 1.24)

    for idx, (bar, val, pct) in enumerate(zip(bars, values_m, pcts_pim)):
        if idx == 0:
            label_pct = f"{pct:.1f}% del PIM"
        elif idx == 1:
            label_pct = "100.0% Base"
        else:
            label_pct = f"{pct:.1f}% PIM"
        ax.text(
            bar.get_x() + bar.get_width() / 2,
            val + max_v * 0.025,
            f"S/ {val:,.1f} M\n({label_pct})",
            ha="center",
            va="bottom",
            fontsize=9.2,
            fontweight="bold",
            color="#0F172A",
        )

    saldo_dev_m = float(kpi["saldo_por_devengar"]) / 1e6
    fig.text(
        0.5,
        0.01,
        f"Saldo por Certificar: S/ {float(kpi['saldo_por_certificar'])/1e6:,.1f} M  |  Saldo por Devengar: S/ {saldo_dev_m:,.1f} M  |  Inversiones analizadas: {int(kpi['n_inversiones'])}",
        ha="center",
        fontsize=8.8,
        color="#475569",
        style="italic",
    )
    ax.set_title(f"Embudo de Ejecución Presupuestal de la Cartera\n{entidad}", fontsize=13, fontweight="bold", color=NAVY, pad=14)
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    p1 = fig_dir / "01_embudo_presupuestal.png"
    fig.savefig(p1, dpi=300, bbox_inches="tight")
    plt.close(fig)
    generated.append(p1)

    # --- Figura 2: Avance por Sector (doble panel compartido) ---
    sec_df = aggs["sector"].sort_values("pct_avance_pim", ascending=True).reset_index(drop=True)
    fig, (ax_l, ax_r) = plt.subplots(
        1, 2, figsize=(10.5, 5.4), sharey=True, gridspec_kw={"width_ratios": [1.15, 1.0], "wspace": 0.12}
    )
    y = np.arange(len(sec_df))
    pct_vals = sec_df["pct_avance_pim"].values * 100.0
    bar_colors = [semaforo_colors(p / 100.0, pim)[2] for p, pim in zip(pct_vals, sec_df["pim"].values)]

    ax_l.barh(y, pct_vals, height=0.62, color=bar_colors, edgecolor="white", zorder=3)
    ax_l.axvline(40, color=RED_BAR, linestyle="--", linewidth=1.1, alpha=0.85, zorder=2, label="Umbral Crítico (40%)")
    ax_l.axvline(75, color=GREEN_BAR, linestyle="--", linewidth=1.1, alpha=0.85, zorder=2, label="Umbral Óptimo (75%)")
    ax_l.set_yticks(y)
    ax_l.set_yticklabels(sec_df["Funcion_Sector"], fontsize=10, fontweight="bold", color="#1E293B")
    ax_l.set_xlim(0, max(105.0, float(pct_vals.max()) + 16.0 if len(pct_vals) else 105.0))
    ax_l.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax_l.set_xlabel("% Avance Financiero (Devengado / PIM)", fontsize=9.8, color="#334155")
    ax_l.set_title("% Ejecución Financiera", fontsize=11, fontweight="bold", color=NAVY, pad=8)
    ax_l.grid(axis="x", alpha=0.25, linestyle="--", zorder=0)
    sns.despine(ax=ax_l, top=True, right=True)
    for yi, pct, n_inv in zip(y, pct_vals, sec_df["n_inversiones"].values):
        ax_l.text(
            pct + 1.5, yi, f"{pct:.1f}%  (n={int(n_inv)})",
            va="center", ha="left", fontsize=8.8, fontweight="bold", color="#0F172A",
            zorder=4, bbox=dict(boxstyle="round,pad=0.15", facecolor="white", edgecolor="none", alpha=0.88),
        )
    ax_l.legend(loc="lower right", fontsize=8, frameon=True, facecolor="white", edgecolor="#E2E8F0")

    pim_m = sec_df["pim"].values / 1e6
    dev_m = sec_df["devengado"].values / 1e6
    ax_r.barh(y, pim_m, height=0.62, color="#CBD5E1", label="PIM Vigente", edgecolor="white", zorder=2)
    ax_r.barh(y, dev_m, height=0.40, color=NAVY, label="Devengado", edgecolor="white", zorder=3)
    max_pm = float(pim_m.max()) if len(pim_m) else 1.0
    ax_r.set_xlim(0, max_pm * 1.32)
    ax_r.xaxis.set_major_formatter(mtick.StrMethodFormatter("{x:,.0f}"))
    ax_r.set_xlabel("Millones de Soles (S/ M)", fontsize=9.8, color="#334155")
    ax_r.set_title("PIM vs. Devengado (S/ M)", fontsize=11, fontweight="bold", color=NAVY, pad=8)
    ax_r.grid(axis="x", alpha=0.25, linestyle="--", zorder=0)
    sns.despine(ax=ax_r, top=True, right=True)
    for yi, pm, dv in zip(y, pim_m, dev_m):
        ax_r.text(pm + max_pm * 0.02, yi, f"S/ {pm:,.1f} M", va="center", ha="left", fontsize=8.5, color="#334155", fontweight="bold")
    ax_r.legend(loc="lower right", fontsize=8, frameon=True, facecolor="white", edgecolor="#E2E8F0")

    fig.suptitle(f"Ejecución Financiera y Asignación PIM por Función / Sector\n{entidad}", fontsize=13, fontweight="bold", color=NAVY, y=0.98)
    fig.subplots_adjust(top=0.80, bottom=0.14, left=0.16, right=0.97, wspace=0.12)
    p2 = fig_dir / "02_avance_por_sector.png"
    fig.savefig(p2, dpi=300, bbox_inches="tight")
    plt.close(fig)
    generated.append(p2)

    # --- Figura 3: Semáforo Provincial (12 provincias de La Libertad) ---
    prov_df = aggs["provincia"].sort_values("pct_avance_pim", ascending=True).reset_index(drop=True)
    fig, ax = plt.subplots(figsize=(10.2, 6.2))
    yp = np.arange(len(prov_df))
    p_pct = prov_df["pct_avance_pim"].values * 100.0
    p_colors = [semaforo_colors(p / 100.0, pim)[2] for p, pim in zip(p_pct, prov_df["pim"].values)]

    ax.barh(yp, p_pct, height=0.66, color=p_colors, edgecolor="white", linewidth=0.8, zorder=3)
    ax.axvline(40, color=RED_BAR, linestyle="--", linewidth=1.2, alpha=0.85, zorder=2)
    ax.axvline(75, color=GREEN_BAR, linestyle="--", linewidth=1.2, alpha=0.85, zorder=2)
    ax.set_yticks(yp)
    ax.set_yticklabels(prov_df["Provincia"], fontsize=10, fontweight="bold", color="#1E293B")
    ax.set_xlim(0, max(108.0, float(p_pct.max()) + 24.0 if len(p_pct) else 108.0))
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xlabel("% Avance Financiero (Devengado / PIM)", fontsize=10, color="#334155")
    ax.grid(axis="x", alpha=0.25, linestyle="--", zorder=0)
    sns.despine(ax=ax, top=True, right=True)

    for yi, pct, pim, n_inv in zip(yp, p_pct, prov_df["pim"].values, prov_df["n_inversiones"].values):
        ax.text(
            pct + 1.3,
            yi,
            f"{pct:.1f}%  |  PIM: S/ {pim/1e6:,.1f} M  (n={int(n_inv)})",
            va="center",
            ha="left",
            fontsize=8.6,
            color="#0F172A",
            fontweight="bold",
            zorder=4,
            bbox=dict(boxstyle="round,pad=0.14", facecolor="white", edgecolor="none", alpha=0.88),
        )

    from matplotlib.patches import Patch

    legend_handles = [
        Patch(facecolor=GREEN_BAR, label=SEMAFORO_OPTIMO),
        Patch(facecolor=AMBER_BAR, label=SEMAFORO_RIESGO),
        Patch(facecolor=RED_BAR, label=SEMAFORO_CRITICO),
    ]
    ax.legend(handles=legend_handles, loc="lower right", fontsize=8.8, frameon=True, facecolor="white", edgecolor="#CBD5E1")
    ax.set_title(
        f"Ranking Provincial de Ejecución Financiera (Semáforo OPMI)\n{entidad}",
        fontsize=13,
        fontweight="bold",
        color=NAVY,
        pad=12,
    )
    plt.tight_layout()
    p3 = fig_dir / "03_semaforo_provincial.png"
    fig.savefig(p3, dpi=300, bbox_inches="tight")
    plt.close(fig)
    generated.append(p3)

    # --- Figura 4: FONCOR vs otras fuentes + Alertas de Cuello de Botella ---
    fte_df = aggs["fuente"].sort_values("pct_avance_pim", ascending=True).reset_index(drop=True)
    ale_df = aggs["alertas"].sort_values("n_inversiones", ascending=True).reset_index(drop=True)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.4, 5.4), gridspec_kw={"width_ratios": [1.0, 1.25], "wspace": 0.48})

    yf = np.arange(len(fte_df))
    f_pct = fte_df["pct_avance_pim"].values * 100.0
    f_colors = [
        "#B91C1C" if "FONCOR" in str(f).upper() and pct < 50 else (TEAL if "FONCOR" in str(f).upper() else STEEL)
        for f, pct in zip(fte_df["Fuente_Financiamiento"], f_pct)
    ]
    ax1.barh(yf, f_pct, height=0.58, color=f_colors, edgecolor="white", zorder=3)
    ax1.axvline(50, color=AMBER_BAR, linestyle="--", linewidth=1.2, alpha=0.9, zorder=2, label="Meta mínima FONCOR (50%)")
    ax1.set_yticks(yf)
    ax1.set_yticklabels(fte_df["Fuente_Financiamiento"], fontsize=9.5, fontweight="bold", color="#1E293B")
    ax1.set_xlim(0, max(108.0, float(f_pct.max()) + 28.0 if len(f_pct) else 108.0))
    ax1.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_xlabel("% Avance (Devengado / PIM)", fontsize=9.5, color="#334155")
    ax1.set_title("FONCOR vs. Otras Fuentes\n(% Avance y PIM)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax1.grid(axis="x", alpha=0.25, linestyle="--", zorder=0)
    sns.despine(ax=ax1, top=True, right=True)
    for yi, pct, pim in zip(yf, f_pct, fte_df["pim"].values):
        ax1.text(pct + 1.5, yi, f"{pct:.1f}%\n(S/ {pim/1e6:,.1f} M)", va="center", ha="left", fontsize=7.9, fontweight="bold", color="#0F172A")
    ax1.legend(loc="lower right", fontsize=7.8, frameon=True, facecolor="white", edgecolor="#E2E8F0")

    ya = np.arange(len(ale_df))
    alert_palette = {
        ALERTA_SIN_DEVENGADO: "#991B1B",
        ALERTA_PARALIZADA: "#DC2626",
        ALERTA_FONCOR: "#D97706",
        ALERTA_ET: "#EA580C",
        ALERTA_BRECHA: "#0284C7",
        ALERTA_NORMAL: GREEN_BAR,
    }
    a_colors = [alert_palette.get(a, SLATE) for a in ale_df["Alerta_Cuello_Botella"]]
    a_counts = ale_df["n_inversiones"].values
    max_cnt = int(a_counts.max()) if len(a_counts) else 1
    ax2.barh(ya, a_counts, height=0.62, color=a_colors, edgecolor="white", zorder=3)
    ax2.set_yticks(ya)
    ax2.set_yticklabels(ale_df["Alerta_Cuello_Botella"], fontsize=8.8, fontweight="bold", color="#1E293B")
    ax2.set_xlim(0, max_cnt * 1.48)
    ax2.set_xlabel("Número de Inversiones (CUI)", fontsize=9.5, color="#334155")
    ax2.set_title("Alertas de Cuello de Botella\n(Cantidad y PIM comprometido)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax2.grid(axis="x", alpha=0.25, linestyle="--", zorder=0)
    sns.despine(ax=ax2, top=True, right=True)
    for yi, cnt, pim in zip(ya, a_counts, ale_df["pim"].values):
        ax2.text(cnt + max_cnt * 0.025, yi, f"{int(cnt)}  (S/ {pim/1e6:,.1f} M)", va="center", ha="left", fontsize=8.2, fontweight="bold", color="#0F172A")

    fig.suptitle(f"Desempeño FONCOR y Diagnóstico de Cuellos de Botella\n{entidad}", fontsize=13, fontweight="bold", color=NAVY, y=0.98)
    fig.subplots_adjust(top=0.77, bottom=0.14, left=0.18, right=0.96, wspace=0.68)
    p4 = fig_dir / "04_alertas_y_foncor.png"
    fig.savefig(p4, dpi=300, bbox_inches="tight")
    plt.close(fig)
    generated.append(p4)

    return generated


# ---------------------------------------------------------------------------
# 3. Libro Excel ejecutivo con fórmulas dinámicas (openpyxl)
# ---------------------------------------------------------------------------
THIN_GRAY = Side(style="thin", color="D1D5DB")
THIN_NAVY = Side(style="thin", color="1B365D")
DOUBLE_NAVY = Side(style="double", color="1B365D")

BORDER_DATA = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
BORDER_HEADER = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_NAVY, bottom=THIN_NAVY)
BORDER_TOTAL = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_NAVY, bottom=DOUBLE_NAVY)

FILL_HEADER = PatternFill("solid", fgColor="1B365D")
FILL_SUBHDR = PatternFill("solid", fgColor="2B579A")
FILL_ZEBRA = PatternFill("solid", fgColor="F8FAFC")
FILL_TOTAL = PatternFill("solid", fgColor="E2E8F0")
FILL_KPI = PatternFill("solid", fgColor="EFF6FF")
FILL_GREEN = PatternFill("solid", fgColor="D4EDDA")
FILL_AMBER = PatternFill("solid", fgColor="FFF3CD")
FILL_RED = PatternFill("solid", fgColor="F8D7DA")

FONT_TITLE = Font(name="Segoe UI", size=14, bold=True, color="1B365D")
FONT_SUBTITLE = Font(name="Segoe UI", size=10, italic=True, color="475569")
FONT_SECTION = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
FONT_HEADER = Font(name="Segoe UI", size=9.5, bold=True, color="FFFFFF")
FONT_DATA = Font(name="Segoe UI", size=10, color="1F2937")
FONT_DATA_BOLD = Font(name="Segoe UI", size=10, bold=True, color="1B365D")
FONT_TOTAL = Font(name="Segoe UI", size=10, bold=True, color="0F172A")
FONT_GREEN = Font(name="Segoe UI", size=9.5, bold=True, color="155724")
FONT_AMBER = Font(name="Segoe UI", size=9.5, bold=True, color="856404")
FONT_RED = Font(name="Segoe UI", size=9.5, bold=True, color="721C24")


def _write_merged_banner(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    row: int,
    start_col: int,
    end_col: int,
    text: str,
    font: Font,
    fill: PatternFill | None = None,
    border: Border | None = None,
    alignment: Alignment | None = None,
    height: float | None = None,
) -> None:
    """Asigna valor y estilo a la celda superior izquierda ANTES de combinar y aplica bordes a todo el rango."""
    top_left = ws.cell(row=row, column=start_col, value=text)
    top_left.font = font
    if fill:
        top_left.fill = fill
    if alignment:
        top_left.alignment = alignment
    if border:
        top_left.border = border
    if end_col > start_col:
        ws.merge_cells(start_row=row, start_column=start_col, end_row=row, end_column=end_col)
    for c in range(start_col, end_col + 1):
        cell = ws.cell(row=row, column=c)
        if fill:
            cell.fill = fill
        if border:
            cell.border = border
        if alignment:
            cell.alignment = alignment
    if height is not None:
        ws.row_dimensions[row].height = height


def _apply_semaforo_style(cell: openpyxl.cell.cell.Cell, pct: float, pim: float = 1.0) -> None:
    if pim <= 0:
        cell.fill = FILL_RED
        cell.font = FONT_RED
    elif pct >= 0.75:
        cell.fill = FILL_GREEN
        cell.font = FONT_GREEN
    elif pct >= 0.40:
        cell.fill = FILL_AMBER
        cell.font = FONT_AMBER
    else:
        cell.fill = FILL_RED
        cell.font = FONT_RED


def _safe_autofit_columns(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    min_width: int = 12,
    max_width: int = 48,
    override_widths: Dict[int, int] | None = None,
) -> None:
    """Calcula anchos iterando SOLO sobre celdas no combinadas (not isinstance(cell, MergedCell))."""
    override_widths = override_widths or {}
    col_max: Dict[int, int] = {}
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell, MergedCell):
                continue
            val = cell.value
            if val is None:
                continue
            s = str(val)
            # Evitar inflar anchos por fórmulas largas o títulos de hoja
            if s.startswith("="):
                est_len = 14 if ("SUM" in s or "IFERROR" in s) else 12
            else:
                lines = s.split("\n")
                est_len = max(len(ln) for ln in lines)
                if cell.number_format and "S/" in cell.number_format:
                    est_len = max(est_len, 16)
            col_max[cell.column] = max(col_max.get(cell.column, 0), est_len)

    for col_idx in range(1, ws.max_column + 1):
        if col_idx in override_widths:
            ws.column_dimensions[get_column_letter(col_idx)].width = override_widths[col_idx]
        else:
            w = col_max.get(col_idx, min_width) + 4
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max(w, min_width), max_width)


def _write_table_headers(ws: openpyxl.worksheet.worksheet.Worksheet, row: int, headers: List[str]) -> None:
    ws.row_dimensions[row].height = 28
    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=c_idx, value=h)
        cell.fill = FILL_HEADER
        cell.font = FONT_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_HEADER


def generate_excel_report(
    df: pd.DataFrame,
    aggs: Dict[str, pd.DataFrame],
    out_xlsx: Path,
    entidad: str,
    meta: Dict[str, Any],
) -> None:
    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()

    fecha_str = datetime.now().strftime("%d/%m/%Y %H:%M")
    n_rows = len(df)
    cui_start = 5
    cui_end = 4 + n_rows

    # ------------------------------------------------------------------
    # Hoja 3 primero en definición de referencias: Cartera_CUI
    # ------------------------------------------------------------------
    ws_res = wb.active
    ws_res.title = "Resumen_Ejecutivo"
    ws_pf = wb.create_sheet("Provincias_y_Fuentes")
    ws_cui = wb.create_sheet("Cartera_CUI")
    ws_ale = wb.create_sheet("Alertas_Criticas")

    # Configurar Cartera_CUI (columnas A..Y = 25 columnas)
    cui_headers = [
        "CUI", "SNIP", "Nombre de la Inversión", "Función / Sector",
        "Fuente de Financiamiento", "Provincia", "Distrito", "UEI",
        "Tipo de Inversión", "Fase / Estado", "Costo Actualizado",
        "Devengado Acum. Ant.", "PIA", "PIM", "Certificación",
        "Compromiso Anual", "Devengado", "% Certificación", "% Compromiso",
        "% Avance PIM", "Saldo por Certificar", "Saldo por Devengar",
        "Saldo Inversión Total", "Semáforo", "Alerta Cuello de Botella",
    ]
    _write_merged_banner(
        ws_cui, 1, 1, len(cui_headers),
        f"CARTERA COMPLETA DE INVERSIONES POR CUI — {entidad.upper()}",
        FONT_TITLE, alignment=Alignment(horizontal="left", vertical="center"), height=26,
    )
    _write_merged_banner(
        ws_cui, 2, 1, len(cui_headers),
        f"Archivo fuente: {meta.get('nombre_archivo', '')}  |  Total inversiones: {n_rows}  |  Generado: {fecha_str}  |  Fórmulas dinámicas Invierte.pe",
        FONT_SUBTITLE, alignment=Alignment(horizontal="left", vertical="center"), height=18,
    )
    ws_cui.row_dimensions[3].height = 6
    _write_table_headers(ws_cui, 4, cui_headers)

    # Columnas: K=11 Costo, L=12 DevAnt, M=13 PIA, N=14 PIM, O=15 Cert, P=16 Comp, Q=17 Dev
    # R=18 %Cert, S=19 %Comp, T=20 %Avance, U=21 SaldoCert, V=22 SaldoDev, W=23 SaldoInvTot, X=24 Sem, Y=25 Alerta
    for idx, row in enumerate(df.itertuples(index=False), start=cui_start):
        ws_cui.row_dimensions[idx].height = 20
        zebra = (idx % 2 == 0)
        base_fill = FILL_ZEBRA if zebra else None

        values = [
            row.CUI, row.SNIP, row.Nombre_Inversion, row.Funcion_Sector,
            row.Fuente_Financiamiento, row.Provincia, row.Distrito, row.UEI,
            row.Tipo_Inversion, row.Fase_Estado,
            float(row.Costo_Actualizado), float(row.Devengado_Acum_Ant),
            float(row.PIA), float(row.PIM), float(row.Certificacion),
            float(row.Compromiso_Anual), float(row.Devengado),
            f"=IFERROR(O{idx}/N{idx},0)",
            f"=IFERROR(P{idx}/N{idx},0)",
            f"=IFERROR(Q{idx}/N{idx},0)",
            f"=N{idx}-O{idx}",
            f"=N{idx}-Q{idx}",
            f"=MAX(0,K{idx}-L{idx}-Q{idx})",
            f'=IF(N{idx}=0,"{SEMAFORO_CRITICO}",IF(T{idx}>=0.75,"{SEMAFORO_OPTIMO}",IF(T{idx}>=0.4,"{SEMAFORO_RIESGO}","{SEMAFORO_CRITICO}")))',
            row.Alerta_Cuello_Botella,
        ]
        for c_idx, val in enumerate(values, start=1):
            cell = ws_cui.cell(row=idx, column=c_idx, value=val)
            cell.font = FONT_DATA
            cell.border = BORDER_DATA
            if base_fill:
                cell.fill = base_fill
            if c_idx in (1, 2):
                cell.number_format = "@"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx == 3:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            elif c_idx in (11, 12, 13, 14, 15, 16, 17, 21, 22, 23):
                cell.number_format = '"S/" #,##0.00'
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx in (18, 19, 20):
                cell.number_format = "0.0%"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 24:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

        _apply_semaforo_style(ws_cui.cell(row=idx, column=20), float(row.Pct_Avance_PIM), float(row.PIM))
        _apply_semaforo_style(ws_cui.cell(row=idx, column=24), float(row.Pct_Avance_PIM), float(row.PIM))
        alerta_cell = ws_cui.cell(row=idx, column=25)
        if row.Alerta_Cuello_Botella in (ALERTA_SIN_DEVENGADO, ALERTA_PARALIZADA):
            alerta_cell.fill = FILL_RED
            alerta_cell.font = FONT_RED
        elif row.Alerta_Cuello_Botella in (ALERTA_FONCOR, ALERTA_ET, ALERTA_BRECHA):
            alerta_cell.fill = FILL_AMBER
            alerta_cell.font = FONT_AMBER
        else:
            alerta_cell.fill = FILL_GREEN
            alerta_cell.font = FONT_GREEN

    tot_r = cui_end + 1
    ws_cui.row_dimensions[tot_r].height = 22
    _write_merged_banner(
        ws_cui, tot_r, 1, 10,
        f"TOTAL GENERAL ({n_rows} INVERSIONES)",
        FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL,
        alignment=Alignment(horizontal="right", vertical="center"),
    )
    for col_idx in (11, 12, 13, 14, 15, 16, 17, 21, 22, 23):
        col_l = get_column_letter(col_idx)
        c = ws_cui.cell(row=tot_r, column=col_idx, value=f"=SUM({col_l}{cui_start}:{col_l}{cui_end})")
        c.font = FONT_TOTAL
        c.fill = FILL_TOTAL
        c.border = BORDER_TOTAL
        c.number_format = '"S/" #,##0.00'
        c.alignment = Alignment(horizontal="right", vertical="center")
    for col_idx, num_col in ((18, "O"), (19, "P"), (20, "Q")):
        c = ws_cui.cell(row=tot_r, column=col_idx, value=f"=IFERROR({num_col}{tot_r}/N{tot_r},0)")
        c.font = FONT_TOTAL
        c.fill = FILL_TOTAL
        c.border = BORDER_TOTAL
        c.number_format = "0.0%"
        c.alignment = Alignment(horizontal="right", vertical="center")
    for col_idx in (24, 25):
        c = ws_cui.cell(row=tot_r, column=col_idx, value="—")
        c.font = FONT_TOTAL
        c.fill = FILL_TOTAL
        c.border = BORDER_TOTAL
        c.alignment = Alignment(horizontal="center", vertical="center")

    ws_cui.freeze_panes = "D5"
    ws_cui.auto_filter.ref = f"A4:{get_column_letter(len(cui_headers))}{cui_end}"
    ws_cui.views.sheetView[0].showGridLines = True
    _safe_autofit_columns(ws_cui, override_widths={1: 12, 2: 11, 3: 46, 24: 22, 25: 34})

    # ------------------------------------------------------------------
    # Hoja 1: Resumen_Ejecutivo (100% fórmulas dinámicas contra Cartera_CUI)
    # ------------------------------------------------------------------
    ws_res.views.sheetView[0].showGridLines = False
    _write_merged_banner(
        ws_res, 1, 1, 10,
        f"REPORTE EJECUTIVO OPMI / INVIERTE.PE — {entidad.upper()}",
        FONT_TITLE, alignment=Alignment(horizontal="left", vertical="center"), height=28,
    )
    _write_merged_banner(
        ws_res, 2, 1, 10,
        f"Seguimiento presupuestal y cartera de inversiones  |  Fuente: {meta.get('nombre_archivo', '')}  |  Generado: {fecha_str}",
        FONT_SUBTITLE, alignment=Alignment(horizontal="left", vertical="center"), height=18,
    )
    # Línea de acento
    ws_res.row_dimensions[3].height = 6
    for c_idx in range(1, 11):
        ws_res.cell(row=3, column=c_idx).fill = FILL_HEADER

    # KPI Cards dinámicos (filas 5-6)
    ws_res.row_dimensions[4].height = 10
    ws_res.row_dimensions[5].height = 20
    ws_res.row_dimensions[6].height = 28

    kpi_cards = [
        (1, 2, "TOTAL INVERSIONES (CUI)", f"=COUNTA(Cartera_CUI!A{cui_start}:A{cui_end})", "#,##0"),
        (3, 4, "PIM VIGENTE TOTAL", f"=SUM(Cartera_CUI!N{cui_start}:N{cui_end})", '"S/" #,##0.00'),
        (5, 6, "DEVENGADO ACUMULADO ANUAL", f"=SUM(Cartera_CUI!Q{cui_start}:Q{cui_end})", '"S/" #,##0.00'),
        (7, 8, "% AVANCE FINANCIERO (PIM)", "=IFERROR(E6/C6,0)", "0.0%"),
        (9, 10, "SALDO POR DEVENGAR", "=C6-E6", '"S/" #,##0.00'),
    ]
    for c1, c2, lbl, formula, num_fmt in kpi_cards:
        _write_merged_banner(
            ws_res, 5, c1, c2, lbl,
            Font(name="Segoe UI", size=8.5, bold=True, color="FFFFFF"),
            fill=FILL_SUBHDR, border=BORDER_HEADER,
            alignment=Alignment(horizontal="center", vertical="center", wrap_text=True),
        )
        _write_merged_banner(
            ws_res, 6, c1, c2, formula,
            Font(name="Segoe UI", size=12, bold=True, color="1B365D"),
            fill=FILL_KPI, border=BORDER_TOTAL,
            alignment=Alignment(horizontal="center", vertical="center"),
        )
        ws_res.cell(row=6, column=c1).number_format = num_fmt

    # Segunda fila de KPI cards (filas 8-9)
    ws_res.row_dimensions[7].height = 8
    ws_res.row_dimensions[8].height = 20
    ws_res.row_dimensions[9].height = 26
    kpi_cards_2 = [
        (1, 2, "PIA TOTAL", f"=SUM(Cartera_CUI!M{cui_start}:M{cui_end})", '"S/" #,##0.00'),
        (3, 4, "% CERTIFICACIÓN / PIM", f"=IFERROR(SUM(Cartera_CUI!O{cui_start}:O{cui_end})/C6,0)", "0.0%"),
        (5, 6, "PIM FONCOR", f'=SUMIF(Cartera_CUI!E{cui_start}:E{cui_end},"*FONCOR*",Cartera_CUI!N{cui_start}:N{cui_end})', '"S/" #,##0.00'),
        (7, 8, "% AVANCE FONCOR", f'=IFERROR(SUMIF(Cartera_CUI!E{cui_start}:E{cui_end},"*FONCOR*",Cartera_CUI!Q{cui_start}:Q{cui_end})/E9,0)', "0.0%"),
        (9, 10, "INVERSIONES CON ALERTA", f'=COUNTIF(Cartera_CUI!Y{cui_start}:Y{cui_end},"<>{ALERTA_NORMAL}")', "#,##0"),
    ]
    for c1, c2, lbl, formula, num_fmt in kpi_cards_2:
        _write_merged_banner(
            ws_res, 8, c1, c2, lbl,
            Font(name="Segoe UI", size=8.5, bold=True, color="1B365D"),
            fill=FILL_TOTAL, border=BORDER_DATA,
            alignment=Alignment(horizontal="center", vertical="center", wrap_text=True),
        )
        _write_merged_banner(
            ws_res, 9, c1, c2, formula,
            Font(name="Segoe UI", size=11, bold=True, color="0F172A"),
            fill=PatternFill("solid", fgColor="FFFFFF"), border=BORDER_DATA,
            alignment=Alignment(horizontal="center", vertical="center"),
        )
        ws_res.cell(row=9, column=c1).number_format = num_fmt

    # Tabla 1: Ejecución por Función / Sector
    r = 11
    _write_merged_banner(
        ws_res, r, 1, 10, "1. EJECUCIÓN PRESUPUESTAL POR FUNCIÓN / SECTOR",
        FONT_SECTION, fill=FILL_SUBHDR, border=BORDER_HEADER,
        alignment=Alignment(horizontal="left", vertical="center"), height=22,
    )
    r += 1
    sec_headers = [
        "Función / Sector", "N° Inv.", "PIA", "PIM", "Certificación",
        "Compromiso Anual", "Devengado", "% Certificación", "% Avance PIM", "Saldo por Devengar",
    ]
    _write_table_headers(ws_res, r, sec_headers)
    sec_start = r + 1
    sec_df = aggs["sector"]
    for i, srow in enumerate(sec_df.itertuples(index=False)):
        rr = sec_start + i
        ws_res.row_dimensions[rr].height = 20
        z_fill = FILL_ZEBRA if i % 2 == 1 else None
        formulas = [
            srow.Funcion_Sector,
            f"=COUNTIF(Cartera_CUI!$D${cui_start}:$D${cui_end},A{rr})",
            f"=SUMIF(Cartera_CUI!$D${cui_start}:$D${cui_end},A{rr},Cartera_CUI!$M${cui_start}:$M${cui_end})",
            f"=SUMIF(Cartera_CUI!$D${cui_start}:$D${cui_end},A{rr},Cartera_CUI!$N${cui_start}:$N${cui_end})",
            f"=SUMIF(Cartera_CUI!$D${cui_start}:$D${cui_end},A{rr},Cartera_CUI!$O${cui_start}:$O${cui_end})",
            f"=SUMIF(Cartera_CUI!$D${cui_start}:$D${cui_end},A{rr},Cartera_CUI!$P${cui_start}:$P${cui_end})",
            f"=SUMIF(Cartera_CUI!$D${cui_start}:$D${cui_end},A{rr},Cartera_CUI!$Q${cui_start}:$Q${cui_end})",
            f"=IFERROR(E{rr}/D{rr},0)",
            f"=IFERROR(G{rr}/D{rr},0)",
            f"=D{rr}-G{rr}",
        ]
        for c_idx, val in enumerate(formulas, start=1):
            c = ws_res.cell(row=rr, column=c_idx, value=val)
            c.font = FONT_DATA_BOLD if c_idx == 1 else FONT_DATA
            c.border = BORDER_DATA
            if z_fill:
                c.fill = z_fill
            if c_idx == 1:
                c.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx == 2:
                c.number_format = "#,##0"
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx in (8, 9):
                c.number_format = "0.0%"
                c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.number_format = '"S/" #,##0.00'
                c.alignment = Alignment(horizontal="right", vertical="center")
        _apply_semaforo_style(ws_res.cell(row=rr, column=9), float(srow.pct_avance_pim), float(srow.pim))

    sec_end = sec_start + len(sec_df) - 1
    sec_tot = sec_end + 1
    ws_res.row_dimensions[sec_tot].height = 22
    tot_vals = [
        "TOTAL GENERAL",
        f"=SUM(B{sec_start}:B{sec_end})",
        f"=SUM(C{sec_start}:C{sec_end})",
        f"=SUM(D{sec_start}:D{sec_end})",
        f"=SUM(E{sec_start}:E{sec_end})",
        f"=SUM(F{sec_start}:F{sec_end})",
        f"=SUM(G{sec_start}:G{sec_end})",
        f"=IFERROR(E{sec_tot}/D{sec_tot},0)",
        f"=IFERROR(G{sec_tot}/D{sec_tot},0)",
        f"=SUM(J{sec_start}:J{sec_end})",
    ]
    for c_idx, val in enumerate(tot_vals, start=1):
        c = ws_res.cell(row=sec_tot, column=c_idx, value=val)
        c.font = FONT_TOTAL
        c.fill = FILL_TOTAL
        c.border = BORDER_TOTAL
        if c_idx == 1:
            c.alignment = Alignment(horizontal="left", vertical="center")
        elif c_idx == 2:
            c.number_format = "#,##0"
            c.alignment = Alignment(horizontal="center", vertical="center")
        elif c_idx in (8, 9):
            c.number_format = "0.0%"
            c.alignment = Alignment(horizontal="right", vertical="center")
        else:
            c.number_format = '"S/" #,##0.00'
            c.alignment = Alignment(horizontal="right", vertical="center")

    # Tabla 2: Ejecución por UEI
    r = sec_tot + 2
    _write_merged_banner(
        ws_res, r, 1, 10, "2. EJECUCIÓN POR UNIDAD EJECUTORA DE INVERSIONES (UEI)",
        FONT_SECTION, fill=FILL_SUBHDR, border=BORDER_HEADER,
        alignment=Alignment(horizontal="left", vertical="center"), height=22,
    )
    r += 1
    _write_table_headers(ws_res, r, ["UEI"] + sec_headers[1:])
    uei_start = r + 1
    uei_df = aggs["uei"]
    for i, urow in enumerate(uei_df.itertuples(index=False)):
        rr = uei_start + i
        ws_res.row_dimensions[rr].height = 20
        z_fill = FILL_ZEBRA if i % 2 == 1 else None
        formulas = [
            urow.UEI,
            f"=COUNTIF(Cartera_CUI!$H${cui_start}:$H${cui_end},A{rr})",
            f"=SUMIF(Cartera_CUI!$H${cui_start}:$H${cui_end},A{rr},Cartera_CUI!$M${cui_start}:$M${cui_end})",
            f"=SUMIF(Cartera_CUI!$H${cui_start}:$H${cui_end},A{rr},Cartera_CUI!$N${cui_start}:$N${cui_end})",
            f"=SUMIF(Cartera_CUI!$H${cui_start}:$H${cui_end},A{rr},Cartera_CUI!$O${cui_start}:$O${cui_end})",
            f"=SUMIF(Cartera_CUI!$H${cui_start}:$H${cui_end},A{rr},Cartera_CUI!$P${cui_start}:$P${cui_end})",
            f"=SUMIF(Cartera_CUI!$H${cui_start}:$H${cui_end},A{rr},Cartera_CUI!$Q${cui_start}:$Q${cui_end})",
            f"=IFERROR(E{rr}/D{rr},0)",
            f"=IFERROR(G{rr}/D{rr},0)",
            f"=D{rr}-G{rr}",
        ]
        for c_idx, val in enumerate(formulas, start=1):
            c = ws_res.cell(row=rr, column=c_idx, value=val)
            c.font = FONT_DATA_BOLD if c_idx == 1 else FONT_DATA
            c.border = BORDER_DATA
            if z_fill:
                c.fill = z_fill
            if c_idx == 1:
                c.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx == 2:
                c.number_format = "#,##0"
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx in (8, 9):
                c.number_format = "0.0%"
                c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.number_format = '"S/" #,##0.00'
                c.alignment = Alignment(horizontal="right", vertical="center")
        _apply_semaforo_style(ws_res.cell(row=rr, column=9), float(urow.pct_avance_pim), float(urow.pim))

    uei_end = uei_start + len(uei_df) - 1
    uei_tot = uei_end + 1
    ws_res.row_dimensions[uei_tot].height = 22
    for c_idx, val in enumerate(
        [
            "TOTAL GENERAL",
            f"=SUM(B{uei_start}:B{uei_end})",
            f"=SUM(C{uei_start}:C{uei_end})",
            f"=SUM(D{uei_start}:D{uei_end})",
            f"=SUM(E{uei_start}:E{uei_end})",
            f"=SUM(F{uei_start}:F{uei_end})",
            f"=SUM(G{uei_start}:G{uei_end})",
            f"=IFERROR(E{uei_tot}/D{uei_tot},0)",
            f"=IFERROR(G{uei_tot}/D{uei_tot},0)",
            f"=SUM(J{uei_start}:J{uei_end})",
        ],
        start=1,
    ):
        c = ws_res.cell(row=uei_tot, column=c_idx, value=val)
        c.font = FONT_TOTAL
        c.fill = FILL_TOTAL
        c.border = BORDER_TOTAL
        if c_idx == 1:
            c.alignment = Alignment(horizontal="left", vertical="center")
        elif c_idx == 2:
            c.number_format = "#,##0"
            c.alignment = Alignment(horizontal="center", vertical="center")
        elif c_idx in (8, 9):
            c.number_format = "0.0%"
            c.alignment = Alignment(horizontal="right", vertical="center")
        else:
            c.number_format = '"S/" #,##0.00'
            c.alignment = Alignment(horizontal="right", vertical="center")

    # Tabla 3: Distribución por Semáforo y Alertas de Cuello de Botella
    r = uei_tot + 2
    _write_merged_banner(
        ws_res, r, 1, 10, "3. DISTRIBUCIÓN POR SEMÁFORO DE EJECUCIÓN Y ALERTAS DE CUELLO DE BOTELLA",
        FONT_SECTION, fill=FILL_SUBHDR, border=BORDER_HEADER,
        alignment=Alignment(horizontal="left", vertical="center"), height=22,
    )
    r += 1
    ale_headers = [
        "Clasificación / Alerta", "N° Inv.", "% Cartera", "PIM", "% del PIM",
        "Devengado", "% Avance PIM", "Saldo por Devengar", "Prioridad OPMI", "Acción Clave",
    ]
    _write_table_headers(ws_res, r, ale_headers)
    sem_start = r + 1
    sem_df = aggs["semaforo"]
    for i, sm in enumerate(sem_df.itertuples(index=False)):
        rr = sem_start + i
        ws_res.row_dimensions[rr].height = 20
        prio = "Monitoreo" if sm.Semaforo == SEMAFORO_OPTIMO else ("Preventiva" if sm.Semaforo == SEMAFORO_RIESGO else "Alta")
        vals = [
            sm.Semaforo,
            f"=COUNTIF(Cartera_CUI!$X${cui_start}:$X${cui_end},A{rr})",
            f"=IFERROR(B{rr}/COUNTA(Cartera_CUI!$A${cui_start}:$A${cui_end}),0)",
            f"=SUMIF(Cartera_CUI!$X${cui_start}:$X${cui_end},A{rr},Cartera_CUI!$N${cui_start}:$N${cui_end})",
            f"=IFERROR(D{rr}/$C$6,0)",
            f"=SUMIF(Cartera_CUI!$X${cui_start}:$X${cui_end},A{rr},Cartera_CUI!$Q${cui_start}:$Q${cui_end})",
            f"=IFERROR(F{rr}/D{rr},0)",
            f"=D{rr}-F{rr}",
            prio,
            "Consolidación de cierre" if prio == "Monitoreo" else "Acelerar valorizaciones y CCP",
        ]
        for c_idx, val in enumerate(vals, start=1):
            c = ws_res.cell(row=rr, column=c_idx, value=val)
            c.font = FONT_DATA
            c.border = BORDER_DATA
            if c_idx == 1:
                c.alignment = Alignment(horizontal="left", vertical="center")
                if sm.Semaforo == SEMAFORO_OPTIMO:
                    c.fill, c.font = FILL_GREEN, FONT_GREEN
                elif sm.Semaforo == SEMAFORO_RIESGO:
                    c.fill, c.font = FILL_AMBER, FONT_AMBER
                else:
                    c.fill, c.font = FILL_RED, FONT_RED
            elif c_idx == 2:
                c.number_format = "#,##0"
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx in (3, 5, 7):
                c.number_format = "0.0%"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx in (4, 6, 8):
                c.number_format = '"S/" #,##0.00'
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 9:
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")

    r_al = sem_start + len(sem_df) + 1
    _write_merged_banner(
        ws_res, r_al - 1, 1, 10, "DETALLE DE ALERTAS DE CUELLO DE BOTELLA",
        FONT_HEADER, fill=FILL_HEADER, border=BORDER_HEADER,
        alignment=Alignment(horizontal="left", vertical="center"), height=20,
    )
    ale_df = aggs["alertas"]
    al_start = r_al
    for i, ar in enumerate(ale_df.itertuples(index=False)):
        rr = al_start + i
        ws_res.row_dimensions[rr].height = 24
        prio = (
            "Normal" if ar.Alerta_Cuello_Botella == ALERTA_NORMAL
            else ("Crítica" if ar.Alerta_Cuello_Botella in (ALERTA_SIN_DEVENGADO, ALERTA_PARALIZADA) else "Alta")
        )
        vals = [
            ar.Alerta_Cuello_Botella,
            f"=COUNTIF(Cartera_CUI!$Y${cui_start}:$Y${cui_end},A{rr})",
            f"=IFERROR(B{rr}/COUNTA(Cartera_CUI!$A${cui_start}:$A${cui_end}),0)",
            f"=SUMIF(Cartera_CUI!$Y${cui_start}:$Y${cui_end},A{rr},Cartera_CUI!$N${cui_start}:$N${cui_end})",
            f"=IFERROR(D{rr}/$C$6,0)",
            f"=SUMIF(Cartera_CUI!$Y${cui_start}:$Y${cui_end},A{rr},Cartera_CUI!$Q${cui_start}:$Q${cui_end})",
            f"=IFERROR(F{rr}/D{rr},0)",
            f"=D{rr}-F{rr}",
            prio,
            ACCIONES_RECOMENDADAS.get(ar.Alerta_Cuello_Botella, ""),
        ]
        for c_idx, val in enumerate(vals, start=1):
            c = ws_res.cell(row=rr, column=c_idx, value=val)
            c.font = FONT_DATA
            c.border = BORDER_DATA
            if c_idx == 1:
                c.alignment = Alignment(horizontal="left", vertical="center")
                if ar.Alerta_Cuello_Botella in (ALERTA_SIN_DEVENGADO, ALERTA_PARALIZADA):
                    c.fill, c.font = FILL_RED, FONT_RED
                elif ar.Alerta_Cuello_Botella == ALERTA_NORMAL:
                    c.fill, c.font = FILL_GREEN, FONT_GREEN
                else:
                    c.fill, c.font = FILL_AMBER, FONT_AMBER
            elif c_idx == 2:
                c.number_format = "#,##0"
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx in (3, 5, 7):
                c.number_format = "0.0%"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx in (4, 6, 8):
                c.number_format = '"S/" #,##0.00'
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 9:
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    al_end = al_start + len(ale_df) - 1
    al_tot = al_end + 1
    ws_res.row_dimensions[al_tot].height = 22
    for c_idx, val in enumerate(
        [
            "TOTAL ALERTAS / CARTERA",
            f"=SUM(B{al_start}:B{al_end})",
            f"=SUM(C{al_start}:C{al_end})",
            f"=SUM(D{al_start}:D{al_end})",
            f"=SUM(E{al_start}:E{al_end})",
            f"=SUM(F{al_start}:F{al_end})",
            f"=IFERROR(F{al_tot}/D{al_tot},0)",
            f"=SUM(H{al_start}:H{al_end})",
            "—", "—",
        ],
        start=1,
    ):
        c = ws_res.cell(row=al_tot, column=c_idx, value=val)
        c.font = FONT_TOTAL
        c.fill = FILL_TOTAL
        c.border = BORDER_TOTAL
        if c_idx == 1:
            c.alignment = Alignment(horizontal="left", vertical="center")
        elif c_idx == 2:
            c.number_format = "#,##0"
            c.alignment = Alignment(horizontal="center", vertical="center")
        elif c_idx in (3, 5, 7):
            c.number_format = "0.0%"
            c.alignment = Alignment(horizontal="right", vertical="center")
        elif c_idx in (4, 6, 8):
            c.number_format = '"S/" #,##0.00'
            c.alignment = Alignment(horizontal="right", vertical="center")
        else:
            c.alignment = Alignment(horizontal="center", vertical="center")

    ws_res.freeze_panes = "A4"
    _safe_autofit_columns(ws_res, override_widths={1: 36, 10: 44})

    # ------------------------------------------------------------------
    # Hoja 2: Provincias_y_Fuentes
    # ------------------------------------------------------------------
    ws_pf.views.sheetView[0].showGridLines = True
    _write_merged_banner(
        ws_pf, 1, 1, 10,
        f"RANKING PROVINCIAL Y ANÁLISIS POR FUENTE DE FINANCIAMIENTO — {entidad.upper()}",
        FONT_TITLE, alignment=Alignment(horizontal="left", vertical="center"), height=26,
    )
    _write_merged_banner(
        ws_pf, 2, 1, 10,
        "Desagregación territorial (provincias) y foco en ejecución de recursos FONCOR mediante fórmulas dinámicas.",
        FONT_SUBTITLE, alignment=Alignment(horizontal="left", vertical="center"), height=18,
    )

    _write_merged_banner(
        ws_pf, 4, 1, 10, "1. RANKING PROVINCIAL DE EJECUCIÓN PRESUPUESTAL",
        FONT_SECTION, fill=FILL_SUBHDR, border=BORDER_HEADER,
        alignment=Alignment(horizontal="left", vertical="center"), height=22,
    )
    prov_headers = [
        "Provincia", "N° Inv.", "PIA", "PIM", "Certificación",
        "Compromiso Anual", "Devengado", "% Certificación", "% Avance PIM", "Semáforo",
    ]
    _write_table_headers(ws_pf, 5, prov_headers)
    prov_df = aggs["provincia"]
    p_start = 6
    for i, prow in enumerate(prov_df.itertuples(index=False)):
        rr = p_start + i
        ws_pf.row_dimensions[rr].height = 20
        z_fill = FILL_ZEBRA if i % 2 == 1 else None
        vals = [
            prow.Provincia,
            f"=COUNTIF(Cartera_CUI!$F${cui_start}:$F${cui_end},A{rr})",
            f"=SUMIF(Cartera_CUI!$F${cui_start}:$F${cui_end},A{rr},Cartera_CUI!$M${cui_start}:$M${cui_end})",
            f"=SUMIF(Cartera_CUI!$F${cui_start}:$F${cui_end},A{rr},Cartera_CUI!$N${cui_start}:$N${cui_end})",
            f"=SUMIF(Cartera_CUI!$F${cui_start}:$F${cui_end},A{rr},Cartera_CUI!$O${cui_start}:$O${cui_end})",
            f"=SUMIF(Cartera_CUI!$F${cui_start}:$F${cui_end},A{rr},Cartera_CUI!$P${cui_start}:$P${cui_end})",
            f"=SUMIF(Cartera_CUI!$F${cui_start}:$F${cui_end},A{rr},Cartera_CUI!$Q${cui_start}:$Q${cui_end})",
            f"=IFERROR(E{rr}/D{rr},0)",
            f"=IFERROR(G{rr}/D{rr},0)",
            f'=IF(D{rr}=0,"{SEMAFORO_CRITICO}",IF(I{rr}>=0.75,"{SEMAFORO_OPTIMO}",IF(I{rr}>=0.4,"{SEMAFORO_RIESGO}","{SEMAFORO_CRITICO}")))',
        ]
        for c_idx, val in enumerate(vals, start=1):
            c = ws_pf.cell(row=rr, column=c_idx, value=val)
            c.font = FONT_DATA_BOLD if c_idx == 1 else FONT_DATA
            c.border = BORDER_DATA
            if z_fill:
                c.fill = z_fill
            if c_idx == 1:
                c.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx == 2:
                c.number_format = "#,##0"
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx in (8, 9):
                c.number_format = "0.0%"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 10:
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.number_format = '"S/" #,##0.00'
                c.alignment = Alignment(horizontal="right", vertical="center")
        _apply_semaforo_style(ws_pf.cell(row=rr, column=9), float(prow.pct_avance_pim), float(prow.pim))
        _apply_semaforo_style(ws_pf.cell(row=rr, column=10), float(prow.pct_avance_pim), float(prow.pim))

    p_end = p_start + len(prov_df) - 1
    p_tot = p_end + 1
    ws_pf.row_dimensions[p_tot].height = 22
    for c_idx, val in enumerate(
        [
            "TOTAL GENERAL",
            f"=SUM(B{p_start}:B{p_end})", f"=SUM(C{p_start}:C{p_end})", f"=SUM(D{p_start}:D{p_end})",
            f"=SUM(E{p_start}:E{p_end})", f"=SUM(F{p_start}:F{p_end})", f"=SUM(G{p_start}:G{p_end})",
            f"=IFERROR(E{p_tot}/D{p_tot},0)", f"=IFERROR(G{p_tot}/D{p_tot},0)", "—",
        ],
        start=1,
    ):
        c = ws_pf.cell(row=p_tot, column=c_idx, value=val)
        c.font = FONT_TOTAL
        c.fill = FILL_TOTAL
        c.border = BORDER_TOTAL
        if c_idx == 1:
            c.alignment = Alignment(horizontal="left", vertical="center")
        elif c_idx == 2:
            c.number_format = "#,##0"
            c.alignment = Alignment(horizontal="center", vertical="center")
        elif c_idx in (8, 9):
            c.number_format = "0.0%"
            c.alignment = Alignment(horizontal="right", vertical="center")
        elif c_idx == 10:
            c.alignment = Alignment(horizontal="center", vertical="center")
        else:
            c.number_format = '"S/" #,##0.00'
            c.alignment = Alignment(horizontal="right", vertical="center")

    # Tabla 2: Fuentes de Financiamiento (Foco FONCOR)
    rf = p_tot + 2
    _write_merged_banner(
        ws_pf, rf, 1, 10, "2. DESEMPEÑO POR FUENTE DE FINANCIAMIENTO (FOCO FONCOR)",
        FONT_SECTION, fill=FILL_SUBHDR, border=BORDER_HEADER,
        alignment=Alignment(horizontal="left", vertical="center"), height=22,
    )
    rf += 1
    _write_table_headers(ws_pf, rf, ["Fuente de Financiamiento"] + prov_headers[1:-1] + ["Saldo por Devengar"])
    f_start = rf + 1
    fte_df = aggs["fuente"]
    for i, frow in enumerate(fte_df.itertuples(index=False)):
        rr = f_start + i
        ws_pf.row_dimensions[rr].height = 20
        is_foncor = "FONCOR" in str(frow.Fuente_Financiamiento).upper()
        row_fill = PatternFill("solid", fgColor="FEF3C7") if is_foncor else (FILL_ZEBRA if i % 2 == 1 else None)
        vals = [
            frow.Fuente_Financiamiento,
            f"=COUNTIF(Cartera_CUI!$E${cui_start}:$E${cui_end},A{rr})",
            f"=SUMIF(Cartera_CUI!$E${cui_start}:$E${cui_end},A{rr},Cartera_CUI!$M${cui_start}:$M${cui_end})",
            f"=SUMIF(Cartera_CUI!$E${cui_start}:$E${cui_end},A{rr},Cartera_CUI!$N${cui_start}:$N${cui_end})",
            f"=SUMIF(Cartera_CUI!$E${cui_start}:$E${cui_end},A{rr},Cartera_CUI!$O${cui_start}:$O${cui_end})",
            f"=SUMIF(Cartera_CUI!$E${cui_start}:$E${cui_end},A{rr},Cartera_CUI!$P${cui_start}:$P${cui_end})",
            f"=SUMIF(Cartera_CUI!$E${cui_start}:$E${cui_end},A{rr},Cartera_CUI!$Q${cui_start}:$Q${cui_end})",
            f"=IFERROR(E{rr}/D{rr},0)",
            f"=IFERROR(G{rr}/D{rr},0)",
            f"=D{rr}-G{rr}",
        ]
        for c_idx, val in enumerate(vals, start=1):
            c = ws_pf.cell(row=rr, column=c_idx, value=val)
            c.font = FONT_DATA_BOLD if (c_idx == 1 or is_foncor) else FONT_DATA
            c.border = BORDER_DATA
            if row_fill:
                c.fill = row_fill
            if c_idx == 1:
                c.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx == 2:
                c.number_format = "#,##0"
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx in (8, 9):
                c.number_format = "0.0%"
                c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.number_format = '"S/" #,##0.00'
                c.alignment = Alignment(horizontal="right", vertical="center")
        _apply_semaforo_style(ws_pf.cell(row=rr, column=9), float(frow.pct_avance_pim), float(frow.pim))

    f_end = f_start + len(fte_df) - 1
    f_tot = f_end + 1
    ws_pf.row_dimensions[f_tot].height = 22
    for c_idx, val in enumerate(
        [
            "TOTAL GENERAL",
            f"=SUM(B{f_start}:B{f_end})", f"=SUM(C{f_start}:C{f_end})", f"=SUM(D{f_start}:D{f_end})",
            f"=SUM(E{f_start}:E{f_end})", f"=SUM(F{f_start}:F{f_end})", f"=SUM(G{f_start}:G{f_end})",
            f"=IFERROR(E{f_tot}/D{f_tot},0)", f"=IFERROR(G{f_tot}/D{f_tot},0)", f"=SUM(J{f_start}:J{f_end})",
        ],
        start=1,
    ):
        c = ws_pf.cell(row=f_tot, column=c_idx, value=val)
        c.font = FONT_TOTAL
        c.fill = FILL_TOTAL
        c.border = BORDER_TOTAL
        if c_idx == 1:
            c.alignment = Alignment(horizontal="left", vertical="center")
        elif c_idx == 2:
            c.number_format = "#,##0"
            c.alignment = Alignment(horizontal="center", vertical="center")
        elif c_idx in (8, 9):
            c.number_format = "0.0%"
            c.alignment = Alignment(horizontal="right", vertical="center")
        else:
            c.number_format = '"S/" #,##0.00'
            c.alignment = Alignment(horizontal="right", vertical="center")

    # Tabla 3: Matriz cruzada Provincia x Fuente (PIM con SUMIFS)
    fuentes_list = fte_df["Fuente_Financiamiento"].tolist()
    mat_cols = 2 + len(fuentes_list)
    rm = f_tot + 2
    _write_merged_banner(
        ws_pf, rm, 1, mat_cols, "3. MATRIZ PROVINCIA × FUENTE DE FINANCIAMIENTO (PIM EN SOLES — SUMIFS)",
        FONT_SECTION, fill=FILL_SUBHDR, border=BORDER_HEADER,
        alignment=Alignment(horizontal="left", vertical="center"), height=22,
    )
    rm += 1
    _write_table_headers(ws_pf, rm, ["Provincia"] + fuentes_list + ["Total PIM"])
    m_start = rm + 1
    for i, prow in enumerate(prov_df.itertuples(index=False)):
        rr = m_start + i
        ws_pf.row_dimensions[rr].height = 20
        z_fill = FILL_ZEBRA if i % 2 == 1 else None
        c0 = ws_pf.cell(row=rr, column=1, value=prow.Provincia)
        c0.font = FONT_DATA_BOLD
        c0.border = BORDER_DATA
        c0.alignment = Alignment(horizontal="left", vertical="center")
        if z_fill:
            c0.fill = z_fill
        for j, fn in enumerate(fuentes_list, start=2):
            hdr_l = get_column_letter(j)
            c = ws_pf.cell(
                row=rr, column=j,
                value=f"=SUMIFS(Cartera_CUI!$N${cui_start}:$N${cui_end},Cartera_CUI!$F${cui_start}:$F${cui_end},$A{rr},Cartera_CUI!$E${cui_start}:$E${cui_end},{hdr_l}${rm})",
            )
            c.font = FONT_DATA
            c.border = BORDER_DATA
            c.number_format = '"S/" #,##0.00'
            c.alignment = Alignment(horizontal="right", vertical="center")
            if z_fill:
                c.fill = z_fill
        last_src_l = get_column_letter(1 + len(fuentes_list))
        ct = ws_pf.cell(row=rr, column=mat_cols, value=f"=SUM(B{rr}:{last_src_l}{rr})")
        ct.font = FONT_DATA_BOLD
        ct.border = BORDER_DATA
        ct.number_format = '"S/" #,##0.00'
        ct.alignment = Alignment(horizontal="right", vertical="center")
        if z_fill:
            ct.fill = z_fill

    m_end = m_start + len(prov_df) - 1
    m_tot = m_end + 1
    ws_pf.row_dimensions[m_tot].height = 22
    c_lbl = ws_pf.cell(row=m_tot, column=1, value="TOTAL GENERAL")
    c_lbl.font, c_lbl.fill, c_lbl.border = FONT_TOTAL, FILL_TOTAL, BORDER_TOTAL
    for j in range(2, mat_cols + 1):
        col_l = get_column_letter(j)
        c = ws_pf.cell(row=m_tot, column=j, value=f"=SUM({col_l}{m_start}:{col_l}{m_end})")
        c.font, c.fill, c.border = FONT_TOTAL, FILL_TOTAL, BORDER_TOTAL
        c.number_format = '"S/" #,##0.00'
        c.alignment = Alignment(horizontal="right", vertical="center")

    ws_pf.freeze_panes = "B6"
    ws_pf.auto_filter.ref = f"A5:J{p_end}"
    _safe_autofit_columns(ws_pf, override_widths={1: 28, 10: 22})

    # ------------------------------------------------------------------
    # Hoja 4: Alertas_Criticas
    # ------------------------------------------------------------------
    crit_df = aggs["criticos"]
    ale_cols = [
        "CUI", "SNIP", "Nombre de la Inversión", "Sector", "Fuente",
        "Provincia", "UEI", "Fase / Estado", "PIM", "Certificación",
        "Devengado", "% Avance PIM", "Saldo por Devengar",
        "Semáforo", "Alerta Cuello de Botella", "Acción Recomendada OPMI",
    ]
    ws_ale.views.sheetView[0].showGridLines = True
    _write_merged_banner(
        ws_ale, 1, 1, len(ale_cols),
        f"ALERTAS CRÍTICAS Y CUELLOS DE BOTELLA PRIORIZADOS — {entidad.upper()}",
        FONT_TITLE, alignment=Alignment(horizontal="left", vertical="center"), height=26,
    )
    _write_merged_banner(
        ws_ale, 2, 1, len(ale_cols),
        f"Inversiones priorizadas con riesgo de ejecución ({len(crit_df)} de {n_rows} CUIs). Ordenadas por severidad y saldo por devengar.",
        FONT_SUBTITLE, alignment=Alignment(horizontal="left", vertical="center"), height=18,
    )
    ws_ale.row_dimensions[3].height = 6
    _write_table_headers(ws_ale, 4, ale_cols)

    a_start = 5
    for idx, crow in enumerate(crit_df.itertuples(index=False), start=a_start):
        ws_ale.row_dimensions[idx].height = 28
        z_fill = FILL_ZEBRA if idx % 2 == 0 else None
        accion = ACCIONES_RECOMENDADAS.get(crow.Alerta_Cuello_Botella, "")
        vals = [
            crow.CUI, crow.SNIP, crow.Nombre_Inversion, crow.Funcion_Sector,
            crow.Fuente_Financiamiento, crow.Provincia, crow.UEI, crow.Fase_Estado,
            float(crow.PIM), float(crow.Certificacion), float(crow.Devengado),
            f"=IFERROR(K{idx}/I{idx},0)",
            f"=I{idx}-K{idx}",
            f'=IF(I{idx}=0,"{SEMAFORO_CRITICO}",IF(L{idx}>=0.75,"{SEMAFORO_OPTIMO}",IF(L{idx}>=0.4,"{SEMAFORO_RIESGO}","{SEMAFORO_CRITICO}")))',
            crow.Alerta_Cuello_Botella,
            accion,
        ]
        for c_idx, val in enumerate(vals, start=1):
            c = ws_ale.cell(row=idx, column=c_idx, value=val)
            c.font = FONT_DATA
            c.border = BORDER_DATA
            if z_fill:
                c.fill = z_fill
            if c_idx in (1, 2):
                c.number_format = "@"
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx in (3, 16):
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            elif c_idx in (9, 10, 11, 13):
                c.number_format = '"S/" #,##0.00'
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 12:
                c.number_format = "0.0%"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 14:
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")

        _apply_semaforo_style(ws_ale.cell(row=idx, column=12), float(crow.Pct_Avance_PIM), float(crow.PIM))
        _apply_semaforo_style(ws_ale.cell(row=idx, column=14), float(crow.Pct_Avance_PIM), float(crow.PIM))
        al_cell = ws_ale.cell(row=idx, column=15)
        if crow.Alerta_Cuello_Botella in (ALERTA_SIN_DEVENGADO, ALERTA_PARALIZADA):
            al_cell.fill, al_cell.font = FILL_RED, FONT_RED
        else:
            al_cell.fill, al_cell.font = FILL_AMBER, FONT_AMBER

    a_end = a_start + len(crit_df) - 1
    if len(crit_df) > 0:
        a_tot = a_end + 1
        ws_ale.row_dimensions[a_tot].height = 22
        _write_merged_banner(
            ws_ale, a_tot, 1, 8,
            f"TOTAL INVERSIONES EN ALERTA ({len(crit_df)} CUIs)",
            FONT_TOTAL, fill=FILL_TOTAL, border=BORDER_TOTAL,
            alignment=Alignment(horizontal="right", vertical="center"),
        )
        for col_idx in (9, 10, 11, 13):
            col_l = get_column_letter(col_idx)
            c = ws_ale.cell(row=a_tot, column=col_idx, value=f"=SUM({col_l}{a_start}:{col_l}{a_end})")
            c.font, c.fill, c.border = FONT_TOTAL, FILL_TOTAL, BORDER_TOTAL
            c.number_format = '"S/" #,##0.00'
            c.alignment = Alignment(horizontal="right", vertical="center")
        cp = ws_ale.cell(row=a_tot, column=12, value=f"=IFERROR(K{a_tot}/I{a_tot},0)")
        cp.font, cp.fill, cp.border = FONT_TOTAL, FILL_TOTAL, BORDER_TOTAL
        cp.number_format = "0.0%"
        cp.alignment = Alignment(horizontal="right", vertical="center")
        for col_idx in (14, 15, 16):
            c = ws_ale.cell(row=a_tot, column=col_idx, value="—")
            c.font, c.fill, c.border = FONT_TOTAL, FILL_TOTAL, BORDER_TOTAL
            c.alignment = Alignment(horizontal="center", vertical="center")

        ws_ale.auto_filter.ref = f"A4:{get_column_letter(len(ale_cols))}{a_end}"

    ws_ale.freeze_panes = "D5"
    _safe_autofit_columns(ws_ale, override_widths={1: 12, 2: 11, 3: 44, 14: 22, 15: 32, 16: 46})

    wb.save(out_xlsx)


# ---------------------------------------------------------------------------
# 4. Dashboard interactivo HTML5 offline autocontenido
# ---------------------------------------------------------------------------
def generate_html_dashboard(
    df: pd.DataFrame,
    out_html: Path,
    entidad: str,
    meta: Dict[str, Any],
) -> None:
    out_html.parent.mkdir(parents=True, exist_ok=True)
    fecha_str = datetime.now().strftime("%d/%m/%Y %H:%M")

    records = []
    for row in df.itertuples(index=False):
        records.append(
            {
                "cui": str(row.CUI),
                "snip": str(row.SNIP),
                "nombre": str(row.Nombre_Inversion),
                "sector": str(row.Funcion_Sector),
                "fuente": str(row.Fuente_Financiamiento),
                "provincia": str(row.Provincia),
                "distrito": str(row.Distrito),
                "uei": str(row.UEI),
                "tipo": str(row.Tipo_Inversion),
                "fase": str(row.Fase_Estado),
                "costo": round(float(row.Costo_Actualizado), 2),
                "dev_ant": round(float(row.Devengado_Acum_Ant), 2),
                "pia": round(float(row.PIA), 2),
                "pim": round(float(row.PIM), 2),
                "cert": round(float(row.Certificacion), 2),
                "comp": round(float(row.Compromiso_Anual), 2),
                "dev": round(float(row.Devengado), 2),
                "pct_cert": round(float(row.Pct_Certificacion), 6),
                "pct_comp": round(float(row.Pct_Compromiso), 6),
                "pct_dev": round(float(row.Pct_Avance_PIM), 6),
                "saldo_cert": round(float(row.Saldo_Por_Certificar), 2),
                "saldo_dev": round(float(row.Saldo_Por_Devengar), 2),
                "saldo_tot": round(float(row.Saldo_Inversion_Total), 2),
                "semaforo": str(row.Semaforo),
                "alerta": str(row.Alerta_Cuello_Botella),
            }
        )

    payload_json = json.dumps(records, ensure_ascii=False).replace("</", "<\\/")
    entidad_esc = html.escape(entidad)
    archivo_esc = html.escape(str(meta.get("nombre_archivo", "")))

    html_doc = f"""<!DOCTYPE html>
<html lang="es" data-theme="light">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Dashboard OPMI / Invierte.pe — {entidad_esc}</title>
<style>
  :root {{
    --bg: #f1f5f9;
    --surface: #ffffff;
    --surface-alt: #f8fafc;
    --text: #0f172a;
    --muted: #475569;
    --border: #cbd5e1;
    --navy: #1b365d;
    --steel: #2b579a;
    --teal: #0f766e;
    --green-bg: #d4edda;
    --green-tx: #155724;
    --amber-bg: #fff3cd;
    --amber-tx: #856404;
    --red-bg: #f8d7da;
    --red-tx: #721c24;
    --shadow: 0 2px 10px rgba(15, 23, 42, 0.06);
  }}
  [data-theme="dark"] {{
    --bg: #0f172a;
    --surface: #1e293b;
    --surface-alt: #0f172a;
    --text: #f1f5f9;
    --muted: #94a3b8;
    --border: #334155;
    --navy: #3b82f6;
    --steel: #60a5fa;
    --teal: #14b8a6;
    --green-bg: rgba(22, 163, 74, 0.22);
    --green-tx: #86efac;
    --amber-bg: rgba(217, 119, 6, 0.22);
    --amber-tx: #fcd34d;
    --red-bg: rgba(220, 38, 38, 0.22);
    --red-tx: #fca5a5;
    --shadow: 0 4px 16px rgba(0, 0, 0, 0.35);
  }}
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0;
    font-family: "Segoe UI", system-ui, -apple-system, Arial, sans-serif;
    background: var(--bg);
    color: var(--text);
    font-size: 14px;
    line-height: 1.45;
  }}
  header {{
    background: linear-gradient(135deg, #1b365d 0%, #2b579a 100%);
    color: #fff;
    padding: 18px 26px;
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
    box-shadow: 0 3px 12px rgba(27, 54, 93, 0.25);
  }}
  header h1 {{ margin: 0; font-size: 20px; font-weight: 700; letter-spacing: 0.2px; }}
  header p {{ margin: 4px 0 0; font-size: 12.5px; color: #dbeafe; }}
  .hdr-actions {{ display: flex; gap: 10px; align-items: center; flex-wrap: wrap; }}
  button, .btn {{
    cursor: pointer;
    border: 1px solid rgba(255,255,255,0.35);
    background: rgba(255,255,255,0.14);
    color: #fff;
    padding: 7px 13px;
    border-radius: 7px;
    font-size: 12.5px;
    font-weight: 600;
    transition: all 0.15s ease;
  }}
  button:hover {{ background: rgba(255,255,255,0.26); }}
  .btn-primary {{ background: #0f766e; border-color: #0d9488; }}
  .btn-primary:hover {{ background: #115e59; }}
  .btn-light {{
    background: var(--surface);
    color: var(--text);
    border: 1px solid var(--border);
  }}
  .btn-light:hover {{ border-color: var(--steel); }}
  .btn-foncor {{
    background: #d97706;
    border-color: #b45309;
    color: #fff;
  }}
  .btn-foncor.active {{
    box-shadow: 0 0 0 3px rgba(217,119,6,0.35);
    background: #b45309;
  }}
  main {{ max-width: 1520px; margin: 0 auto; padding: 18px 22px 34px; }}
  .filters {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 14px 16px;
    box-shadow: var(--shadow);
    display: grid;
    grid-template-columns: 1.8fr repeat(5, 1fr) auto;
    gap: 10px;
    align-items: end;
    margin-bottom: 16px;
  }}
  @media (max-width: 1200px) {{
    .filters {{ grid-template-columns: repeat(3, 1fr); }}
  }}
  @media (max-width: 720px) {{
    .filters {{ grid-template-columns: 1fr; }}
  }}
  .fg label {{
    display: block;
    font-size: 11px;
    font-weight: 700;
    text-transform: uppercase;
    color: var(--muted);
    margin-bottom: 4px;
    letter-spacing: 0.4px;
  }}
  .fg input, .fg select {{
    width: 100%;
    padding: 7px 10px;
    border: 1px solid var(--border);
    border-radius: 6px;
    background: var(--surface-alt);
    color: var(--text);
    font-size: 13px;
  }}
  .kpi-grid {{
    display: grid;
    grid-template-columns: repeat(6, 1fr);
    gap: 12px;
    margin-bottom: 16px;
  }}
  @media (max-width: 1200px) {{ .kpi-grid {{ grid-template-columns: repeat(3, 1fr); }} }}
  @media (max-width: 640px) {{ .kpi-grid {{ grid-template-columns: repeat(2, 1fr); }} }}
  .kpi {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-top: 4px solid var(--navy);
    border-radius: 9px;
    padding: 12px 14px;
    box-shadow: var(--shadow);
  }}
  .kpi.accent-teal {{ border-top-color: var(--teal); }}
  .kpi.accent-amber {{ border-top-color: #d97706; }}
  .kpi.accent-red {{ border-top-color: #b91c1c; }}
  .kpi .k-label {{ font-size: 11px; text-transform: uppercase; font-weight: 700; color: var(--muted); }}
  .kpi .k-val {{ font-size: 19px; font-weight: 800; margin-top: 4px; color: var(--text); }}
  .kpi .k-sub {{ font-size: 11.5px; color: var(--muted); margin-top: 3px; }}
  .charts-grid {{
    display: grid;
    grid-template-columns: repeat(2, 1fr);
    gap: 14px;
    margin-bottom: 18px;
  }}
  @media (max-width: 980px) {{ .charts-grid {{ grid-template-columns: 1fr; }} }}
  .card {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 14px 16px;
    box-shadow: var(--shadow);
  }}
  .card h2 {{
    margin: 0 0 10px;
    font-size: 14.5px;
    font-weight: 700;
    color: var(--navy);
    display: flex;
    justify-content: space-between;
    align-items: center;
  }}
  .card h2 span {{ font-size: 11px; color: var(--muted); font-weight: 500; }}
  svg.chart {{ width: 100%; height: auto; display: block; }}
  .table-toolbar {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    flex-wrap: wrap;
    gap: 10px;
    margin-bottom: 10px;
  }}
  .table-wrap {{
    overflow-x: auto;
    max-height: 560px;
    overflow-y: auto;
    border: 1px solid var(--border);
    border-radius: 8px;
  }}
  table {{ width: 100%; border-collapse: collapse; font-size: 12.5px; }}
  thead th {{
    position: sticky;
    top: 0;
    z-index: 2;
    background: #1b365d;
    color: #fff;
    padding: 9px 10px;
    text-align: left;
    font-weight: 700;
    white-space: nowrap;
    cursor: pointer;
    user-select: none;
    border-bottom: 2px solid #0f172a;
  }}
  thead th:hover {{ background: #2b579a; }}
  thead th.num {{ text-align: right; }}
  tbody td {{
    padding: 8px 10px;
    border-bottom: 1px solid var(--border);
    vertical-align: top;
  }}
  tbody tr:nth-child(even) {{ background: var(--surface-alt); }}
  tbody tr:hover {{ background: rgba(43, 87, 154, 0.08); }}
  td.num {{ text-align: right; font-variant-numeric: tabular-nums; white-space: nowrap; }}
  td.cui {{ font-family: Consolas, monospace; font-weight: 700; white-space: nowrap; }}
  td.name {{ min-width: 260px; max-width: 390px; }}
  .badge {{
    display: inline-block;
    padding: 2px 8px;
    border-radius: 999px;
    font-size: 11px;
    font-weight: 700;
    white-space: nowrap;
  }}
  .b-green {{ background: var(--green-bg); color: var(--green-tx); }}
  .b-amber {{ background: var(--amber-bg); color: var(--amber-tx); }}
  .b-red {{ background: var(--red-bg); color: var(--red-tx); }}
  footer {{
    text-align: center;
    padding: 16px;
    color: var(--muted);
    font-size: 12px;
  }}
  .bar-mini {{
    width: 100%;
    height: 6px;
    background: var(--border);
    border-radius: 3px;
    margin-top: 3px;
    overflow: hidden;
  }}
  .bar-mini > div {{ height: 100%; border-radius: 3px; }}
</style>
</head>
<body>
<header>
  <div>
    <h1>Dashboard Interactivo de Cartera OPMI / Invierte.pe</h1>
    <p>{entidad_esc} &nbsp;|&nbsp; Fuente: {archivo_esc} &nbsp;|&nbsp; Generado: {fecha_str} &nbsp;|&nbsp; 100% Offline</p>
  </div>
  <div class="hdr-actions">
    <button id="btnFoncor" class="btn-foncor" type="button">★ Solo FONCOR</button>
    <button id="btnExport" class="btn-primary" type="button">⇩ Exportar CSV Filtrado</button>
    <button id="btnTheme" type="button">🌙 Tema Oscuro</button>
  </div>
</header>

<main>
  <section class="filters">
    <div class="fg">
      <label for="fSearch">Buscar CUI, SNIP o Nombre</label>
      <input id="fSearch" type="search" placeholder="Ej: 2640501, Trujillo, Hospital...">
    </div>
    <div class="fg">
      <label for="fProv">Provincia</label>
      <select id="fProv"><option value="">Todas</option></select>
    </div>
    <div class="fg">
      <label for="fSector">Función / Sector</label>
      <select id="fSector"><option value="">Todos</option></select>
    </div>
    <div class="fg">
      <label for="fFuente">Fuente Financ.</label>
      <select id="fFuente"><option value="">Todas</option></select>
    </div>
    <div class="fg">
      <label for="fSem">Semáforo</label>
      <select id="fSem"><option value="">Todos</option></select>
    </div>
    <div class="fg">
      <label for="fAlerta">Alerta Cuello de Botella</label>
      <select id="fAlerta"><option value="">Todas</option></select>
    </div>
    <div>
      <button id="btnReset" class="btn-light" type="button">↺ Limpiar</button>
    </div>
  </section>

  <section class="kpi-grid" id="kpis">
    <div class="kpi"><div class="k-label">Inversiones (CUI)</div><div class="k-val" id="kN">0</div><div class="k-sub" id="kNSub">0% de la cartera</div></div>
    <div class="kpi"><div class="k-label">PIM Vigente</div><div class="k-val" id="kPim">S/ 0</div><div class="k-sub" id="kPia">PIA: S/ 0</div></div>
    <div class="kpi accent-teal"><div class="k-label">Devengado</div><div class="k-val" id="kDev">S/ 0</div><div class="k-sub" id="kCert">% Cert: 0.0%</div></div>
    <div class="kpi accent-amber"><div class="k-label">% Avance PIM</div><div class="k-val" id="kPct">0.0%</div><div class="k-sub" id="kComp">% Comp: 0.0%</div></div>
    <div class="kpi"><div class="k-label">Saldo por Devengar</div><div class="k-val" id="kSaldo">S/ 0</div><div class="k-sub" id="kSCert">Por certificar: S/ 0</div></div>
    <div class="kpi accent-red"><div class="k-label">Alertas Activas</div><div class="k-val" id="kAlert">0</div><div class="k-sub" id="kSinDev">Sin devengado: 0</div></div>
  </section>

  <section class="charts-grid">
    <div class="card"><h2>Embudo Presupuestal <span>Millones de Soles (S/ M)</span></h2><svg id="svgFunnel" class="chart" viewBox="0 0 600 220"></svg></div>
    <div class="card"><h2>% Avance por Sector <span>Umbrales 40% / 75%</span></h2><svg id="svgSector" class="chart" viewBox="0 0 600 220"></svg></div>
    <div class="card"><h2>Ranking Provincial <span>Color por Semáforo OPMI</span></h2><svg id="svgProv" class="chart" viewBox="0 0 600 310"></svg></div>
    <div class="card"><h2>Fuentes de Financiamiento <span>% Avance y PIM (S/ M)</span></h2><svg id="svgFuente" class="chart" viewBox="0 0 600 310"></svg></div>
  </section>

  <section class="card">
    <div class="table-toolbar">
      <h2 style="margin:0;">Detalle de Inversiones Filtradas <span id="tblInfo" style="margin-left:8px;"></span></h2>
      <span style="font-size:12px;color:var(--muted);">Clic en cualquier encabezado de columna para ordenar asc/desc.</span>
    </div>
    <div class="table-wrap">
      <table id="carteraTable">
        <thead>
          <tr>
            <th data-k="cui">CUI</th>
            <th data-k="nombre">Nombre de la Inversión</th>
            <th data-k="sector">Sector</th>
            <th data-k="provincia">Provincia</th>
            <th data-k="fuente">Fuente</th>
            <th data-k="uei">UEI</th>
            <th data-k="fase">Fase / Estado</th>
            <th class="num" data-k="pim">PIM (S/)</th>
            <th class="num" data-k="cert">Certificado (S/)</th>
            <th class="num" data-k="dev">Devengado (S/)</th>
            <th class="num" data-k="pct_dev">% Avance</th>
            <th class="num" data-k="saldo_dev">Saldo Dev. (S/)</th>
            <th data-k="semaforo">Semáforo</th>
            <th data-k="alerta">Alerta</th>
          </tr>
        </thead>
        <tbody id="tblBody"></tbody>
      </table>
    </div>
  </section>
</main>

<footer>
  Suite OPMI / Invierte.pe &nbsp;•&nbsp; {entidad_esc} &nbsp;•&nbsp; Procesado con DuckDB &amp; Python (Sin dependencias externas ni CDN)
</footer>

<script id="cartera-data" type="application/json">{payload_json}</script>
<script>
(function() {{
  const DATA = JSON.parse(document.getElementById("cartera-data").textContent);
  let sortKey = "pim";
  let sortDir = -1;
  let onlyFoncor = false;

  const fmtM = v => "S/ " + (v / 1e6).toLocaleString("es-PE", {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }}) + " M";
  const fmtS = v => v.toLocaleString("es-PE", {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }});
  const fmtP = v => (v * 100).toFixed(1) + "%";
  const esc = s => String(s ?? "").replace(/[&<>"']/g, m => ({{ "&":"&amp;", "<":"&lt;", ">":"&gt;", '"':"&quot;", "'":"&#39;" }}[m]));

  function semClass(pct, pim) {{
    if (pim <= 0) return "b-red";
    if (pct >= 0.75) return "b-green";
    if (pct >= 0.40) return "b-amber";
    return "b-red";
  }}
  function barColor(pct, pim) {{
    if (pim <= 0) return "#b91c1c";
    if (pct >= 0.75) return "#1e7e34";
    if (pct >= 0.40) return "#d97706";
    return "#b91c1c";
  }}
  function alertClass(a) {{
    if (a === "Ejecución Normal") return "b-green";
    if (a.includes("sin Devengado") || a.includes("Paralizada")) return "b-red";
    return "b-amber";
  }}

  function populateSelect(id, field) {{
    const sel = document.getElementById(id);
    const vals = [...new Set(DATA.map(r => r[field]).filter(Boolean))].sort((a,b) => a.localeCompare(b, "es"));
    vals.forEach(v => {{
      const opt = document.createElement("option");
      opt.value = v;
      opt.textContent = v;
      sel.appendChild(opt);
    }});
  }}
  populateSelect("fProv", "provincia");
  populateSelect("fSector", "sector");
  populateSelect("fFuente", "fuente");
  populateSelect("fSem", "semaforo");
  populateSelect("fAlerta", "alerta");

  function getFiltered() {{
    const q = document.getElementById("fSearch").value.trim().toLowerCase();
    const prov = document.getElementById("fProv").value;
    const sec = document.getElementById("fSector").value;
    const fte = document.getElementById("fFuente").value;
    const sem = document.getElementById("fSem").value;
    const ale = document.getElementById("fAlerta").value;
    return DATA.filter(r => {{
      if (onlyFoncor && !r.fuente.toUpperCase().includes("FONCOR")) return false;
      if (prov && r.provincia !== prov) return false;
      if (sec && r.sector !== sec) return false;
      if (fte && r.fuente !== fte) return false;
      if (sem && r.semaforo !== sem) return false;
      if (ale && r.alerta !== ale) return false;
      if (q && !(r.cui.toLowerCase().includes(q) || r.snip.toLowerCase().includes(q) || r.nombre.toLowerCase().includes(q) || r.distrito.toLowerCase().includes(q))) return false;
      return true;
    }});
  }}

  function groupAgg(rows, key) {{
    const m = new Map();
    rows.forEach(r => {{
      const k = r[key] || "Sin dato";
      if (!m.has(k)) m.set(k, {{ label: k, n: 0, pim: 0, dev: 0, cert: 0 }});
      const o = m.get(k);
      o.n += 1; o.pim += r.pim; o.dev += r.dev; o.cert += r.cert;
    }});
    return [...m.values()].map(o => ({{ ...o, pct: o.pim > 0 ? o.dev / o.pim : 0 }}));
  }}

  function drawHBars(svgId, items, opts) {{
    const svg = document.getElementById(svgId);
    const W = 600;
    const H = Number(svg.getAttribute("viewBox").split(" ")[3]);
    const padL = opts.padL || 145;
    const padR = opts.padR || 115;
    const padT = 18;
    const padB = 20;
    const innerW = W - padL - padR;
    const innerH = H - padT - padB;
    if (!items.length) {{
      svg.innerHTML = `<text x="${{W/2}}" y="${{H/2}}" text-anchor="middle" fill="var(--muted)" font-size="13">Sin datos para el filtro actual</text>`;
      return;
    }}
    const rowH = Math.min(34, innerH / items.length);
    const barH = Math.max(10, rowH * 0.64);
    const maxV = opts.maxVal ? opts.maxVal(items) : Math.max(...items.map(d => d.value), 1);

    let html = "";
    if (opts.thresholds) {{
      opts.thresholds.forEach(t => {{
        const tx = padL + (t.v / maxV) * innerW;
        html += `<line x1="${{tx}}" y1="${{padT-4}}" x2="${{tx}}" y2="${{padT + rowH * items.length}}" stroke="${{t.c}}" stroke-width="1.2" stroke-dasharray="4,3" opacity="0.8"/>`;
        html += `<text x="${{tx}}" y="${{padT-7}}" text-anchor="middle" font-size="9.5" fill="${{t.c}}" font-weight="700">${{t.lbl}}</text>`;
      }});
    }}
    items.forEach((d, i) => {{
      const y = padT + i * rowH + (rowH - barH) / 2;
      const bw = Math.max(0, (d.value / maxV) * innerW);
      const lbl = d.label.length > 21 ? d.label.slice(0, 20) + "…" : d.label;
      html += `<text x="${{padL - 8}}" y="${{y + barH/2 + 4}}" text-anchor="end" font-size="11" fill="var(--text)" font-weight="600">${{esc(lbl)}}</text>`;
      html += `<rect x="${{padL}}" y="${{y}}" width="${{innerW}}" height="${{barH}}" rx="3" fill="var(--border)" opacity="0.28"/>`;
      html += `<rect x="${{padL}}" y="${{y}}" width="${{bw}}" height="${{barH}}" rx="3" fill="${{d.color}}"/>`;
      html += `<text x="${{padL + bw + 6}}" y="${{y + barH/2 + 4}}" text-anchor="start" font-size="10.5" fill="var(--text)" font-weight="700">${{esc(d.valText)}}</text>`;
    }});
    svg.innerHTML = html;
  }}

  function render() {{
    const rows = getFiltered();
    const sum = k => rows.reduce((a, r) => a + r[k], 0);
    const pia = sum("pia"), pim = sum("pim"), cert = sum("cert"), comp = sum("comp"), dev = sum("dev");
    const sDev = pim - dev, sCert = pim - cert;
    const pctDev = pim > 0 ? dev / pim : 0;
    const pctCert = pim > 0 ? cert / pim : 0;
    const pctComp = pim > 0 ? comp / pim : 0;
    const nAlerts = rows.filter(r => r.alerta !== "Ejecución Normal").length;
    const nSinDev = rows.filter(r => r.pim > 0 && r.dev <= 0).length;

    document.getElementById("kN").textContent = rows.length.toLocaleString("es-PE");
    document.getElementById("kNSub").textContent = `${{(rows.length / DATA.length * 100).toFixed(1)}}% de ${{DATA.length}} CUIs`;
    document.getElementById("kPim").textContent = fmtM(pim);
    document.getElementById("kPia").textContent = "PIA: " + fmtM(pia);
    document.getElementById("kDev").textContent = fmtM(dev);
    document.getElementById("kCert").textContent = "% Certificación: " + fmtP(pctCert);
    document.getElementById("kPct").textContent = fmtP(pctDev);
    document.getElementById("kComp").textContent = "% Compromiso: " + fmtP(pctComp);
    document.getElementById("kSaldo").textContent = fmtM(sDev);
    document.getElementById("kSCert").textContent = "Por certificar: " + fmtM(sCert);
    document.getElementById("kAlert").textContent = nAlerts.toLocaleString("es-PE");
    document.getElementById("kSinDev").textContent = "PIM > 0 sin Dev.: " + nSinDev;

    // Embudo
    drawHBars("svgFunnel", [
      {{ label: "PIA", value: pia, color: "#64748b", valText: fmtM(pia) }},
      {{ label: "PIM", value: pim, color: "#1b365d", valText: fmtM(pim) + " (100%)" }},
      {{ label: "Certificación", value: cert, color: "#2b579a", valText: fmtM(cert) + " (" + fmtP(pctCert) + ")" }},
      {{ label: "Compromiso Anual", value: comp, color: "#0284c7", valText: fmtM(comp) + " (" + fmtP(pctComp) + ")" }},
      {{ label: "Devengado", value: dev, color: "#0f766e", valText: fmtM(dev) + " (" + fmtP(pctDev) + ")" }},
    ], {{ padL: 120, padR: 155 }});

    // Sector
    const secs = groupAgg(rows, "sector").sort((a,b) => b.pct - a.pct);
    drawHBars("svgSector", secs.map(s => ({{
      label: s.label, value: s.pct * 100, color: barColor(s.pct, s.pim),
      valText: `${{(s.pct*100).toFixed(1)}}% (${{fmtM(s.pim)}})`
    }})), {{
      padL: 118, padR: 138, maxVal: () => 105,
      thresholds: [{{ v: 40, c: "#b91c1c", lbl: "40%" }}, {{ v: 75, c: "#1e7e34", lbl: "75%" }}]
    }});

    // Provincias
    const provs = groupAgg(rows, "provincia").sort((a,b) => b.pct - a.pct);
    drawHBars("svgProv", provs.map(p => ({{
      label: p.label, value: p.pct * 100, color: barColor(p.pct, p.pim),
      valText: `${{(p.pct*100).toFixed(1)}}% (n=${{p.n}})`
    }})), {{
      padL: 132, padR: 112, maxVal: () => 105,
      thresholds: [{{ v: 40, c: "#b91c1c", lbl: "40%" }}, {{ v: 75, c: "#1e7e34", lbl: "75%" }}]
    }});

    // Fuentes
    const ftes = groupAgg(rows, "fuente").sort((a,b) => b.pim - a.pim);
    drawHBars("svgFuente", ftes.map(f => ({{
      label: f.label, value: f.pct * 100,
      color: f.label.toUpperCase().includes("FONCOR") ? (f.pct < 0.5 ? "#b91c1c" : "#d97706") : "#2b579a",
      valText: `${{(f.pct*100).toFixed(1)}}% (${{fmtM(f.pim)}})`
    }})), {{
      padL: 155, padR: 138, maxVal: () => 105,
      thresholds: [{{ v: 50, c: "#d97706", lbl: "50% FONCOR" }}]
    }});

    // Tabla ordenada
    const sorted = [...rows].sort((a, b) => {{
      const va = a[sortKey], vb = b[sortKey];
      if (typeof va === "number" && typeof vb === "number") return (va - vb) * sortDir;
      return String(va).localeCompare(String(vb), "es") * sortDir;
    }});
    document.getElementById("tblInfo").textContent = `(${{sorted.length}} registros visibles)`;
    const tbody = document.getElementById("tblBody");
    tbody.innerHTML = sorted.map(r => `
      <tr>
        <td class="cui">${{esc(r.cui)}}</td>
        <td class="name">${{esc(r.nombre)}}</td>
        <td>${{esc(r.sector)}}</td>
        <td>${{esc(r.provincia)}}</td>
        <td>${{esc(r.fuente)}}</td>
        <td>${{esc(r.uei)}}</td>
        <td>${{esc(r.fase)}}</td>
        <td class="num">${{fmtS(r.pim)}}</td>
        <td class="num">${{fmtS(r.cert)}}</td>
        <td class="num">${{fmtS(r.dev)}}</td>
        <td class="num">
          <span class="badge ${{semClass(r.pct_dev, r.pim)}}">${{fmtP(r.pct_dev)}}</span>
          <div class="bar-mini"><div style="width:${{Math.min(100, Math.max(0, r.pct_dev*100)).toFixed(1)}}%;background:${{barColor(r.pct_dev, r.pim)}}"></div></div>
        </td>
        <td class="num">${{fmtS(r.saldo_dev)}}</td>
        <td><span class="badge ${{semClass(r.pct_dev, r.pim)}}">${{esc(r.semaforo)}}</span></td>
        <td><span class="badge ${{alertClass(r.alerta)}}">${{esc(r.alerta)}}</span></td>
      </tr>
    `).join("");
  }}

  ["fSearch", "fProv", "fSector", "fFuente", "fSem", "fAlerta"].forEach(id => {{
    document.getElementById(id).addEventListener("input", render);
    document.getElementById(id).addEventListener("change", render);
  }});
  document.getElementById("btnFoncor").addEventListener("click", function() {{
    onlyFoncor = !onlyFoncor;
    this.classList.toggle("active", onlyFoncor);
    render();
  }});
  document.getElementById("btnReset").addEventListener("click", () => {{
    document.getElementById("fSearch").value = "";
    ["fProv", "fSector", "fFuente", "fSem", "fAlerta"].forEach(id => document.getElementById(id).value = "");
    onlyFoncor = false;
    document.getElementById("btnFoncor").classList.remove("active");
    render();
  }});
  document.getElementById("btnTheme").addEventListener("click", function() {{
    const html = document.documentElement;
    const isDark = html.getAttribute("data-theme") === "dark";
    html.setAttribute("data-theme", isDark ? "light" : "dark");
    this.textContent = isDark ? "🌙 Tema Oscuro" : "☀️ Tema Institucional";
  }});
  document.querySelectorAll("#carteraTable thead th").forEach(th => {{
    th.addEventListener("click", () => {{
      const k = th.dataset.k;
      if (sortKey === k) sortDir *= -1;
      else {{ sortKey = k; sortDir = (k === "pim" || k === "dev" || k === "cert" || k === "pct_dev" || k === "saldo_dev") ? -1 : 1; }}
      render();
    }});
  }});
  document.getElementById("btnExport").addEventListener("click", () => {{
    const rows = getFiltered();
    const cols = ["cui","snip","nombre","sector","fuente","provincia","distrito","uei","tipo","fase","costo","dev_ant","pia","pim","cert","comp","dev","pct_cert","pct_comp","pct_dev","saldo_cert","saldo_dev","saldo_tot","semaforo","alerta"];
    const header = ["CUI","SNIP","Nombre_Inversion","Funcion_Sector","Fuente_Financiamiento","Provincia","Distrito","UEI","Tipo_Inversion","Fase_Estado","Costo_Actualizado","Devengado_Acum_Ant","PIA","PIM","Certificacion","Compromiso_Anual","Devengado","Pct_Certificacion","Pct_Compromiso","Pct_Avance_PIM","Saldo_Por_Certificar","Saldo_Por_Devengar","Saldo_Inversion_Total","Semaforo","Alerta_Cuello_Botella"];
    const csvLines = [header.join(";")];
    rows.forEach(r => {{
      csvLines.push(cols.map(c => `"${{String(r[c] ?? "").replace(/"/g, '""')}}"`).join(";"));
    }});
    const blob = new Blob(["\\uFEFF" + csvLines.join("\\r\\n")], {{ type: "text/csv;charset=utf-8;" }});
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "cartera_opmi_filtrada.csv";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }});

  render();
}})();
</script>
</body>
</html>
"""
    out_html.write_text(html_doc, encoding="utf-8")


# ---------------------------------------------------------------------------
# 5. Informe técnico en Word (.docx) con tablas y 4 gráficos a 300 DPI
# ---------------------------------------------------------------------------
def _set_cell_shading(cell: Any, fill_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_cell_margins(cell: Any, top: int = 80, bottom: int = 80, left: int = 100, right: int = 100) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_row_cant_split(row: Any) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def _set_row_header(row: Any) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def _add_page_number_fields(paragraph: Any) -> None:
    run1 = paragraph.add_run("Página ")
    run1.font.name = "Calibri"
    run1.font.size = Pt(8.5)
    run1.font.color.rgb = RGBColor(100, 116, 139)

    for fld in ("PAGE", "NUMPAGES"):
        if fld == "NUMPAGES":
            sep = paragraph.add_run(" de ")
            sep.font.name = "Calibri"
            sep.font.size = Pt(8.5)
            sep.font.color.rgb = RGBColor(100, 116, 139)
        r = paragraph.add_run()
        r.font.name = "Calibri"
        r.font.size = Pt(8.5)
        r.font.color.rgb = RGBColor(100, 116, 139)
        fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
        instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> %s </w:instrText>' % (nsdecls("w"), fld))
        fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
        fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
        r._r.extend([fldChar1, instrText, fldChar2, fldChar3])


def _add_heading_styled(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.bold = True
    if level == 1:
        r.font.size = Pt(16)
        r.font.color.rgb = RGBColor(27, 54, 93)
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(6)
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="1B365D"/></w:pBdr>')
        p._p.get_or_add_pPr().append(pBdr)
    elif level == 2:
        r.font.size = Pt(13)
        r.font.color.rgb = RGBColor(43, 87, 154)
        p.paragraph_format.space_before = Pt(11)
        p.paragraph_format.space_after = Pt(4)
    else:
        r.font.size = Pt(11.5)
        r.font.color.rgb = RGBColor(51, 51, 51)
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(3)


def _add_body_p(doc: Document, text: str, bold_prefix: str = "") -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.space_after = Pt(6)
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = "Calibri"
        rb.font.size = Pt(11)
        rb.bold = True
        rb.font.color.rgb = RGBColor(27, 54, 93)
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(11)
    r.font.color.rgb = RGBColor(31, 41, 55)


def _add_styled_table(
    doc: Document,
    headers: List[str],
    rows_data: List[List[str]],
    alignments: List[WD_ALIGN_PARAGRAPH],
    col_widths_in: List[float] | None = None,
    font_size: float = 9.0,
) -> None:
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    hdr_row = table.rows[0]
    _set_row_header(hdr_row)
    _set_row_cant_split(hdr_row)
    for i, h in enumerate(headers):
        cell = hdr_row.cells[i]
        _set_cell_shading(cell, "1B365D")
        _set_cell_margins(cell, 90, 90, 80, 80)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
        if col_widths_in:
            cell.width = Inches(col_widths_in[i])

    for r_idx, row_vals in enumerate(rows_data):
        row = table.add_row()
        _set_row_cant_split(row)
        is_total = (str(row_vals[0]).upper().startswith("TOTAL"))
        bg = "E2E8F0" if is_total else ("F4F6F9" if r_idx % 2 == 1 else "FFFFFF")
        for c_idx, val in enumerate(row_vals):
            cell = row.cells[c_idx]
            _set_cell_shading(cell, bg)
            _set_cell_margins(cell, 65, 65, 80, 80)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = alignments[c_idx]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size - 0.3 if len(headers) >= 7 else font_size)
            r.bold = is_total
            r.font.color.rgb = RGBColor(15, 23, 42)
            if col_widths_in:
                cell.width = Inches(col_widths_in[c_idx])

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_after = Pt(4)


def _add_figure(doc: Document, img_path: Path, caption: str, width_in: float = 5.9) -> None:
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(3)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(8)
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.italic = True
    rc.font.color.rgb = RGBColor(71, 85, 105)


def generate_docx_report(
    df: pd.DataFrame,
    aggs: Dict[str, pd.DataFrame],
    chart_paths: List[Path],
    out_docx: Path,
    entidad: str,
    meta: Dict[str, Any],
) -> None:
    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc = Document()

    # Configurar márgenes moderados (2.54 cm)
    for section in doc.sections:
        section.top_margin = Cm(2.54)
        section.bottom_margin = Cm(2.54)
        section.left_margin = Cm(2.54)
        section.right_margin = Cm(2.54)

        hdr = section.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run(f"{entidad}  |  Informe Técnico de Seguimiento OPMI / Invierte.pe")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.5)
        hr.font.color.rgb = RGBColor(100, 116, 139)

        ftr = section.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_page_number_fields(fp)

    kpi = aggs["kpi"].iloc[0]
    sec_df = aggs["sector"]
    prov_df = aggs["provincia"]
    fte_df = aggs["fuente"]
    uei_df = aggs["uei"]
    ale_df = aggs["alertas"]
    crit_df = aggs["criticos"]

    pim_tot = float(kpi["pim"])
    pia_tot = float(kpi["pia"])
    cert_tot = float(kpi["certificacion"])
    comp_tot = float(kpi["compromiso_anual"])
    dev_tot = float(kpi["devengado"])
    pct_dev = float(kpi["pct_avance_pim"])
    pct_cert = float(kpi["pct_certificacion"])
    pct_comp = float(kpi["pct_compromiso"])
    saldo_dev = float(kpi["saldo_por_devengar"])
    saldo_cert = float(kpi["saldo_por_certificar"])
    foncor_pim = float(kpi["foncor_pim"])
    foncor_dev = float(kpi["foncor_devengado"])
    foncor_pct = (foncor_dev / foncor_pim) if foncor_pim > 0 else 0.0
    fecha_str = datetime.now().strftime("%d/%m/%Y")

    # ------------------------------------------------------------------
    # Portada institucional
    # ------------------------------------------------------------------
    p_top = doc.add_paragraph()
    p_top.paragraph_format.space_before = Pt(36)
    p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rt = p_top.add_run(entidad.upper())
    rt.font.name = "Calibri"
    rt.font.size = Pt(14)
    rt.bold = True
    rt.font.color.rgb = RGBColor(43, 87, 154)

    p_line = doc.add_paragraph()
    p_line.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_line.paragraph_format.space_after = Pt(28)
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="18" w:space="6" w:color="1B365D"/></w:pBdr>')
    p_line._p.get_or_add_pPr().append(pBdr)
    rsub = p_line.add_run("OFICINA DE PROGRAMACIÓN MULTIANUAL DE INVERSIONES (OPMI)")
    rsub.font.name = "Calibri"
    rsub.font.size = Pt(11)
    rsub.font.color.rgb = RGBColor(71, 85, 105)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(24)
    p_title.paragraph_format.space_after = Pt(12)
    r_ti = p_title.add_run("INFORME TÉCNICO DE SEGUIMIENTO FINANCIERO\nY ANÁLISIS DE CARTERA DE INVERSIONES")
    r_ti.font.name = "Calibri"
    r_ti.font.size = Pt(21)
    r_ti.bold = True
    r_ti.font.color.rgb = RGBColor(27, 54, 93)

    p_desc = doc.add_paragraph()
    p_desc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_desc.paragraph_format.space_after = Pt(42)
    rd = p_desc.add_run("Evaluación presupuestal PIA – PIM – Certificación – Compromiso – Devengado,\ndesempeño territorial, recursos FONCOR y cuellos de botella críticos (Invierte.pe / SIAF-MEF)")
    rd.font.name = "Calibri"
    rd.font.size = Pt(11.5)
    rd.italic = True
    rd.font.color.rgb = RGBColor(71, 85, 105)

    # Ficha resumen en portada
    _add_styled_table(
        doc,
        ["Indicador / Parámetro", "Valor Consolidado"],
        [
            ["Entidad Evaluada", entidad],
            ["Archivo Fuente Procesado", str(meta.get("nombre_archivo", ""))],
            ["Fecha de Emisión del Reporte", fecha_str],
            ["Inversiones Analizadas (CUI)", f"{int(kpi['n_inversiones'])} inversiones ({int(kpi['n_pim_cero'])} con PIM = 0)"],
            ["Presupuesto Institucional Modificado (PIM)", fmt_soles(pim_tot)],
            ["Devengado Acumulado del Año", f"{fmt_soles(dev_tot)} ({fmt_pct(pct_dev)} del PIM)"],
            ["Saldo por Devengar", fmt_soles(saldo_dev)],
            ["Desempeño Fuente FONCOR", f"{fmt_soles(foncor_dev)} / {fmt_soles(foncor_pim)} ({fmt_pct(foncor_pct)})"],
            ["Inversiones con Alerta de Cuello de Botella", f"{int(kpi['n_alertas'])} CUIs ({int(kpi['n_sin_devengado'])} con PIM > 0 sin devengado)"],
        ],
        [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT],
        col_widths_in=[3.3, 3.0],
        font_size=10.0,
    )

    doc.add_page_break()

    # ------------------------------------------------------------------
    # Sección 1: Resumen Ejecutivo y Embudo Presupuestal
    # ------------------------------------------------------------------
    _add_heading_styled(doc, "1. Resumen Ejecutivo y Embudo de Ejecución Presupuestal", level=1)
    _add_body_p(
        doc,
        f"El presente informe consolida el seguimiento financiero y situacional de la cartera de inversiones públicas gestionada por {entidad}, compuesta por {int(kpi['n_inversiones'])} inversiones identificadas mediante Código Único de Inversiones (CUI). El Presupuesto Institucional de Apertura (PIA) ascendió a {fmt_soles(pia_tot)}, mientras que el Presupuesto Institucional Modificado (PIM) vigente alcanza {fmt_soles(pim_tot)} (variación de {fmt_pct((pim_tot - pia_tot)/pia_tot if pia_tot > 0 else 0)} respecto al PIA).",
    )
    _add_body_p(
        doc,
        f"En términos de ejecución presupuestal, la cartera registra una certificación acumulada de {fmt_soles(cert_tot)} ({fmt_pct(pct_cert)} del PIM), un compromiso anual de {fmt_soles(comp_tot)} ({fmt_pct(pct_comp)} del PIM) y un devengado real de {fmt_soles(dev_tot)}, lo que equivale a un avance financiero global de {fmt_pct(pct_dev)}. Como resultado, se mantiene un saldo por certificar de {fmt_soles(saldo_cert)} y un saldo pendiente de devengar de {fmt_soles(saldo_dev)}. La brecha entre lo certificado y lo devengado asciende a {fmt_soles(cert_tot - dev_tot)} ({fmt_pct(pct_cert - pct_dev)} del PIM), evidenciando oportunidades inmediatas de aceleración administrativa sin requerir marco presupuestal adicional.",
    )

    _add_figure(
        doc,
        chart_paths[0],
        "Figura 1: Embudo de ejecución presupuestal de la cartera de inversiones (PIA → PIM → Certificación → Compromiso Anual → Devengado) en millones de Soles.",
        width_in=5.9,
    )

    _add_styled_table(
        doc,
        ["Fase Presupuestal", "Monto Total (S/)", "% respecto al PIM", "Brecha frente al PIM (S/)"],
        [
            ["PIA (Apertura)", fmt_soles(pia_tot), fmt_pct(pia_tot / pim_tot if pim_tot > 0 else 0), fmt_soles(pim_tot - pia_tot)],
            ["PIM (Modificado)", fmt_soles(pim_tot), "100.0%", fmt_soles(0.0)],
            ["Certificación (CCP)", fmt_soles(cert_tot), fmt_pct(pct_cert), fmt_soles(saldo_cert)],
            ["Compromiso Anual", fmt_soles(comp_tot), fmt_pct(pct_comp), fmt_soles(pim_tot - comp_tot)],
            ["Devengado Ejecutado", fmt_soles(dev_tot), fmt_pct(pct_dev), fmt_soles(saldo_dev)],
        ],
        [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT],
        col_widths_in=[1.8, 1.6, 1.3, 1.6],
    )

    # ------------------------------------------------------------------
    # Sección 2: Desempeño Sectorial y por UEI
    # ------------------------------------------------------------------
    _add_heading_styled(doc, "2. Análisis de Ejecución por Función / Sector y UEI", level=1)
    best_sec = sec_df.iloc[0]
    worst_sec = sec_df.iloc[-1]
    _add_body_p(
        doc,
        f"La desagregación funcional permite identificar asimetrías relevantes en la capacidad de absorción presupuestal. El sector con mejor desempeño relativo es {best_sec['Funcion_Sector']}, con un avance de {fmt_pct(float(best_sec['pct_avance_pim']))} ({fmt_soles(float(best_sec['devengado']))} devengados de un PIM de {fmt_soles(float(best_sec['pim']))} en {int(best_sec['n_inversiones'])} inversiones). En el extremo opuesto, {worst_sec['Funcion_Sector']} presenta el menor porcentaje de ejecución con {fmt_pct(float(worst_sec['pct_avance_pim']))} ({fmt_soles(float(worst_sec['devengado']))} de {fmt_soles(float(worst_sec['pim']))}), requiriendo intervención prioritaria en destrabe de expedientes y valorizaciones.",
    )

    _add_figure(
        doc,
        chart_paths[1],
        "Figura 2: Avance financiero porcentual (con umbrales del semáforo OPMI en 40% y 75%) y comparación PIM vs. Devengado por Función / Sector.",
        width_in=5.9,
    )

    sec_rows = [
        [
            r.Funcion_Sector, str(int(r.n_inversiones)), fmt_soles(float(r.pim), True),
            fmt_soles(float(r.certificacion), True), fmt_soles(float(r.devengado), True),
            fmt_pct(float(r.pct_certificacion)), fmt_pct(float(r.pct_avance_pim)),
        ]
        for r in sec_df.itertuples(index=False)
    ]
    sec_rows.append([
        "TOTAL GENERAL", str(int(kpi["n_inversiones"])), fmt_soles(pim_tot, True),
        fmt_soles(cert_tot, True), fmt_soles(dev_tot, True), fmt_pct(pct_cert), fmt_pct(pct_dev),
    ])
    _add_styled_table(
        doc,
        ["Función / Sector", "N° Inv.", "PIM", "Certificado", "Devengado", "% Cert.", "% Avance"],
        sec_rows,
        [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT],
        col_widths_in=[1.4, 0.55, 0.95, 0.95, 0.95, 0.75, 0.75],
    )

    _add_heading_styled(doc, "2.1. Desempeño por Unidad Ejecutora de Inversiones (UEI)", level=2)
    uei_rows = [
        [
            r.UEI, str(int(r.n_inversiones)), fmt_soles(float(r.pim), True),
            fmt_soles(float(r.devengado), True), fmt_soles(float(r.saldo_por_devengar), True),
            fmt_pct(float(r.pct_avance_pim)),
        ]
        for r in uei_df.itertuples(index=False)
    ]
    _add_styled_table(
        doc,
        ["Unidad Ejecutora (UEI)", "N° Inv.", "PIM", "Devengado", "Saldo Dev.", "% Avance"],
        uei_rows,
        [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT],
        col_widths_in=[2.1, 0.6, 0.95, 0.95, 0.95, 0.75],
    )

    # ------------------------------------------------------------------
    # Sección 3: Ranking Provincial (Semáforo Territorial)
    # ------------------------------------------------------------------
    _add_heading_styled(doc, "3. Desempeño Territorial y Ranking Provincial", level=1)
    top_prov = prov_df.iloc[0]
    bot_prov = prov_df.iloc[-1]
    n_prov_opt = int((prov_df["pct_avance_pim"] >= 0.75).sum())
    n_prov_cri = int((prov_df["pct_avance_pim"] < 0.40).sum())
    _add_body_p(
        doc,
        f"El análisis territorial abarca {len(prov_df)} provincias del ámbito regional. {top_prov['Provincia']} lidera el ranking con {fmt_pct(float(top_prov['pct_avance_pim']))} de ejecución financiera ({fmt_soles(float(top_prov['devengado']))} de {fmt_soles(float(top_prov['pim']))} en {int(top_prov['n_inversiones'])} inversiones), mientras que {bot_prov['Provincia']} registra el mayor rezago relativo con {fmt_pct(float(bot_prov['pct_avance_pim']))} ({fmt_soles(float(bot_prov['devengado']))} de {fmt_soles(float(bot_prov['pim']))}). En términos agregados, {n_prov_opt} provincias se ubican en estado Óptimo (≥75%) y {n_prov_cri} provincias en estado Crítico (<40%), concentrando estas últimas brechas de accesibilidad logística, ejecución contractual y seguimiento de campo.",
    )

    _add_figure(
        doc,
        chart_paths[2],
        "Figura 3: Ranking provincial de ejecución financiera (% Devengado/PIM) clasificado según el semáforo institucional OPMI.",
        width_in=5.9,
    )

    prov_rows = [
        [
            r.Provincia, str(int(r.n_inversiones)), fmt_soles(float(r.pim), True),
            fmt_soles(float(r.devengado), True), fmt_soles(float(r.saldo_por_devengar), True),
            fmt_pct(float(r.pct_avance_pim)),
            SEMAFORO_OPTIMO if float(r.pct_avance_pim) >= 0.75 and float(r.pim) > 0 else (SEMAFORO_RIESGO if float(r.pct_avance_pim) >= 0.40 and float(r.pim) > 0 else SEMAFORO_CRITICO),
        ]
        for r in prov_df.itertuples(index=False)
    ]
    _add_styled_table(
        doc,
        ["Provincia", "N°", "PIM", "Devengado", "Saldo Dev.", "% Avance", "Semáforo"],
        prov_rows,
        [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER],
        col_widths_in=[1.35, 0.42, 0.88, 0.88, 0.88, 0.67, 1.22],
        font_size=8.4,
    )

    # ------------------------------------------------------------------
    # Sección 4: Foco FONCOR y Alertas de Cuello de Botella
    # ------------------------------------------------------------------
    _add_heading_styled(doc, "4. Desempeño de Recursos FONCOR y Alertas de Cuello de Botella", level=1)
    _add_body_p(
        doc,
        f"El Fondo de Compensación Regional (FONCOR) constituye un eje estratégico para el financiamiento de infraestructura regional. En la cartera evaluada, FONCOR agrupa {int(kpi['foncor_n'])} inversiones con un PIM acumulado de {fmt_soles(foncor_pim)} ({fmt_pct(foncor_pim/pim_tot if pim_tot > 0 else 0)} del PIM total) y un devengado de {fmt_soles(foncor_dev)}, logrando un avance financiero de {fmt_pct(foncor_pct)}. Dado que un desempeño por debajo del 50% en inversiones FONCOR compromete las metas institucionales de cierre presupuestal y la programación del PMI multianual, se han clasificado de manera automatizada los principales cuellos de botella operativos.",
    )

    _add_figure(
        doc,
        chart_paths[3],
        "Figura 4: Comparación de ejecución entre FONCOR y otras fuentes de financiamiento (izquierda) y distribución de alertas de cuello de botella (derecha).",
        width_in=5.9,
    )

    ale_rows = [
        [
            r.Alerta_Cuello_Botella, str(int(r.n_inversiones)), fmt_soles(float(r.pim), True),
            fmt_soles(float(r.devengado), True), fmt_soles(float(r.saldo_por_devengar), True),
            fmt_pct(float(r.pct_avance_pim)),
        ]
        for r in ale_df.itertuples(index=False)
    ]
    _add_styled_table(
        doc,
        ["Categoría de Alerta OPMI", "N° Inv.", "PIM", "Devengado", "Saldo Dev.", "% Avance"],
        ale_rows,
        [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT],
        col_widths_in=[2.35, 0.55, 0.90, 0.90, 0.90, 0.70],
    )

    _add_heading_styled(doc, "4.1. Top 12 Inversiones Críticas (CUI) para Intervención Inmediata", level=2)
    _add_body_p(
        doc,
        "La tabla siguiente prioriza los doce (12) proyectos con mayor saldo por devengar dentro de las categorías de alerta más severas (PIM > 0 sin devengado, inversiones paralizadas, riesgo FONCOR y expedientes técnicos estancados). El detalle íntegro de todas las alertas se encuentra disponible en la hoja Alertas_Criticas del libro Excel Reporte_Ejecutivo_OPMI.xlsx.",
    )
    top12 = crit_df.head(12)
    top_rows = [
        [
            str(r.CUI),
            str(r.Nombre_Inversion)[:68] + ("…" if len(str(r.Nombre_Inversion)) > 68 else ""),
            str(r.Provincia),
            fmt_soles(float(r.PIM), True),
            fmt_pct(float(r.Pct_Avance_PIM)),
            str(r.Alerta_Cuello_Botella),
        ]
        for r in top12.itertuples(index=False)
    ]
    _add_styled_table(
        doc,
        ["CUI", "Inversión (Resumen)", "Provincia", "PIM", "% Avance", "Alerta Priorizada"],
        top_rows,
        [WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT],
        col_widths_in=[0.72, 2.18, 0.85, 0.75, 0.58, 1.22],
        font_size=7.9,
    )

    # ------------------------------------------------------------------
    # Sección 5: Recomendaciones Estratégicas OPMI
    # ------------------------------------------------------------------
    _add_heading_styled(doc, "5. Recomendaciones Estratégicas y Plan de Acción OPMI", level=1)
    _add_body_p(
        doc,
        "Establecer comités semanales de destrabe con las UEIs para los proyectos con PIM > 0 y devengado cero, definiendo en un plazo máximo de 15 días calendario si procede su certificación inmediata o la reasignación presupuestal hacia inversiones en ejecución física con capacidad de gasto.",
        bold_prefix="1. Acción inmediata sobre saldos sin devengado: ",
    )
    _add_body_p(
        doc,
        f"Monitorear estrechamente las inversiones financiadas con FONCOR (actualmente {fmt_pct(foncor_pct)} de avance sobre {fmt_soles(foncor_pim)}), acelerando conformidades de valorizaciones y el tránsito de Certificación a Compromiso Anual y Devengado en el SIAF.",
        bold_prefix="2. Blindaje de la ejecución FONCOR: ",
    )
    _add_body_p(
        doc,
        "Implementar un seguimiento técnico-legal diferenciado para inversiones paralizadas y en fase de Expediente Técnico (ET), priorizando cronogramas de reactivación, adendas o cierre administrativo según la consistencia del PMI.",
        bold_prefix="3. Destrabe de Expedientes Técnicos (ET) y obras paralizadas: ",
    )
    _add_body_p(
        doc,
        f"La brecha entre Certificación ({fmt_soles(cert_tot)}) y Devengado ({fmt_soles(dev_tot)}) asciende a {fmt_soles(cert_tot - dev_tot)}. Focalizar la gestión administrativa en convertir estos CCP vigentes en pagos reconocidos antes del cierre fiscal permitirá elevar sustancialmente la eficacia del gasto público regional.",
        bold_prefix="4. Cierre de brecha Certificación – Devengado: ",
    )

    doc.save(out_docx)


# ---------------------------------------------------------------------------
# 6. Orquestación CLI
# ---------------------------------------------------------------------------
def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Pipeline automatizado OPMI / Invierte.pe (DuckDB + Excel + HTML + Word + 300-DPI)."
    )
    parser.add_argument("--input", required=True, help="Ruta del archivo de cartera (.xlsx, .xlsb o .csv).")
    parser.add_argument("--outdir", default="output", help="Carpeta de salida para los entregables.")
    parser.add_argument(
        "--entidad",
        default="Gobierno Regional La Libertad - OPMI",
        help="Nombre institucional de la entidad para encabezados y reportes.",
    )
    parser.add_argument("--sheet", default=None, help="Nombre opcional de hoja para archivos .xlsx/.xlsb.")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    input_path = Path(args.input)
    outdir = Path(args.outdir)
    fig_dir = outdir / "figuras"
    outdir.mkdir(parents=True, exist_ok=True)
    fig_dir.mkdir(parents=True, exist_ok=True)

    print(f"[1/5] Cargando y normalizando cartera desde: {input_path}")
    df, meta = load_and_normalize_cartera(input_path, sheet_name=args.sheet)
    print(f"      Filas válidas: {meta['filas_validas']} | Origen: {meta['hoja_o_encoding']}")
    print(f"      Columnas mapeadas: {len(meta['columnas_mapeadas'])} | Faltantes (0/vacío): {meta['columnas_faltantes']}")

    print("[2/5] Ejecutando agregaciones SQL en memoria con DuckDB...")
    aggs = run_duckdb_aggregations(df)
    kpi = aggs["kpi"].iloc[0]
    print(
        f"      PIM: {fmt_soles(float(kpi['pim']))} | Devengado: {fmt_soles(float(kpi['devengado']))} "
        f"({fmt_pct(float(kpi['pct_avance_pim']))}) | Alertas: {int(kpi['n_alertas'])}"
    )

    print("[3/5] Generando 4 gráficos ejecutivos a 300 DPI...")
    chart_paths = generate_charts(aggs, fig_dir, args.entidad)
    for cp in chart_paths:
        print(f"      -> {cp}")

    xlsx_path = outdir / "Reporte_Ejecutivo_OPMI.xlsx"
    print(f"[4/5] Generando libro Excel ejecutivo: {xlsx_path}")
    generate_excel_report(df, aggs, xlsx_path, args.entidad, meta)

    html_path = outdir / "Dashboard_Cartera_OPMI.html"
    print(f"      Generando dashboard interactivo HTML5: {html_path}")
    generate_html_dashboard(df, html_path, args.entidad, meta)

    docx_path = outdir / "Informe_Seguimiento_OPMI.docx"
    print(f"[5/5] Generando informe técnico en Word: {docx_path}")
    generate_docx_report(df, aggs, chart_paths, docx_path, args.entidad, meta)

    print("\nPipeline completado exitosamente.")


if __name__ == "__main__":
    main()
