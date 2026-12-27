# -*- coding: utf-8 -*-
"""
Generador determinista (seed 2026) de una cartera realista de 180 inversiones públicas
del Gobierno Regional La Libertad (GORELL - OPMI) para pruebas del pipeline automatizado.

Salida: data/cartera_gorell_demo.xlsx
"""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Dict, List

import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

PROVINCIAS_DISTRITOS: Dict[str, List[str]] = {
    "Trujillo": ["Trujillo", "El Porvenir", "La Esperanza", "Víctor Larco Herrera", "Huanchaco", "Moche", "Laredo"],
    "Ascope": ["Ascope", "Casa Grande", "Paiján", "Chicama", "Chocope", "Rázuri"],
    "Bolívar": ["Bolívar", "Bambamarca", "Condormarca", "Longotea", "Ucuncha"],
    "Chepén": ["Chepén", "Pacanga", "Pueblo Nuevo"],
    "Julcán": ["Julcán", "Calamarca", "Carabamba", "Huaso"],
    "Otuzco": ["Otuzco", "Agallpampa", "Charat", "Salpo", "Usquil", "Mache"],
    "Pacasmayo": ["San Pedro de Lloc", "Guadalupe", "Pacasmayo", "Jequetepeque", "San José"],
    "Pataz": ["Tayabamba", "Buldibuyo", "Parcoy", "Pataz", "Chilia", "Huayo"],
    "Sánchez Carrión": ["Huamachuco", "Chugay", "Curgos", "Marcabal", "Sanagorán", "Sarin"],
    "Santiago de Chuco": ["Santiago de Chuco", "Cachicadán", "Mollebamba", "Quiruvilca", "Santa Cruz de Chuca"],
    "Gran Chimú": ["Cascas", "Lucma", "Marmot", "Sayapullo"],
    "Virú": ["Virú", "Chao", "Guadalupito"],
}

SECTORES: List[str] = [
    "Educación",
    "Salud",
    "Transporte",
    "Saneamiento",
    "Agropecuario",
    "Orden Público",
]

SECTOR_WEIGHTS = [0.24, 0.20, 0.20, 0.14, 0.13, 0.09]

FUENTES: List[str] = [
    "FONCOR",
    "Recursos Ordinarios",
    "Canon y Sobrecanon",
    "Recursos Determinados",
]
FUENTE_WEIGHTS = [0.34, 0.24, 0.24, 0.18]

UEIS: List[str] = [
    "Sede Central GRLL",
    "Gerencia Regional de Infraestructura",
    "PROREGION",
    "Salud",
]

PLANTILLAS_NOMBRE: Dict[str, List[str]] = {
    "Educación": [
        "MEJORAMIENTO DEL SERVICIO DE EDUCACIÓN PRIMARIA Y SECUNDARIA EN LA I.E. N° {num} DEL DISTRITO DE {dist}, PROVINCIA DE {prov}",
        "AMPLIACIÓN Y MEJORAMIENTO DEL SERVICIO DE EDUCACIÓN INICIAL EN LA I.E. {num} - {dist}, {prov}",
        "CREACIÓN DEL SERVICIO DE EDUCACIÓN SUPERIOR TECNOLÓGICA EN EL DISTRITO DE {dist}, PROVINCIA DE {prov}",
        "REHABILITACIÓN DE LA INFRAESTRUCTURA EDUCATIVA DE LA I.E. EMBLEMÁTICA {num} EN {dist}, {prov}",
    ],
    "Salud": [
        "MEJORAMIENTO Y AMPLIACIÓN DE LOS SERVICIOS DE SALUD DEL ESTABLECIMIENTO DE {dist}, PROVINCIA DE {prov}",
        "CREACIÓN DEL CENTRO DE SALUD NIVEL I-4 EN EL SECTOR {num} DEL DISTRITO DE {dist}, {prov}",
        "MEJORAMIENTO DE LA CAPACIDAD RESOLUTIVA DEL HOSPITAL APOYO {dist}, PROVINCIA DE {prov}",
        "ADQUISICIÓN DE EQUIPAMIENTO MÉDICO Y AMBULANCIA RURAL PARA EL PUESTO DE SALUD {dist}, {prov}",
    ],
    "Transporte": [
        "MEJORAMIENTO DE LA CARRETERA DEPARTAMENTAL LI-{num}, TRAMO {dist} - ACCESO VIAL, PROVINCIA DE {prov}",
        "CREACIÓN DEL PUENTE VEHICULAR EN EL SECTOR {dist} SOBRE EL EJE VIAL DE {prov}",
        "REHABILITACIÓN DEL CAMINO VECINAL EMP. PE-1N - {dist}, PROVINCIA DE {prov}",
        "MEJORAMIENTO DEL SERVICIO DE TRANSITABILIDAD VIAL INTERURBANA EN EL DISTRITO DE {dist}, {prov}",
    ],
    "Saneamiento": [
        "AMPLIACIÓN Y MEJORAMIENTO DEL SISTEMA DE AGUA POTABLE Y ALCANTARILLADO EN {dist}, PROVINCIA DE {prov}",
        "CREACIÓN DEL SERVICIO DE SANEAMIENTO BÁSICO RURAL EN EL CASERÍO {num} DE {dist}, {prov}",
        "MEJORAMIENTO DE LA PLANTA DE TRATAMIENTO DE AGUAS RESIDUALES EN {dist}, PROVINCIA DE {prov}",
        "REHABILITACIÓN DE REDES DE AGUA POTABLE Y CONEXIONES DOMICILIARIAS EN {dist}, {prov}",
    ],
    "Agropecuario": [
        "MEJORAMIENTO DEL SERVICIO DE AGUA PARA RIEGO DEL CANAL {num} EN EL DISTRITO DE {dist}, {prov}",
        "CREACIÓN DE QOCHAS Y RESERVORIOS DE SIEMBRA Y COSECHA DE AGUA EN {dist}, PROVINCIA DE {prov}",
        "AMPLIACIÓN DEL SISTEMA DE RIEGO TECNIFICADO EN EL VALLE DE {dist}, PROVINCIA DE {prov}",
        "MEJORAMIENTO DE LOS SERVICIOS DE APOYO AL DESARROLLO PRODUCTIVO AGROPECUARIO EN {dist}, {prov}",
    ],
    "Orden Público": [
        "MEJORAMIENTO DEL SERVICIO DE SEGURIDAD CIUDADANA Y VIDEOVIGILANCIA EN {dist}, PROVINCIA DE {prov}",
        "CREACIÓN DE LA COMISARÍA BÁSICA Y PUESTO DE AUXILIO RÁPIDO EN {dist}, PROVINCIA DE {prov}",
        "ADQUISICIÓN DE PATRULLEROS Y EQUIPAMIENTO DE COMUNICACIÓN POLICIAL PARA {dist}, {prov}",
        "MEJORAMIENTO DEL CENTRO DE OPERACIONES DE EMERGENCIA PROVINCIAL EN {dist}, {prov}",
    ],
}

# Sesgo realista de ejecución por provincia (algunas de sierra alta enfrentan mayor dificultad logística)
PROV_ADVANCE_ADJ: Dict[str, float] = {
    "Trujillo": 0.12,
    "Virú": 0.09,
    "Pacasmayo": 0.06,
    "Chepén": 0.07,
    "Ascope": 0.04,
    "Gran Chimú": -0.02,
    "Otuzco": -0.05,
    "Sánchez Carrión": -0.03,
    "Santiago de Chuco": -0.07,
    "Julcán": -0.10,
    "Bolívar": -0.14,
    "Pataz": -0.11,
}


def build_cartera(n: int = 180, seed: int = 2026) -> pd.DataFrame:
    rng = np.random.default_rng(seed)
    provincias = list(PROVINCIAS_DISTRITOS.keys())

    # Garantizar cobertura de las 12 provincias (al menos 9 inversiones por provincia)
    prov_pool: List[str] = []
    for p in provincias:
        prov_pool.extend([p] * 9)
    # Mayor peso a Trujillo, Pataz, Sánchez Carrión, Otuzco, Ascope, Virú
    extra_weights = np.array([0.22, 0.09, 0.04, 0.06, 0.04, 0.10, 0.07, 0.11, 0.10, 0.05, 0.04, 0.08])
    extra_weights = extra_weights / extra_weights.sum()
    extras = rng.choice(provincias, size=n - len(prov_pool), replace=True, p=extra_weights).tolist()
    prov_pool.extend(extras)
    rng.shuffle(prov_pool)

    # Generar 180 CUIs únicos de 7 dígitos en rango realista Invierte.pe
    cuis = rng.choice(np.arange(2480001, 2699999), size=n, replace=False)

    # Asignar escenarios controlados para asegurar casos borde y todas las alertas OPMI
    scenario_pool = (
        ["pim_cero"] * 8
        + ["sin_devengado"] * 12
        + ["paralizada"] * 11
        + ["foncor_riesgo"] * 18
        + ["et_estancado"] * 16
        + ["brecha_alta"] * 18
        + ["optimo"] * 52
        + ["regular"] * 45
    )
    assert len(scenario_pool) == n
    rng.shuffle(scenario_pool)

    rows = []
    for i in range(n):
        cui = str(int(cuis[i]))
        prov = prov_pool[i]
        dist = str(rng.choice(PROVINCIAS_DISTRITOS[prov]))
        sector = str(rng.choice(SECTORES, p=SECTOR_WEIGHTS))
        scenario = scenario_pool[i]

        # Coherencia entre Sector y UEI
        if sector == "Salud":
            uei = str(rng.choice(["Salud", "Gerencia Regional de Infraestructura"], p=[0.72, 0.28]))
        elif sector == "Transporte":
            uei = str(rng.choice(["PROREGION", "Gerencia Regional de Infraestructura"], p=[0.52, 0.48]))
        elif sector == "Orden Público":
            uei = str(rng.choice(["Sede Central GRLL", "Gerencia Regional de Infraestructura"], p=[0.65, 0.35]))
        else:
            uei = str(rng.choice(["Gerencia Regional de Infraestructura", "Sede Central GRLL", "PROREGION"], p=[0.62, 0.28, 0.10]))

        # Fuente de financiamiento
        if scenario == "foncor_riesgo":
            fuente = "FONCOR"
        elif scenario == "optimo":
            fuente = str(rng.choice(FUENTES, p=[0.28, 0.28, 0.26, 0.18]))
        else:
            fuente = str(rng.choice(FUENTES, p=FUENTE_WEIGHTS))

        # Fase y tipo de inversión coherentes con el escenario
        if scenario == "paralizada":
            fase = "Paralizada"
            tipo_inv = "Proyecto de Inversión"
        elif scenario == "et_estancado":
            fase = "Expediente Técnico (ET)"
            tipo_inv = str(rng.choice(["Proyecto de Inversión", "IOARR"], p=[0.85, 0.15]))
        elif scenario == "optimo":
            fase = str(rng.choice(["Ejecución Física", "IOARR en Ejecución"], p=[0.72, 0.28]))
            tipo_inv = "IOARR" if "IOARR" in fase else "Proyecto de Inversión"
        elif scenario == "pim_cero":
            fase = str(rng.choice(["Expediente Técnico (ET)", "Paralizada", "Ejecución Física"], p=[0.45, 0.25, 0.30]))
            tipo_inv = str(rng.choice(["Proyecto de Inversión", "IOARR"], p=[0.75, 0.25]))
        else:
            fase = str(rng.choice(["Ejecución Física", "IOARR en Ejecución", "Expediente Técnico (ET)"], p=[0.62, 0.20, 0.18]))
            tipo_inv = "IOARR" if "IOARR" in fase else str(rng.choice(["Proyecto de Inversión", "IOARR"], p=[0.82, 0.18]))

        # Nombre realista
        plantilla = str(rng.choice(PLANTILLAS_NOMBRE[sector]))
        num_ref = int(rng.integers(101, 899))
        nombre = plantilla.format(num=num_ref, dist=dist.upper(), prov=prov.upper())
        if tipo_inv == "IOARR" and not nombre.startswith("ADQUISICIÓN"):
            nombre = f"IOARR - RENOVACIÓN Y {nombre}"

        # Código SNIP histórico para proyectos antiguos (~35% de proyectos)
        has_snip = (int(cui) < 2560000) or (rng.random() < 0.22)
        snip = str(int(rng.integers(45000, 385000))) if has_snip else ""

        # Costo actualizado según sector y tipo (en Soles)
        if tipo_inv == "IOARR":
            base_costo = float(rng.lognormal(mean=14.1, sigma=0.65))  # ~S/ 0.7M - 3.5M
            costo_act = float(np.clip(base_costo, 250_000, 8_500_000))
        else:
            sector_mult = {
                "Salud": 1.65,
                "Transporte": 1.50,
                "Saneamiento": 1.25,
                "Educación": 1.05,
                "Agropecuario": 0.90,
                "Orden Público": 0.75,
            }[sector]
            base_costo = float(rng.lognormal(mean=15.3, sigma=0.80)) * sector_mult
            costo_act = float(np.clip(base_costo, 850_000, 95_000_000))
        costo_act = round(costo_act, 2)

        # Devengado acumulado de años anteriores
        if fase == "Expediente Técnico (ET)":
            dev_ant_ratio = float(rng.uniform(0.0, 0.08))
        elif fase == "Paralizada":
            dev_ant_ratio = float(rng.uniform(0.15, 0.58))
        else:
            dev_ant_ratio = float(rng.uniform(0.05, 0.52))
        dev_acum_ant = round(costo_act * dev_ant_ratio, 2)
        saldo_techo = max(0.0, costo_act - dev_acum_ant)

        # PIA y PIM
        if scenario == "pim_cero":
            pia = round(float(rng.choice([0.0, 150_000.0, 420_000.0], p=[0.65, 0.20, 0.15])), 2)
            pim = 0.0
        else:
            pim_frac = float(rng.uniform(0.18, 0.72)) if saldo_techo > 0 else 0.2
            pim = round(max(120_000.0, min(saldo_techo * 0.92, costo_act * pim_frac)), 2)
            pia_factor = float(rng.uniform(0.55, 1.25))
            pia = round(pim * pia_factor, 2)

        # Certificación, Compromiso y Devengado por escenario
        prov_adj = PROV_ADVANCE_ADJ[prov]
        if pim == 0.0:
            cert = 0.0
            comp = 0.0
            dev = 0.0
        elif scenario == "sin_devengado":
            cert = round(pim * float(rng.uniform(0.10, 0.85)), 2)
            comp = round(cert * float(rng.uniform(0.0, 0.55)), 2)
            dev = 0.0
        elif scenario == "paralizada":
            dev_ratio = float(np.clip(rng.uniform(0.0, 0.28), 0.0, 0.28))
            cert_ratio = float(np.clip(dev_ratio + rng.uniform(0.05, 0.45), dev_ratio, 0.92))
            comp_ratio = float(np.clip(dev_ratio + rng.uniform(0.0, 0.20), dev_ratio, cert_ratio))
            cert = round(pim * cert_ratio, 2)
            comp = round(pim * comp_ratio, 2)
            dev = round(pim * dev_ratio, 2)
        elif scenario == "foncor_riesgo":
            dev_ratio = float(np.clip(rng.uniform(0.12, 0.46) + prov_adj * 0.25, 0.08, 0.48))
            cert_ratio = float(np.clip(dev_ratio + rng.uniform(0.18, 0.48), dev_ratio, 0.98))
            comp_ratio = float(np.clip(dev_ratio + rng.uniform(0.08, 0.28), dev_ratio, cert_ratio))
            cert = round(pim * cert_ratio, 2)
            comp = round(pim * comp_ratio, 2)
            dev = round(pim * dev_ratio, 2)
        elif scenario == "et_estancado":
            dev_ratio = float(np.clip(rng.uniform(0.05, 0.42), 0.04, 0.45))
            cert_ratio = float(np.clip(dev_ratio + rng.uniform(0.15, 0.52), dev_ratio, 0.96))
            comp_ratio = float(np.clip(dev_ratio + rng.uniform(0.05, 0.25), dev_ratio, cert_ratio))
            cert = round(pim * cert_ratio, 2)
            comp = round(pim * comp_ratio, 2)
            dev = round(pim * dev_ratio, 2)
        elif scenario == "brecha_alta":
            dev_ratio = float(np.clip(rng.uniform(0.18, 0.56) + prov_adj * 0.3, 0.12, 0.59))
            cert_ratio = float(np.clip(dev_ratio + rng.uniform(0.33, 0.55), dev_ratio + 0.32, 1.0))
            comp_ratio = float(np.clip(dev_ratio + rng.uniform(0.10, 0.30), dev_ratio, cert_ratio))
            cert = round(pim * cert_ratio, 2)
            comp = round(pim * comp_ratio, 2)
            dev = round(pim * dev_ratio, 2)
        elif scenario == "optimo":
            dev_ratio = float(np.clip(rng.uniform(0.75, 0.98) + prov_adj * 0.15, 0.76, 0.99))
            cert_ratio = float(np.clip(dev_ratio + rng.uniform(0.01, 0.14), dev_ratio, 1.0))
            comp_ratio = float(np.clip(dev_ratio + rng.uniform(0.005, 0.08), dev_ratio, cert_ratio))
            cert = round(pim * cert_ratio, 2)
            comp = round(pim * comp_ratio, 2)
            dev = round(pim * dev_ratio, 2)
        else:  # regular
            dev_ratio = float(np.clip(rng.uniform(0.45, 0.74) + prov_adj * 0.4, 0.42, 0.745))
            cert_ratio = float(np.clip(dev_ratio + rng.uniform(0.06, 0.25), dev_ratio, 0.99))
            comp_ratio = float(np.clip(dev_ratio + rng.uniform(0.02, 0.16), dev_ratio, cert_ratio))
            cert = round(pim * cert_ratio, 2)
            comp = round(pim * comp_ratio, 2)
            dev = round(pim * dev_ratio, 2)

        # Asegurar consistencia contable Costo_Actualizado >= Devengado_Acum_Ant + Devengado
        if dev_acum_ant + dev > costo_act:
            costo_act = round(dev_acum_ant + dev, 2)

        rows.append(
            {
                "Código Único (CUI)": cui,
                "Código SNIP": snip,
                "Nombre de la Inversión": nombre,
                "Función / Sector": sector,
                "Fuente de Financiamiento": fuente,
                "Provincia": prov,
                "Distrito": dist,
                "UEI": uei,
                "Tipo de Inversión": tipo_inv,
                "Fase / Estado": fase,
                "Costo Actualizado": costo_act,
                "Devengado Acum. Anterior": dev_acum_ant,
                "PIA": pia,
                "PIM": pim,
                "Certificación": cert,
                "Compromiso Anual": comp,
                "Devengado": dev,
            }
        )

    df = pd.DataFrame(rows)
    # Ordenar por PIM descendente para lectura natural
    df = df.sort_values(by=["PIM", "Costo Actualizado"], ascending=[False, False]).reset_index(drop=True)
    return df


def save_styled_demo_excel(df: pd.DataFrame, out_path: Path) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Cartera_SIAF_GORELL"

    headers = list(df.columns)
    header_fill = PatternFill("solid", fgColor="1B365D")
    header_font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    data_font = Font(name="Segoe UI", size=9.5, color="1F2937")
    thin_gray = Side(style="thin", color="D1D5DB")
    border = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)

    ws.append(headers)
    ws.row_dimensions[1].height = 28
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    money_cols = {
        "Costo Actualizado",
        "Devengado Acum. Anterior",
        "PIA",
        "PIM",
        "Certificación",
        "Compromiso Anual",
        "Devengado",
    }
    text_code_cols = {"Código Único (CUI)", "Código SNIP"}

    for r_idx, row in enumerate(df.itertuples(index=False, name=None), start=2):
        ws.append(list(row))
        ws.row_dimensions[r_idx].height = 20
        use_zebra = (r_idx % 2 == 1)
        for c_idx, col_name in enumerate(headers, start=1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.font = data_font
            cell.border = border
            if use_zebra:
                cell.fill = zebra_fill
            if col_name in money_cols:
                cell.number_format = '"S/" #,##0.00'
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name in text_code_cols:
                cell.number_format = "@"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_name == "Nombre de la Inversión":
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    # Autoajuste seguro de ancho de columnas
    for c_idx, col_name in enumerate(headers, start=1):
        col_letter = get_column_letter(c_idx)
        if col_name == "Nombre de la Inversión":
            ws.column_dimensions[col_letter].width = 48
            continue
        max_len = len(str(col_name))
        for r_idx in range(2, len(df) + 2):
            val = ws.cell(row=r_idx, column=c_idx).value
            if val is not None:
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 32)

    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(df) + 1}"
    wb.save(out_path)


def main() -> None:
    base_dir = Path(__file__).resolve().parent
    out_path = base_dir / "data" / "cartera_gorell_demo.xlsx"
    df = build_cartera(n=180, seed=2026)
    save_styled_demo_excel(df, out_path)

    total_pim = df["PIM"].sum()
    total_dev = df["Devengado"].sum()
    pct = (total_dev / total_pim * 100.0) if total_pim > 0 else 0.0
    print(f"Generado: {out_path}")
    print(f"Total inversiones: {len(df)} | Provincias: {df['Provincia'].nunique()} | Sectores: {df['Función / Sector'].nunique()}")
    print(f"PIA: S/ {df['PIA'].sum():,.2f} | PIM: S/ {total_pim:,.2f} | Devengado: S/ {total_dev:,.2f} ({pct:.1f}%)")
    print(f"Casos PIM = 0: {(df['PIM'] == 0).sum()} | PIM > 0 sin Devengado: {((df['PIM'] > 0) & (df['Devengado'] == 0)).sum()}")


if __name__ == "__main__":
    main()
