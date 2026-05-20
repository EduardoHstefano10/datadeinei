"""
Limpieza y consolidación de monitoreo ambiental - Componente Aire
=================================================================
Flujo:
  1. Cargar EAC, EAF, EAT y agregar columna 'origen'.
  2. Normalizar nombres de columnas y tipos.
  3. Limpiar columna 'valor' (coma decimal, '<L.C.', etc.).
  4. Estandarizar Datum / Zona UTM.
  5. Convertir UTM (zonas 17S, 18S, 19S) a lat/lon (EPSG:4326).
  6. Spatial join con shapefile oficial de distritos del Perú -> UBIGEO.
  7. Validar que los puntos caigan dentro del Perú.
  8. Agregar año y agregar métricas por UBIGEO y parámetro.
  9. Exportar Excel con varias hojas: maestro, agregado, fuera_peru.

Librerías: pandas, numpy, geopandas, pyproj, shapely, openpyxl
"""

from __future__ import annotations

import re
import unicodedata
from pathlib import Path

import numpy as np
import pandas as pd
import geopandas as gpd
from shapely.geometry import Point
from pyproj import Transformer


# --------------------------------------------------------------------------
# 0. Configuración
# --------------------------------------------------------------------------
BASE = Path(__file__).parent / "data"
INPUT_FILES = {
    "EAC": BASE / "EAC.xlsx",
    "EAF": BASE / "EAF.xlsx",
    "EAT": BASE / "EAT.xlsx",
}
DISTRITOS_SHP = BASE / "peru_distritos.geojson"   # distritos oficiales del Perú
OUTPUT_XLSX   = BASE / "aire_maestro_limpio.xlsx"


# --------------------------------------------------------------------------
# 1. Utilidades de normalización
# --------------------------------------------------------------------------
def _strip_accents(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", str(text))
    return "".join(c for c in nfkd if not unicodedata.combining(c))


def normalize_colname(c: str) -> str:
    c = _strip_accents(c).lower().strip()
    c = re.sub(r"[^a-z0-9]+", "_", c)
    return c.strip("_")


# Mapeo de columnas reales -> nombre canónico
COL_MAP = {
    "numero_de_informe":            "numero_informe",
    "n_de_informe":                 "numero_informe",
    "nombre_de_la_evaluacion":      "nombre_evaluacion",
    "etapa":                        "etapa",
    "componente_ambiental":         "componente",
    "procedencia_de_la_muestra":    "procedencia",
    "nombre_del_punto":             "punto",
    "este":                         "este",
    "norte":                        "norte",
    "altitud":                      "altitud",
    "zona":                         "zona",
    "datum":                        "datum",
    "descripcion_de_ubicacion":     "descripcion_ubicacion",
    "tipo_de_muestra":              "tipo_muestra",
    "tipo_de_analisis":             "tipo_analisis",
    "periodo":                      "periodo",
    "fecha_inicio":                 "fecha_inicio",
    "hora_inicio":                  "hora_inicio",
    "fecha_fin":                    "fecha_fin",
    "hora_fin":                     "hora_fin",
    "valor":                        "valor",
    "parametro":                    "parametro",
    "unidad_de_medida":             "unidad",
}


def standardize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [normalize_colname(c) for c in df.columns]
    df = df.rename(columns={k: v for k, v in COL_MAP.items() if k in df.columns})
    return df


# --------------------------------------------------------------------------
# 2. Limpieza de valores
# --------------------------------------------------------------------------
def clean_valor(x):
    """Convierte valor numérico tolerando coma decimal y '<L.C.' / 'N.D.'"""
    if pd.isna(x):
        return np.nan
    s = str(x).strip()
    if s == "" or s.upper() in {"ND", "N.D.", "NA", "S/D"}:
        return np.nan
    # '<L.C.' o '<0.05' -> tomamos la mitad del límite como convención (opcional)
    m = re.match(r"^\s*<\s*([\d\.,]+)?", s)
    if m:
        num = m.group(1)
        if num is None:
            return np.nan
        s = num
    # quitar separador de miles y normalizar coma decimal
    s = s.replace(" ", "")
    if s.count(",") and not s.count("."):
        s = s.replace(",", ".")
    else:
        s = s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        return np.nan


def clean_datum(x):
    if pd.isna(x):
        return np.nan
    s = _strip_accents(str(x)).upper().replace(" ", "")
    if "WGS84" in s:
        return "WGS84"
    if "PSAD56" in s:
        return "PSAD56"
    return s


def clean_zona(x):
    """Devuelve un entero 17, 18 ó 19 (zonas UTM válidas en Perú)."""
    if pd.isna(x):
        return np.nan
    s = re.sub(r"[^\d]", "", str(x))
    try:
        z = int(s)
        return z if z in (17, 18, 19) else np.nan
    except ValueError:
        return np.nan


# --------------------------------------------------------------------------
# 3. Cargar y consolidar
# --------------------------------------------------------------------------
def load_one(path: str, origen: str) -> pd.DataFrame:
    df = pd.read_excel(path)
    df = standardize_columns(df)
    df["origen"] = origen
    return df


def load_all() -> pd.DataFrame:
    frames = [load_one(p, o) for o, p in INPUT_FILES.items()]
    df = pd.concat(frames, ignore_index=True, sort=False)

    df["valor"]  = df["valor"].apply(clean_valor)
    df["datum"]  = df["datum"].apply(clean_datum)
    df["zona"]   = df["zona"].apply(clean_zona)
    for c in ("este", "norte", "altitud"):
        df[c] = pd.to_numeric(df[c], errors="coerce")

    df["fecha_inicio"] = pd.to_datetime(df["fecha_inicio"], errors="coerce")
    df["fecha_fin"]    = pd.to_datetime(df["fecha_fin"],    errors="coerce")
    df["anio"]         = df["fecha_inicio"].dt.year

    for c in ("parametro", "unidad", "tipo_analisis", "etapa", "punto"):
        if c in df.columns:
            df[c] = df[c].astype(str).str.strip()
    return df


# --------------------------------------------------------------------------
# 4. UTM -> lat/lon
# --------------------------------------------------------------------------
# EPSG para UTM sur en WGS84 -> 327{zona}; para PSAD56 -> 248{zona}
EPSG_UTM = {
    ("WGS84", 17): 32717, ("WGS84", 18): 32718, ("WGS84", 19): 32719,
    ("PSAD56", 17): 24817, ("PSAD56", 18): 24818, ("PSAD56", 19): 24819,
}

_transformers: dict[tuple[str, int], Transformer] = {}


def _transformer_for(datum: str, zona: int) -> Transformer | None:
    key = (datum, zona)
    if key not in EPSG_UTM:
        return None
    if key not in _transformers:
        _transformers[key] = Transformer.from_crs(
            EPSG_UTM[key], 4326, always_xy=True
        )
    return _transformers[key]


def utm_to_latlon(row):
    datum = row["datum"] if row["datum"] in ("WGS84", "PSAD56") else "WGS84"
    zona  = row["zona"]
    if pd.isna(zona) or pd.isna(row["este"]) or pd.isna(row["norte"]):
        return pd.Series([np.nan, np.nan])
    tr = _transformer_for(datum, int(zona))
    if tr is None:
        return pd.Series([np.nan, np.nan])
    lon, lat = tr.transform(row["este"], row["norte"])
    return pd.Series([lat, lon])


# --------------------------------------------------------------------------
# 5. Spatial join con distritos -> UBIGEO
# --------------------------------------------------------------------------
def assign_ubigeo(df: pd.DataFrame, shp_path: str) -> pd.DataFrame:
    distritos = gpd.read_file(shp_path).to_crs(4326)
    # Normalizar nombres del shapefile (INEI suele usar IDDIST, NOMBDIST, etc.)
    rename = {}
    for c in distritos.columns:
        cn = normalize_colname(c)
        if cn in {"ubigeo", "iddist", "ccdd_ccpp"}:        rename[c] = "ubigeo"
        elif cn in {"distrito", "nombdist", "nomb_dist"}:  rename[c] = "distrito"
        elif cn in {"provincia", "nombprov", "nomb_prov"}: rename[c] = "provincia"
        elif cn in {"departamento", "nombdep", "nomb_dep"}: rename[c] = "departamento"
    distritos = distritos.rename(columns=rename)

    geom = [Point(xy) if not (pd.isna(xy[0]) or pd.isna(xy[1])) else None
            for xy in zip(df["longitud"], df["latitud"])]
    gdf = gpd.GeoDataFrame(df, geometry=geom, crs=4326)

    joined = gpd.sjoin(
        gdf,
        distritos[["ubigeo", "distrito", "provincia", "departamento", "geometry"]],
        how="left", predicate="within",
    ).drop(columns=["index_right", "geometry"])
    return joined


# --------------------------------------------------------------------------
# 6. Validación: ¿el punto cae en Perú?
# --------------------------------------------------------------------------
PERU_BBOX = (-81.5, -18.5, -68.5, 0.5)  # lon_min, lat_min, lon_max, lat_max


def validar_dentro_peru(df: pd.DataFrame) -> pd.DataFrame:
    lon_ok = df["longitud"].between(PERU_BBOX[0], PERU_BBOX[2])
    lat_ok = df["latitud"].between(PERU_BBOX[1], PERU_BBOX[3])
    df["en_peru_bbox"] = lon_ok & lat_ok
    df["ubigeo_asignado"] = df["ubigeo"].notna()
    return df


# --------------------------------------------------------------------------
# 7. Agregación por UBIGEO (preparado para cruce con ENDES)
# --------------------------------------------------------------------------
def agregar_por_ubigeo(df: pd.DataFrame) -> pd.DataFrame:
    base = df.dropna(subset=["ubigeo", "valor", "parametro"])
    agg = (
        base.groupby(["ubigeo", "departamento", "provincia", "distrito",
                      "parametro", "unidad", "anio"], dropna=False)["valor"]
            .agg(promedio="mean", maximo="max", minimo="min", n="count")
            .reset_index()
    )
    return agg


# --------------------------------------------------------------------------
# 8. Pipeline principal
# --------------------------------------------------------------------------
COLS_FINAL = [
    "origen", "numero_informe", "nombre_evaluacion", "etapa", "punto",
    "fecha_inicio", "fecha_fin", "anio", "parametro", "valor", "unidad",
    "tipo_analisis", "este", "norte", "zona", "datum",
    "latitud", "longitud", "ubigeo", "distrito", "provincia", "departamento",
]


def main():
    print("[1/5] Cargando y consolidando EAC/EAF/EAT...")
    df = load_all()

    print("[2/5] Convirtiendo UTM -> lat/lon...")
    df[["latitud", "longitud"]] = df.apply(utm_to_latlon, axis=1)

    print("[3/5] Spatial join con distritos del Perú...")
    df = assign_ubigeo(df, DISTRITOS_SHP)

    print("[4/5] Validando cobertura en Perú...")
    df = validar_dentro_peru(df)
    fuera = df[~df["en_peru_bbox"] | ~df["ubigeo_asignado"]]
    print(f"   - Puntos fuera de Perú o sin UBIGEO: {len(fuera)}")

    print("[5/5] Agregando por UBIGEO...")
    cols = [c for c in COLS_FINAL if c in df.columns]
    maestro = df[cols].copy()
    agregado = agregar_por_ubigeo(df)

    with pd.ExcelWriter(OUTPUT_XLSX, engine="openpyxl") as xls:
        maestro.to_excel(xls,  sheet_name="maestro_aire",  index=False)
        agregado.to_excel(xls, sheet_name="agregado_ubigeo", index=False)
        fuera.to_excel(xls,    sheet_name="fuera_peru",    index=False)

    print(f"OK -> {OUTPUT_XLSX}")
    print(f"   maestro: {len(maestro)} filas | agregado: {len(agregado)} filas")


if __name__ == "__main__":
    main()
