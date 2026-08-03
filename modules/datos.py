from __future__ import annotations

import unicodedata
from typing import Iterable

import pandas as pd

LEGACY_SHEET = "Evaluación Kinésica"
NEW_SHEET = "Evaluaciones"
LEGACY_HEADER_ROW = 3

REQUIRED_COLUMNS = [
    "RUT", "Nombre completo", "Empresa", "Faena", "Área", "Cargo", "Turno",
    "Edad", "Sexo", "Fecha evaluación", "Evaluador", "Momento evaluación",
    "EVA general",
    "Dolor cervical", "Dolor hombro derecho", "Dolor hombro izquierdo",
    "Dolor dorsal", "Dolor lumbar", "Dolor cadera",
    "Dolor rodilla derecha", "Dolor rodilla izquierda",
    "Dolor tobillo derecho", "Dolor tobillo izquierdo",
    "Movilidad cervical", "Movilidad hombro", "Movilidad columna",
    "Movilidad cadera", "Movilidad rodilla", "Movilidad tobillo",
    "Movilidad total",
    "Mano dominante", "Handgrip derecha (kg)", "Handgrip izquierda (kg)",
    "Handgrip promedio (kg)", "Asimetría handgrip (%)",
    "Sit to Stand 30 s (rep.)", "Dolor Sit to Stand",
    "Single Leg Balance derecho (s)", "Single Leg Balance izquierdo (s)",
    "Single Leg Balance promedio (s)",
    "IPAQ", "Tiempo sentado (min/día)",
    "Presión arterial sistólica", "Presión arterial diastólica",
    "Frecuencia cardíaca reposo",
    "Cuestionario funcional", "Puntaje cuestionario funcional",
    "Clasificación funcional", "Clasificación de riesgo",
    "Recomendación profesional",
]

NUMERIC_COLUMNS = [
    "Edad", "EVA general",
    "Dolor cervical", "Dolor hombro derecho", "Dolor hombro izquierdo",
    "Dolor dorsal", "Dolor lumbar", "Dolor cadera",
    "Dolor rodilla derecha", "Dolor rodilla izquierda",
    "Dolor tobillo derecho", "Dolor tobillo izquierdo",
    "Movilidad cervical", "Movilidad hombro", "Movilidad columna",
    "Movilidad cadera", "Movilidad rodilla", "Movilidad tobillo",
    "Movilidad total",
    "Handgrip derecha (kg)", "Handgrip izquierda (kg)",
    "Handgrip promedio (kg)", "Asimetría handgrip (%)",
    "Sit to Stand 30 s (rep.)",
    "Single Leg Balance derecho (s)", "Single Leg Balance izquierdo (s)",
    "Single Leg Balance promedio (s)",
    "Tiempo sentado (min/día)",
    "Presión arterial sistólica", "Presión arterial diastólica",
    "Frecuencia cardíaca reposo", "Puntaje cuestionario funcional",
]


def _normalise(value: object) -> str:
    text = str(value).strip().lower()
    text = unicodedata.normalize("NFKD", text)
    return "".join(char for char in text if not unicodedata.combining(char))


def _read_source(file_or_path) -> pd.DataFrame:
    """Lee tanto la plantilla antigua como el nuevo Excel longitudinal."""
    book = pd.ExcelFile(file_or_path, engine="openpyxl")

    if NEW_SHEET in book.sheet_names:
        return pd.read_excel(book, sheet_name=NEW_SHEET, header=0)

    if LEGACY_SHEET in book.sheet_names:
        return pd.read_excel(book, sheet_name=LEGACY_SHEET, header=LEGACY_HEADER_ROW)

    # Último respaldo: intenta leer la primera hoja y detectar el encabezado.
    preview = pd.read_excel(book, sheet_name=book.sheet_names[0], header=None, nrows=8)
    header_row = 0
    for idx, row in preview.iterrows():
        normalised = {_normalise(value) for value in row.dropna().tolist()}
        if "id_trabajador" in normalised or "rut" in normalised:
            header_row = int(idx)
            break
    return pd.read_excel(book, sheet_name=book.sheet_names[0], header=header_row)


def _map_new_template(df: pd.DataFrame) -> pd.DataFrame:
    """Convierte las columnas del Excel 2026 al formato usado por la interfaz actual."""
    if "ID_TRABAJADOR" not in df.columns:
        return df

    result = pd.DataFrame(index=df.index)

    direct = {
        "ID_TRABAJADOR": "RUT",
        "NOMBRE": "Nombre completo",
        "EMPRESA": "Empresa",
        "FAENA": "Faena",
        "AREA": "Área",
        "CARGO": "Cargo",
        "TURNO": "Turno",
        "EDAD": "Edad",
        "SEXO": "Sexo",
        "FECHA_EVALUACION": "Fecha evaluación",
        "MOMENTO_EVALUACION": "Momento evaluación",
        "EVA_DOLOR": "EVA general",
        "HANDGRIP_DER_KG": "Handgrip derecha (kg)",
        "HANDGRIP_IZQ_KG": "Handgrip izquierda (kg)",
        "ASIMETRIA_HANDGRIP_PCT": "Asimetría handgrip (%)",
        "STS_30S_REP": "Sit to Stand 30 s (rep.)",
        "EQUILIBRIO_DER_S": "Single Leg Balance derecho (s)",
        "EQUILIBRIO_IZQ_S": "Single Leg Balance izquierdo (s)",
        "EQUILIBRIO_PROMEDIO_S": "Single Leg Balance promedio (s)",
        "IPAQ_NIVEL": "IPAQ",
        "PRESION_SISTOLICA": "Presión arterial sistólica",
        "PRESION_DIASTOLICA": "Presión arterial diastólica",
        "FRECUENCIA_CARDIACA": "Frecuencia cardíaca reposo",
        "TIPO_CUESTIONARIO_FUNCIONAL": "Cuestionario funcional",
        "PUNTAJE_FUNCIONAL": "Puntaje cuestionario funcional",
        "SEVERIDAD_FUNCIONAL": "Clasificación funcional",
        "RIESGO_MUSCULOESQUELETICO": "Clasificación de riesgo",
        "RECOMENDACION_PROFESIONAL": "Recomendación profesional",
    }
    for source, target in direct.items():
        result[target] = df[source] if source in df.columns else pd.NA

    # Campos derivados y equivalencias para mantener intacta la interfaz existente.
    result["Evaluador"] = "Equipo Activa Tu Vida"
    result["Mano dominante"] = "Sin registro"
    result["Dolor Sit to Stand"] = pd.NA
    result["Tiempo sentado (min/día)"] = pd.NA

    result["Handgrip promedio (kg)"] = result[
        ["Handgrip derecha (kg)", "Handgrip izquierda (kg)"]
    ].mean(axis=1)

    pain_map = {
        "DOLOR_CERVICAL": ["Dolor cervical"],
        "DOLOR_HOMBRO": ["Dolor hombro derecho", "Dolor hombro izquierdo"],
        "DOLOR_DORSAL": ["Dolor dorsal"],
        "DOLOR_LUMBAR": ["Dolor lumbar"],
        "DOLOR_RODILLA": ["Dolor rodilla derecha", "Dolor rodilla izquierda"],
        "DOLOR_MUNECA_MANO": [],
    }
    eva = pd.to_numeric(result["EVA general"], errors="coerce").fillna(0)
    for source, targets in pain_map.items():
        present = pd.to_numeric(df.get(source, 0), errors="coerce").fillna(0)
        for target in targets:
            result[target] = present * eva

    for target in [
        "Dolor cadera", "Dolor tobillo derecho", "Dolor tobillo izquierdo"
    ]:
        result[target] = 0

    mobility_map = {
        "MOVILIDAD_HOMBRO_PCT": "Movilidad hombro",
        "MOVILIDAD_TRONCO_PCT": "Movilidad columna",
        "MOVILIDAD_CADERA_PCT": "Movilidad cadera",
        "MOVILIDAD_TOBILLO_PCT": "Movilidad tobillo",
        "MOVILIDAD_GLOBAL_PCT": "Movilidad total",
    }
    for source, target in mobility_map.items():
        result[target] = df[source] if source in df.columns else pd.NA

    result["Movilidad cervical"] = result["Movilidad columna"]
    result["Movilidad rodilla"] = result["Movilidad cadera"]

    # Conserva además todas las columnas originales para las fases de evolución.
    for column in df.columns:
        if column not in result.columns:
            result[column] = df[column]

    return result


def load_excel(file_or_path) -> pd.DataFrame:
    df = _read_source(file_or_path)
    df.columns = [str(column).strip() for column in df.columns]
    df = df.dropna(how="all")
    df = _map_new_template(df)

    if "RUT" in df.columns:
        df = df[df["RUT"].notna()].copy()

    if "Momento evaluación" not in df.columns:
        df["Momento evaluación"] = "Inicial"

    for column in NUMERIC_COLUMNS:
        if column in df.columns:
            df[column] = pd.to_numeric(df[column], errors="coerce")

    if "Fecha evaluación" in df.columns:
        df["Fecha evaluación"] = pd.to_datetime(df["Fecha evaluación"], errors="coerce")

    return df.reset_index(drop=True)


def validate_columns(df: pd.DataFrame) -> list[str]:
    return [column for column in REQUIRED_COLUMNS if column not in df.columns]


def filter_moment(df: pd.DataFrame, moment: str) -> pd.DataFrame:
    result = df.copy()
    if moment == "Todas":
        return result

    if moment == "Última disponible":
        return (
            result.sort_values("Fecha evaluación")
            .groupby("RUT", as_index=False, group_keys=False)
            .tail(1)
            .reset_index(drop=True)
        )

    return result[
        result["Momento evaluación"].astype(str).str.casefold() == moment.casefold()
    ].copy()


def apply_filters(
    df: pd.DataFrame,
    area: str = "Todas",
    shift: str = "Todos",
    search: str = "",
) -> pd.DataFrame:
    result = df.copy()

    if area != "Todas":
        result = result[result["Área"].astype(str) == area]

    if shift != "Todos":
        result = result[result["Turno"].astype(str) == shift]

    if search.strip():
        mask = (
            result["Nombre completo"].astype(str).str.contains(search, case=False, na=False)
            | result["RUT"].astype(str).str.contains(search, case=False, na=False)
        )
        result = result[mask]

    return result
