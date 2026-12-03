import re
import unicodedata
from pathlib import Path
from typing import Callable, Dict, List, Optional, Set, Tuple

import numpy as np
import pandas as pd

from cartera_processor import (
    AsesoresService,
    NoContactarService,
    clean_id_value,
    clean_policy_value,
    find_column_name,
    parse_numeric,
    read_uploaded_file,
)

OTRAS_ASEGURADORAS_SHEET = "Otras aseguradoras"

OTRAS_ASEGURADORAS_COLUMNS = [
    "Aseguradora",
    "Póliza",
    "Nº ident.fis.1",
    "Nombre Tomador",
    "Solución",
    "Placa",
    "Días Cartera",
    "Saldo a pagar",
    "Fecha Límite / Vigencia",
    "Estado",
    "Teléfono",
    "Asesor principal",
    "Estado_Contacto",
    "Observaciones",
    "Archivo Origen",
]

_INSURER_FILENAME_KEYWORDS: List[Tuple[str, str]] = [
    ("allianz", "Allianz"),
    ("hdi", "HDI Seguros"),
    ("sbs", "SBS Seguros"),
    ("bolivar", "Seguros Bolívar"),
    ("estado", "Seguros del Estado"),
    ("mundial", "Seguros Mundial"),
    ("liberty", "Liberty Seguros"),
    ("solidaria", "Aseguradora Solidaria"),
    ("previsora", "La Previsora"),
    ("equidad", "La Equidad Seguros"),
    ("mapfre", "MAPFRE"),
    ("axa", "AXA Colpatria"),
    ("colpatria", "AXA Colpatria"),
    ("zurich", "Zurich"),
    ("chubb", "Chubb"),
    ("qualitas", "Quálitas"),
    ("finesa", "Finesa"),
    ("credivalores", "Credivalores"),
]

_MONTH_YEAR_RE = re.compile(
    r"^(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre)\s+\d{4}$",
    re.IGNORECASE,
)


def _strip_accents(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch))


def _normalize_col_key(name: str) -> str:
    """Normaliza un nombre de columna quitando tildes, espacios, puntuación y mayúsculas."""
    clean = _strip_accents(str(name).replace("\xa0", " "))
    return re.sub(r"[\s\._\-º°/]+", "", clean).lower()


def _fix_mojibake(text: str) -> str:
    """Corrige texto UTF-8 decodificado por error como Latin-1 (ej. PÃ\x93LIZA -> PÓLIZA)."""
    if "Ã" not in text and "Â" not in text:
        return text
    try:
        return text.encode("latin1").decode("utf-8")
    except (UnicodeEncodeError, UnicodeDecodeError):
        return text


def _clean_text(val) -> str:
    """Limpia espacios, NBSP y valores nulos manteniendo texto legible."""
    if pd.isna(val) or val is None:
        return ""
    s = str(val).replace("\xa0", " ").strip()
    if s.lower() in ("nan", "none", "null", "<na>"):
        return ""
    return _fix_mojibake(re.sub(r"\s+", " ", s)).strip()


def _infer_insurer_from_filename(filename: str) -> Optional[str]:
    """Infiere el nombre de la aseguradora si aparece en el nombre del archivo."""
    stem = _strip_accents(Path(filename).stem).lower()
    for keyword, label in _INSURER_FILENAME_KEYWORDS:
        if re.search(rf"(?<![a-z0-9]){re.escape(keyword)}(?![a-z0-9])", stem) or keyword in stem:
            return label
    return None


def _build_col_lookup(df: pd.DataFrame) -> Dict[str, str]:
    """Mapa {clave_normalizada: nombre_original} conservando la primera ocurrencia."""
    lookup: Dict[str, str] = {}
    for col in df.columns:
        col_str = str(col)
        if col_str.startswith("Unnamed:"):
            continue
        key = _normalize_col_key(col_str)
        if key and key not in lookup:
            lookup[key] = col_str
    return lookup


def _series_text(df: pd.DataFrame, lookup: Dict[str, str], keys: List[str]) -> pd.Series:
    """Obtiene una serie de texto limpio para la primera clave encontrada."""
    for key in keys:
        if key in lookup:
            return df[lookup[key]].apply(_clean_text)
    return pd.Series([""] * len(df), index=df.index, dtype=str)


def _series_numeric(df: pd.DataFrame, lookup: Dict[str, str], keys: List[str]) -> pd.Series:
    """Obtiene una serie numérica para la primera clave encontrada."""
    for key in keys:
        if key in lookup:
            return parse_numeric(df[lookup[key]])
    return pd.Series([0.0] * len(df), index=df.index, dtype=float)


def _promote_header_if_needed(df: pd.DataFrame) -> pd.DataFrame:
    """Si un Excel trae filas de título antes del encabezado real, promueve la fila de cabecera."""
    if df.empty or len(df.columns) == 0:
        return df
    unnamed_ratio = sum(str(c).startswith("Unnamed:") for c in df.columns) / len(df.columns)
    if unnamed_ratio <= 0.6:
        return df

    header_tokens = {"poliza", "tomador", "asegurado", "saldo", "prima", "identificacion", "cedula", "ramo", "credito"}
    for idx in range(min(10, len(df))):
        row_vals = [_clean_text(v) for v in df.iloc[idx].tolist()]
        norm_vals = {_normalize_col_key(v) for v in row_vals if v}
        if len([v for v in row_vals if v]) >= 4 and (norm_vals & header_tokens):
            new_cols = [v if v else f"Unnamed: {i}" for i, v in enumerate(row_vals)]
            promoted = df.iloc[idx + 1 :].copy()
            promoted.columns = new_cols
            promoted.reset_index(drop=True, inplace=True)
            return promoted
    return df


def detect_insurer_format(df: pd.DataFrame) -> str:
    """Identifica el formato estructural del informe de otra aseguradora."""
    keys = set(_build_col_lookup(df).keys())

    if {"nroreferencia", "nrocredito", "saldodelcredito"} <= keys or (
        {"nrocredito", "fechadeotorgamiento", "saldodelcredito"} <= keys
    ):
        return "credito_financiacion"
    if {"productosbu", "agrupacionramo", "numerodepoliza", "valortotal"} <= keys or (
        {"edaddelacartera", "diasmora", "numerodepoliza"} <= keys
    ):
        return "hdi"
    if {"nocredito", "noidentificacion", "diasmora", "nopoliza", "aseguradora"} <= keys:
        return "finesa_multi"
    if {"codigoagente", "idpv", "nombreasegurado", "numeropoliza", "saldoneto"} <= keys or (
        {"diasantiguedad", "saldoneto", "numeropoliza"} <= keys
    ):
        return "sbs"
    if {"sucursal", "ramo", "poliza", "nittomador", "primatotal"} <= keys or (
        {"diasdeemision", "primatotal", "poliza"} <= keys
    ):
        return "estado_emision"
    if {"clientetomador", "finivig", "flimitepago", "carteratotal"} <= keys or (
        {"nombremacroramo", "carteratotal", "poliza"} <= keys
    ):
        return "allianz"
    return "generic"


def _extract_credito_unnamed_fields(df: pd.DataFrame) -> Tuple[pd.Series, pd.Series]:
    """Extrae teléfono y notas de seguimiento de columnas sin encabezado en informes de crédito."""
    unnamed_cols = [c for c in df.columns if str(c).startswith("Unnamed:") or not _clean_text(c)]
    phones: List[str] = []
    notes: List[str] = []
    date_re = re.compile(r"^\d{4}-\d{2}-\d{2}$")

    for _, row in df.iterrows():
        found_phone = ""
        found_note = ""
        for col in unnamed_cols:
            val = _clean_text(row[col])
            if not val or date_re.match(val):
                continue
            digits = re.sub(r"\D", "", val)
            if not found_phone and len(digits) >= 7 and not re.search(r"[a-zA-Z]{3,}", val):
                found_phone = val
            elif not found_note and (len(val) > 4 and (" " in val or re.search(r"[a-zA-Z]{4,}", val))):
                found_note = val
        phones.append(found_phone)
        notes.append(found_note)

    return pd.Series(phones, index=df.index, dtype=str), pd.Series(notes, index=df.index, dtype=str)


def _compute_allianz_days(
    df: pd.DataFrame,
    lookup: Dict[str, str],
    reference_date: pd.Timestamp,
) -> Tuple[pd.Series, pd.Series]:
    """Calcula días de cartera respecto a F. Límite Pago o rangos de vencimiento en Allianz."""
    limit_raw = _series_text(df, lookup, ["flimitepago"])
    limit_dates = pd.to_datetime(limit_raw, errors="coerce")

    b_180 = _series_numeric(df, lookup, ["180+"])
    b_91 = _series_numeric(df, lookup, ["91180"])
    b_31 = _series_numeric(df, lookup, ["3190"])
    b_1 = _series_numeric(df, lookup, ["130"])

    days_list: List[Optional[int]] = []
    obs_list: List[str] = []

    for idx in df.index:
        dt = limit_dates.loc[idx]
        if pd.notna(dt):
            days_list.append(int((reference_date - dt.normalize()).days))
            obs_list.append("Días calc. vs F. Límite Pago")
        elif b_180.loc[idx] > 0:
            days_list.append(180)
            obs_list.append("Días estimados (rango 180+)")
        elif b_91.loc[idx] > 0:
            days_list.append(91)
            obs_list.append("Días estimados (rango 91-180)")
        elif b_31.loc[idx] > 0:
            days_list.append(31)
            obs_list.append("Días estimados (rango 31-90)")
        elif b_1.loc[idx] > 0:
            days_list.append(1)
            obs_list.append("Días estimados (rango 1-30)")
        else:
            days_list.append(0)
            obs_list.append("Sin fecha límite de pago")

    return pd.Series(days_list, index=df.index, dtype="float64"), pd.Series(obs_list, index=df.index, dtype=str)


def _map_credito_financiacion(df: pd.DataFrame, lookup: Dict[str, str], filename: str, _ref: pd.Timestamp) -> pd.DataFrame:
    phones, notes = _extract_credito_unnamed_fields(df)
    insurer = _infer_insurer_from_filename(filename) or "Financiación / Crédito"
    return pd.DataFrame({
        "Aseguradora": insurer,
        "Póliza": _series_text(df, lookup, ["poliza"]).apply(clean_policy_value),
        "Nº ident.fis.1": _series_text(df, lookup, ["cedula", "identificacion"]).apply(clean_id_value),
        "Nombre Tomador": _series_text(df, lookup, ["nombredeltomador", "tomador"]),
        "Solución": "",
        "Placa": "",
        "Días Cartera": np.nan,
        "Saldo a pagar": _series_numeric(df, lookup, ["saldodelcredito", "valordelcredito"]),
        "Fecha Límite / Vigencia": _series_text(df, lookup, ["fechadecancelacion", "fechadeotorgamiento"]),
        "Estado": _series_text(df, lookup, ["estado"]),
        "Teléfono": phones,
        "Observaciones": notes,
        "Archivo Origen": filename,
    })


def _map_hdi(df: pd.DataFrame, lookup: Dict[str, str], filename: str, _ref: pd.Timestamp) -> pd.DataFrame:
    agrupacion = _series_text(df, lookup, ["agrupacionramo"])
    producto = _series_text(df, lookup, ["productosbu", "ramo"])
    solucion = agrupacion.where(agrupacion != "", producto)
    insurer = "HDI Seguros" if agrupacion.str.contains("HDI", case=False, na=False).any() else (
        _infer_insurer_from_filename(filename) or "HDI Seguros"
    )
    return pd.DataFrame({
        "Aseguradora": insurer,
        "Póliza": _series_text(df, lookup, ["numerodepoliza"]).apply(clean_policy_value),
        "Nº ident.fis.1": _series_text(df, lookup, ["numeroidentificacioncliente"]).apply(clean_id_value),
        "Nombre Tomador": _series_text(df, lookup, ["tomador"]),
        "Solución": solucion,
        "Placa": _series_text(df, lookup, ["placa"]),
        "Días Cartera": _series_numeric(df, lookup, ["diasmora", "edaddelacartera"]),
        "Saldo a pagar": _series_numeric(df, lookup, ["valortotal", "valorprimaneta"]),
        "Fecha Límite / Vigencia": _series_text(df, lookup, ["fechafindevigencia", "fechadegeneracion"]),
        "Estado": "",
        "Teléfono": "",
        "Observaciones": "",
        "Archivo Origen": filename,
    })


def _map_finesa_multi(df: pd.DataFrame, lookup: Dict[str, str], filename: str, _ref: pd.Timestamp) -> pd.DataFrame:
    month_cols = [c for c in df.columns if _MONTH_YEAR_RE.match(_clean_text(c))]
    if month_cols:
        saldo = sum((parse_numeric(df[c]) for c in month_cols), pd.Series(0.0, index=df.index))
    else:
        saldo = _series_numeric(df, lookup, ["saldo", "valorcuota", "total"])

    cuotas = _series_text(df, lookup, ["cuotas"])
    dia_pago = _series_text(df, lookup, ["diadepagocuota"])
    obs = pd.Series(
        [
            " | ".join(p for p in (f"Cuotas: {c}" if c else "", f"Día pago: {d}" if d else "") if p)
            for c, d in zip(cuotas, dia_pago)
        ],
        index=df.index,
        dtype=str,
    )

    aseg = _series_text(df, lookup, ["aseguradora"])
    fallback_insurer = _infer_insurer_from_filename(filename) or "Financiadora"
    aseg = aseg.where(aseg != "", fallback_insurer)

    return pd.DataFrame({
        "Aseguradora": aseg,
        "Póliza": _series_text(df, lookup, ["nopoliza", "poliza"]).apply(clean_policy_value),
        "Nº ident.fis.1": _series_text(df, lookup, ["noidentificacion", "identificacion"]).apply(clean_id_value),
        "Nombre Tomador": _series_text(df, lookup, ["nombrecliente", "tomador"]),
        "Solución": "",
        "Placa": _series_text(df, lookup, ["placa"]),
        "Días Cartera": _series_numeric(df, lookup, ["diasmora"]),
        "Saldo a pagar": saldo,
        "Fecha Límite / Vigencia": _series_text(df, lookup, ["fecharevocacion"]),
        "Estado": _series_text(df, lookup, ["estcartera"]),
        "Teléfono": "",
        "Observaciones": obs,
        "Archivo Origen": filename,
    })


def _map_sbs(df: pd.DataFrame, lookup: Dict[str, str], filename: str, _ref: pd.Timestamp) -> pd.DataFrame:
    correo = _series_text(df, lookup, ["correofactura", "emailagente"])
    insurer = "SBS Seguros" if correo.str.contains("sbseguros", case=False, na=False).any() else (
        _infer_insurer_from_filename(filename) or "SBS Seguros"
    )
    return pd.DataFrame({
        "Aseguradora": insurer,
        "Póliza": _series_text(df, lookup, ["numeropoliza", "poliza"]).apply(clean_policy_value),
        "Nº ident.fis.1": _series_text(df, lookup, ["identificacion"]).apply(clean_id_value),
        "Nombre Tomador": _series_text(df, lookup, ["nombreasegurado", "tomador"]),
        "Solución": _series_text(df, lookup, ["ramo"]),
        "Placa": "",
        "Días Cartera": _series_numeric(df, lookup, ["diasantiguedad"]),
        "Saldo a pagar": _series_numeric(df, lookup, ["saldoneto"]),
        "Fecha Límite / Vigencia": _series_text(df, lookup, ["fechahasta"]),
        "Estado": _series_text(df, lookup, ["antiguedadcartera"]),
        "Teléfono": "",
        "Observaciones": "",
        "Archivo Origen": filename,
    })


def _map_estado_emision(df: pd.DataFrame, lookup: Dict[str, str], filename: str, _ref: pd.Timestamp) -> pd.DataFrame:
    insurer = _infer_insurer_from_filename(filename) or f"Informe ({Path(filename).stem})"
    tomador = _series_text(df, lookup, ["tomador"])
    aseg = _series_text(df, lookup, ["txtaseg"])
    tomador = tomador.where(tomador != "", aseg)
    tipo_cobro = _series_text(df, lookup, ["tipocobro"])
    obs = pd.Series(
        [
            f"Días desde emisión | Cobro: {tc}" if tc else "Días desde emisión (según informe)"
            for tc in tipo_cobro
        ],
        index=df.index,
        dtype=str,
    )
    return pd.DataFrame({
        "Aseguradora": insurer,
        "Póliza": _series_text(df, lookup, ["poliza"]).apply(clean_policy_value),
        "Nº ident.fis.1": _series_text(df, lookup, ["nittomador", "identificacion"]).apply(clean_id_value),
        "Nombre Tomador": tomador,
        "Solución": _series_text(df, lookup, ["ramo"]),
        "Placa": "",
        "Días Cartera": _series_numeric(df, lookup, ["diasdeemision"]),
        "Saldo a pagar": _series_numeric(df, lookup, ["primatotal"]),
        "Fecha Límite / Vigencia": _series_text(df, lookup, ["fecvighasta"]),
        "Estado": _series_text(df, lookup, ["estado"]),
        "Teléfono": "",
        "Observaciones": obs,
        "Archivo Origen": filename,
    })


def _map_allianz(df: pd.DataFrame, lookup: Dict[str, str], filename: str, ref_date: pd.Timestamp) -> pd.DataFrame:
    insurer = _infer_insurer_from_filename(filename) or "Allianz"
    days_series, obs_series = _compute_allianz_days(df, lookup, ref_date)
    f_limite = _series_text(df, lookup, ["flimitepago"])
    f_fin = _series_text(df, lookup, ["ffinvig"])
    fecha_col = f_limite.where(f_limite != "", f_fin)
    vencida = _series_numeric(df, lookup, ["vencida"])
    estado = pd.Series(["Vencida" if v > 0 else "No Vencida" for v in vencida], index=df.index, dtype=str)

    return pd.DataFrame({
        "Aseguradora": insurer,
        "Póliza": _series_text(df, lookup, ["poliza"]).apply(clean_policy_value),
        "Nº ident.fis.1": "",
        "Nombre Tomador": _series_text(df, lookup, ["clientetomador", "tomador"]),
        "Solución": _series_text(df, lookup, ["nombremacroramo", "ramo"]),
        "Placa": _series_text(df, lookup, ["matricula", "placa"]),
        "Días Cartera": days_series,
        "Saldo a pagar": _series_numeric(df, lookup, ["carteratotal"]),
        "Fecha Límite / Vigencia": fecha_col,
        "Estado": estado,
        "Teléfono": "",
        "Observaciones": obs_series,
        "Archivo Origen": filename,
    })


def _map_generic(df: pd.DataFrame, _lookup: Dict[str, str], filename: str, _ref: pd.Timestamp) -> pd.DataFrame:
    col_aseg = find_column_name(df, "Aseguradora", ["Compañía", "Compania", "Entidad"])
    col_pol = find_column_name(df, "Póliza", ["Poliza", "Numero Poliza", "No Poliza", "Numero de Poliza", "numero_poliza"])
    col_id = find_column_name(df, "Nº ident.fis.1", ["Identificacion", "Cedula", "NIT", "Documento", "NIT_TOMADOR", "No.IDENTIFICACION"])
    col_tom = find_column_name(df, "Nombre Tomador", ["Tomador", "Nombre Asegurado", "Nombre Cliente", "Cliente"])
    col_sol = find_column_name(df, "Solución", ["Ramo", "Producto", "Plan", "Macroramo"])
    col_placa = find_column_name(df, "Placa", ["Matricula"])
    col_dias = find_column_name(df, "Días Cartera", ["Dias Cartera", "Dias Mora", "Dias Antiguedad", "Mora", "Edad de la Cartera"])
    col_saldo = find_column_name(df, "Saldo a pagar", ["Saldo", "Valor Total", "Cartera Total", "Prima Total", "Saldo Neto", "Saldo del Credito"])
    col_fecha = find_column_name(df, "Fecha Límite", ["F. Límite Pago", "Fecha Fin", "Fecha Cancelación", "Fecha Hasta", "FEC_VIG_HASTA"])
    col_estado = find_column_name(df, "Estado", ["Estado Cartera", "EST CARTERA", "Antiguedad Cartera"])
    col_tel = find_column_name(df, "Teléfono", ["Telefono", "Celular", "Movil"])

    inferred = _infer_insurer_from_filename(filename) or Path(filename).stem
    aseg_series = df[col_aseg].apply(_clean_text) if col_aseg in df.columns else pd.Series([inferred] * len(df), index=df.index)
    aseg_series = aseg_series.where(aseg_series != "", inferred)

    dias_series = parse_numeric(df[col_dias]) if col_dias in df.columns else pd.Series([np.nan] * len(df), index=df.index)
    saldo_series = parse_numeric(df[col_saldo]) if col_saldo in df.columns else pd.Series([0.0] * len(df), index=df.index)

    return pd.DataFrame({
        "Aseguradora": aseg_series,
        "Póliza": df[col_pol].apply(clean_policy_value) if col_pol in df.columns else "",
        "Nº ident.fis.1": df[col_id].apply(clean_id_value) if col_id in df.columns else "",
        "Nombre Tomador": df[col_tom].apply(_clean_text) if col_tom in df.columns else "",
        "Solución": df[col_sol].apply(_clean_text) if col_sol in df.columns else "",
        "Placa": df[col_placa].apply(_clean_text) if col_placa in df.columns else "",
        "Días Cartera": dias_series,
        "Saldo a pagar": saldo_series,
        "Fecha Límite / Vigencia": df[col_fecha].apply(_clean_text) if col_fecha in df.columns else "",
        "Estado": df[col_estado].apply(_clean_text) if col_estado in df.columns else "",
        "Teléfono": df[col_tel].apply(_clean_text) if col_tel in df.columns else "",
        "Observaciones": "",
        "Archivo Origen": filename,
    })


_FORMAT_MAPPERS: Dict[str, Callable[[pd.DataFrame, Dict[str, str], str, pd.Timestamp], pd.DataFrame]] = {
    "credito_financiacion": _map_credito_financiacion,
    "hdi": _map_hdi,
    "finesa_multi": _map_finesa_multi,
    "sbs": _map_sbs,
    "estado_emision": _map_estado_emision,
    "allianz": _map_allianz,
    "generic": _map_generic,
}


def homologate_insurer_dataframe(
    df_raw: pd.DataFrame,
    filename: str = "informe.csv",
    reference_date: Optional[pd.Timestamp] = None,
) -> Tuple[pd.DataFrame, str]:
    """
    Homologa un DataFrame de otra aseguradora al esquema unificado de 'Otras aseguradoras'.
    Retorna (df_homologado, formato_detectado).
    """
    df = _promote_header_if_needed(df_raw.copy())
    df.dropna(how="all", inplace=True)
    if df.empty:
        return pd.DataFrame(columns=OTRAS_ASEGURADORAS_COLUMNS), "empty"

    ref_dt = (reference_date or pd.Timestamp.today()).normalize()
    fmt = detect_insurer_format(df)
    lookup = _build_col_lookup(df)
    mapped = _FORMAT_MAPPERS[fmt](df, lookup, filename, ref_dt)

    # Filtrar filas totalmente vacías en campos clave
    has_data = (
        (mapped["Póliza"] != "")
        | (mapped["Nombre Tomador"] != "")
        | (mapped["Nº ident.fis.1"] != "")
        | (mapped["Saldo a pagar"] != 0)
    )
    mapped = mapped[has_data].copy()
    return mapped, fmt


def process_otras_aseguradoras(
    files_with_names: List[Tuple[str, pd.DataFrame]],
    asesores_map: Optional[Dict[str, str]] = None,
    no_contactar_set: Optional[Set[str]] = None,
    reference_date: Optional[pd.Timestamp] = None,
) -> Tuple[pd.DataFrame, List[Dict[str, str]]]:
    """
    Consolida y homologa múltiples archivos de otras aseguradoras en una tabla única
    ordenada por Días Cartera descendente y enriquecida con Asesor principal y Estado_Contacto.
    """
    if not files_with_names:
        return pd.DataFrame(columns=OTRAS_ASEGURADORAS_COLUMNS), []

    asesores_map = asesores_map or {}
    no_contactar_set = no_contactar_set or set()

    frames: List[pd.DataFrame] = []
    file_summaries: List[Dict[str, str]] = []

    for filename, df_raw in files_with_names:
        mapped, fmt = homologate_insurer_dataframe(df_raw, filename=filename, reference_date=reference_date)
        file_summaries.append({
            "archivo": filename,
            "formato": fmt,
            "registros": str(len(mapped)),
        })
        if not mapped.empty:
            frames.append(mapped)

    if not frames:
        return pd.DataFrame(columns=OTRAS_ASEGURADORAS_COLUMNS), file_summaries

    combined = pd.concat(frames, ignore_index=True)

    def _lookup_asesor(pol_val: str) -> str:
        cp = clean_policy_value(pol_val)
        if not cp:
            return "Por Asignar"
        if cp in asesores_map:
            return asesores_map[cp]
        cp_no_zero = cp.lstrip("0")
        if cp_no_zero in asesores_map:
            return asesores_map[cp_no_zero]
        return "Por Asignar"

    combined["Asesor principal"] = combined["Póliza"].apply(_lookup_asesor)
    combined["Estado_Contacto"] = combined["Nº ident.fis.1"].apply(
        lambda cid: "No contactar" if cid and cid in no_contactar_set else ""
    )

    # Ordenar por Días Cartera (mayor mora primero; registros sin dato de días al final) y luego por Saldo
    combined["_dias_sort"] = pd.to_numeric(combined["Días Cartera"], errors="coerce")
    combined["_saldo_sort"] = pd.to_numeric(combined["Saldo a pagar"], errors="coerce").fillna(0.0)
    combined.sort_values(
        by=["_dias_sort", "_saldo_sort", "Aseguradora"],
        ascending=[False, False, True],
        na_position="last",
        inplace=True,
    )
    combined.drop(columns=["_dias_sort", "_saldo_sort"], inplace=True)
    combined.reset_index(drop=True, inplace=True)

    # Convertir Días Cartera entero cuando no tenga decimales (conservando NaN donde no aplique)
    combined["Días Cartera"] = pd.to_numeric(combined["Días Cartera"], errors="coerce").round(0).astype("Int64")

    return combined[OTRAS_ASEGURADORAS_COLUMNS], file_summaries


def read_and_process_otras_aseguradoras(
    uploaded_files,
    asesores_service: Optional[AsesoresService] = None,
    no_contactar_service: Optional[NoContactarService] = None,
    reference_date: Optional[pd.Timestamp] = None,
) -> Tuple[pd.DataFrame, List[Dict[str, str]]]:
    """Lee archivos subidos en Streamlit/memoria y ejecuta la homologación completa."""
    if not uploaded_files:
        return pd.DataFrame(columns=OTRAS_ASEGURADORAS_COLUMNS), []

    asesores_srv = asesores_service or AsesoresService()
    no_contactar_srv = no_contactar_service or NoContactarService()

    asesores_map, _, _ = asesores_srv.fetch_mapping()
    no_contactar_set, _, _ = no_contactar_srv.fetch_no_contactar()

    parsed_files: List[Tuple[str, pd.DataFrame]] = []
    for uf in uploaded_files:
        df_raw = read_uploaded_file(uf)
        parsed_files.append((getattr(uf, "name", "informe.csv"), df_raw))

    return process_otras_aseguradoras(
        parsed_files,
        asesores_map=asesores_map,
        no_contactar_set=no_contactar_set,
        reference_date=reference_date,
    )
