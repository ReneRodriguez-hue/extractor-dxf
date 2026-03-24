#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
App Streamlit para extraer información de nodos/luminarias desde un archivo DXF
exportado de AutoCAD y descargar el resultado en Excel.

Requisitos:
    pip install streamlit ezdxf pandas openpyxl

Ejecución web:
    streamlit run extraer_nodos_dxf.py

Qué hace:
- Permite subir un archivo DXF.
- Recorre INSERT (bloques) del espacio modelo.
- Lee atributos (ATTRIB) de cada bloque.
- Identifica registros que parecen nodos/luminarias.
- Genera un Excel con dos hojas: "nodos" y "atributos_raw".
- Permite descargar el Excel desde la interfaz.
"""

from __future__ import annotations

import io
import math
import re
import tempfile
from pathlib import Path
from typing import Dict, List, Tuple, Any

import ezdxf
import pandas as pd
import streamlit as st


PREFERRED_KEYS = [
    "NO", "NODO", "CLM", "POSTE", "MARCA", "POTENCIA",
    "BRAZO", "ALTURA", "LAMPARA", "LÁMPARA", "TIPO",
    "CODIGO", "CÓDIGO", "OBS", "OBSERVACIONES",
]

KEY_ALIASES = {
    "NUMERO": "NO",
    "NUM": "NO",
    "N°": "NO",
    "NODO.": "NODO",
    "POST": "POSTE",
    "POT": "POTENCIA",
    "MAR": "MARCA",
    "ALT": "ALTURA",
    "COD": "CODIGO",
    "CODIGO.": "CODIGO",
}

NODE_HINT_KEYS = {
    "NO", "NODO", "CLM", "POSTE", "POTENCIA", "MARCA",
    "BRAZO", "ALTURA", "LAMPARA", "LÁMPARA", "TIPO",
}


def make_excel_bytes(nodes_df: pd.DataFrame, raw_df: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        nodes_df.to_excel(writer, sheet_name="nodos", index=False)
        raw_df.to_excel(writer, sheet_name="atributos_raw", index=False)
    output.seek(0)
    return output.getvalue()


def norm_key(text: str) -> str:
    if text is None:
        return ""
    s = str(text).strip().upper()
    s = s.replace("Á", "A").replace("É", "E").replace("Í", "I").replace("Ó", "O").replace("Ú", "U")
    s = re.sub(r"\s+", "_", s)
    s = re.sub(r"[^A-Z0-9_°]", "", s)
    s = KEY_ALIASES.get(s, s)
    return s


def clean_value(v: Any) -> str:
    if v is None:
        return ""
    s = str(v)
    s = s.replace("\\P", " | ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def block_name(insert) -> str:
    try:
        name = insert.dxf.name
    except Exception:
        name = ""
    return str(name)


def get_insert_xy(insert) -> Tuple[float, float]:
    try:
        p = insert.dxf.insert
        return float(p.x), float(p.y)
    except Exception:
        return math.nan, math.nan


def get_attributes(insert) -> Dict[str, str]:
    attrs: Dict[str, str] = {}
    try:
        for att in insert.attribs:
            k = norm_key(att.dxf.tag)
            v = clean_value(att.dxf.text)
            if k:
                attrs[k] = v
    except Exception:
        pass
    return attrs


def looks_like_node_record(attrs: Dict[str, str]) -> bool:
    if not attrs:
        return False
    keys = set(attrs.keys())
    if keys & NODE_HINT_KEYS:
        return True

    values = " ".join(attrs.values()).upper()
    patterns = [
        r"\bCLM\b",
        r"\bPOSTE\b",
        r"\bPOTENCIA\b",
        r"\bMARCA\b",
        r"\bBRAZO\b",
        r"\bALTURA\b",
    ]
    return any(re.search(p, values) for p in patterns)


def ordered_columns(rows: List[Dict[str, Any]]) -> List[str]:
    found = []
    all_keys = set()
    for r in rows:
        all_keys.update(r.keys())

    ordered = []
    first = ["HANDLE", "BLOQUE", "X", "Y"]
    for k in first:
        if k in all_keys:
            ordered.append(k)

    for k in PREFERRED_KEYS:
        k2 = norm_key(k)
        if k2 in all_keys and k2 not in ordered:
            ordered.append(k2)

    rest = sorted(k for k in all_keys if k not in ordered)
    ordered.extend(rest)
    return ordered


def extract_from_dxf(dxf_path: str | Path) -> Tuple[pd.DataFrame, pd.DataFrame]:
    dxf_path = Path(dxf_path)
    doc = ezdxf.readfile(dxf_path)
    msp = doc.modelspace()

    raw_rows: List[Dict[str, Any]] = []
    node_rows: List[Dict[str, Any]] = []

    for e in msp.query("INSERT"):
        attrs = get_attributes(e)
        if not attrs:
            continue

        x, y = get_insert_xy(e)
        bname = block_name(e)

        try:
            handle = e.dxf.handle
        except Exception:
            handle = ""

        for k, v in attrs.items():
            raw_rows.append({
                "HANDLE": handle,
                "BLOQUE": bname,
                "X": x,
                "Y": y,
                "ATRIBUTO": k,
                "VALOR": v,
            })

        if looks_like_node_record(attrs):
            row: Dict[str, Any] = {
                "HANDLE": handle,
                "BLOQUE": bname,
                "X": x,
                "Y": y,
            }
            row.update(attrs)
            node_rows.append(row)

    raw_df = pd.DataFrame(raw_rows)
    nodes_df = pd.DataFrame(node_rows)

    if not nodes_df.empty:
        cols = ordered_columns(nodes_df.to_dict(orient="records"))
        nodes_df = nodes_df.reindex(columns=cols)

    if not raw_df.empty:
        raw_df = raw_df[["HANDLE", "BLOQUE", "X", "Y", "ATRIBUTO", "VALOR"]]

    return nodes_df, raw_df


st.set_page_config(page_title="Extractor DXF a Excel", layout="wide")

st.title("Extractor de nodos/luminarias desde DXF")
st.write(
    "Sube un archivo DXF exportado desde AutoCAD. La aplicación leerá los bloques "
    "con atributos, identificará los nodos/luminarias y generará un Excel listo para descargar."
)

uploaded_file = st.file_uploader("Selecciona un archivo DXF", type=["dxf"])

if uploaded_file is not None:
    st.info("Procesando archivo...")

    with tempfile.NamedTemporaryFile(delete=False, suffix=".dxf") as tmp:
        tmp.write(uploaded_file.getbuffer())
        tmp_path = tmp.name

    try:
        nodes_df, raw_df = extract_from_dxf(tmp_path)

        st.success(
            f"Proceso completado. Se encontraron {len(nodes_df)} registros de nodos/luminarias "
            f"y {len(raw_df)} registros crudos de atributos."
        )

        col1, col2 = st.columns(2)
        with col1:
            st.subheader("Vista previa: nodos")
            st.dataframe(nodes_df, use_container_width=True)
        with col2:
            st.subheader("Vista previa: atributos raw")
            st.dataframe(raw_df, use_container_width=True)

        excel_bytes = make_excel_bytes(nodes_df, raw_df)
        output_name = f"{Path(uploaded_file.name).stem}_extraido.xlsx"

        st.download_button(
            label="Descargar Excel",
            data=excel_bytes,
            file_name=output_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    except Exception as e:
        st.error(f"Ocurrió un error al procesar el archivo: {e}")
