import io
from dataclasses import dataclass
from typing import List

import pandas as pd
import streamlit as st

st.set_page_config(page_title="Comparador de Excel", layout="wide")


@dataclass
class ComparisonResult:
    added: pd.DataFrame
    removed: pd.DataFrame
    changed: pd.DataFrame
    unchanged: pd.DataFrame


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(col).strip() for col in df.columns]
    return df


def compare_dataframes(
    old_df: pd.DataFrame,
    new_df: pd.DataFrame,
    key_columns: List[str],
    compare_columns: List[str],
) -> ComparisonResult:
    old_df = normalize_columns(old_df)
    new_df = normalize_columns(new_df)

    old_idx = old_df.set_index(key_columns, drop=False)
    new_idx = new_df.set_index(key_columns, drop=False)

    added_idx = new_idx.index.difference(old_idx.index)
    removed_idx = old_idx.index.difference(new_idx.index)
    common_idx = old_idx.index.intersection(new_idx.index)

    added = new_idx.loc[added_idx].reset_index(drop=True) if len(added_idx) else pd.DataFrame(columns=new_df.columns)
    removed = old_idx.loc[removed_idx].reset_index(drop=True) if len(removed_idx) else pd.DataFrame(columns=old_df.columns)

    changed_rows = []
    unchanged_rows = []

    for idx in common_idx:
        old_row = old_idx.loc[idx]
        new_row = new_idx.loc[idx]

        if isinstance(old_row, pd.DataFrame):
            old_row = old_row.iloc[0]
        if isinstance(new_row, pd.DataFrame):
            new_row = new_row.iloc[0]

        differences = {}
        for col in compare_columns:
            old_val = old_row.get(col, pd.NA)
            new_val = new_row.get(col, pd.NA)
            if pd.isna(old_val) and pd.isna(new_val):
                continue
            if old_val != new_val:
                differences[col] = {"anterior": old_val, "nuevo": new_val}

        base_info = {key: new_row.get(key, pd.NA) for key in key_columns}
        if differences:
            record = {**base_info, "cambios": differences}
            changed_rows.append(record)
        else:
            unchanged_rows.append(base_info)

    changed = pd.DataFrame(changed_rows)
    unchanged = pd.DataFrame(unchanged_rows)

    return ComparisonResult(added=added, removed=removed, changed=changed, unchanged=unchanged)


def to_excel_bytes(sheets: dict[str, pd.DataFrame]) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for sheet_name, frame in sheets.items():
            frame.to_excel(writer, index=False, sheet_name=sheet_name[:31])
    return buffer.getvalue()


st.title("Comparador flexible de archivos Excel")
st.caption("Detecta columnas automáticamente y compara registros entre archivos con estructuras variables.")

st.subheader("1) Carga tus archivos")
left, right = st.columns(2)
with left:
    old_file = st.file_uploader("Archivo base (anterior)", type=["xlsx", "xls", "csv"], key="old")
with right:
    new_file = st.file_uploader("Archivo nuevo (actual)", type=["xlsx", "xls", "csv"], key="new")


def read_uploaded(uploaded_file) -> pd.DataFrame:
    if uploaded_file.name.lower().endswith(".csv"):
        return pd.read_csv(uploaded_file)
    return pd.read_excel(uploaded_file)


if old_file and new_file:
    try:
        old_df = normalize_columns(read_uploaded(old_file))
        new_df = normalize_columns(read_uploaded(new_file))
    except Exception as exc:
        st.error(f"No se pudieron leer los archivos: {exc}")
        st.stop()

    st.subheader("2) Configura la comparación")

    common_columns = sorted(list(set(old_df.columns).intersection(set(new_df.columns))))

    if not common_columns:
        st.error("Los archivos no tienen columnas en común. No es posible compararlos.")
        st.stop()

    st.write(f"Columnas detectadas en común: **{len(common_columns)}**")

    key_columns = st.multiselect(
        "Selecciona la(s) columna(s) clave para identificar registros (ID/clave compuesta)",
        options=common_columns,
        default=common_columns[:1],
        help="Si no tienes campos fijos, puedes elegir aquí la mejor clave según cada archivo cargado.",
    )

    compare_columns = st.multiselect(
        "Selecciona las columnas a revisar para detectar cambios",
        options=common_columns,
        default=[c for c in common_columns if c not in key_columns][: min(5, max(len(common_columns) - len(key_columns), 0))],
    )

    if key_columns and compare_columns:
        if old_df.duplicated(subset=key_columns).any() or new_df.duplicated(subset=key_columns).any():
            st.warning("Hay claves duplicadas en uno de los archivos. El resultado puede tomar solo la primera coincidencia por clave.")

        result = compare_dataframes(old_df, new_df, key_columns, compare_columns)

        st.subheader("3) Resultados")
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Altas", len(result.added))
        m2.metric("Bajas", len(result.removed))
        m3.metric("Modificados", len(result.changed))
        m4.metric("Sin cambios", len(result.unchanged))

        tabs = st.tabs(["Altas", "Bajas", "Modificados", "Sin cambios"]) 
        with tabs[0]:
            st.dataframe(result.added, use_container_width=True)
        with tabs[1]:
            st.dataframe(result.removed, use_container_width=True)
        with tabs[2]:
            st.dataframe(result.changed, use_container_width=True)
        with tabs[3]:
            st.dataframe(result.unchanged, use_container_width=True)

        output = to_excel_bytes(
            {
                "altas": result.added,
                "bajas": result.removed,
                "modificados": result.changed,
                "sin_cambios": result.unchanged,
            }
        )

        st.download_button(
            "Descargar reporte en Excel",
            data=output,
            file_name="reporte_comparacion.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.info("Selecciona al menos una columna clave y una columna a comparar.")
else:
    st.info("Carga ambos archivos para comenzar.")
