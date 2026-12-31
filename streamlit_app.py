from datetime import date
from io import BytesIO
import re
import sqlite3
import pandas as pd
import streamlit as st

DB_PATH = "dgii_sistema.db"


def get_conn() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn


def init_db() -> None:
    with get_conn() as conn:
        for t in ("registros_606", "registros_607"):
            conn.execute(
                f"""
                CREATE TABLE IF NOT EXISTS {t} (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    fecha TEXT NOT NULL,
                    rnc_cedula TEXT NOT NULL,
                    ncf TEXT NOT NULL,
                    monto REAL NOT NULL,
                    itbis REAL NOT NULL DEFAULT 0.0
                )
                """
            )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS cheques (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                fecha TEXT NOT NULL,
                numero_cheque TEXT NOT NULL,
                beneficiario TEXT NOT NULL,
                monto REAL NOT NULL,
                estado TEXT NOT NULL DEFAULT 'Emitido'
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS reportes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                fecha_creacion TEXT NOT NULL,
                tipo TEXT NOT NULL,
                periodo TEXT NOT NULL,
                resumen TEXT NOT NULL
            )
            """
        )
        conn.commit()


def load_table(table: str) -> pd.DataFrame:
    with get_conn() as conn:
        return pd.read_sql_query(f"SELECT * FROM {table} ORDER BY id DESC", conn)


def validar(tabla: str, d: dict) -> dict:
    out = dict(d)
    if tabla == "cheques":
        out["numero_cheque"] = str(d["numero_cheque"]).strip()
        out["beneficiario"] = str(d["beneficiario"]).strip()
        out["estado"] = str(d.get("estado") or "Emitido").strip().capitalize()
        if not out["numero_cheque"] or not out["beneficiario"]:
            raise ValueError("Completa No. Cheque y Beneficiario.")
        if out["estado"] not in ("Emitido", "Cobrado", "Anulado"):
            raise ValueError("El estado debe ser Emitido, Cobrado o Anulado.")
        if out["monto"] <= 0:
            raise ValueError("El monto debe ser mayor que cero.")
        clave, args = "numero_cheque = ?", [out["numero_cheque"]]
    else:
        out["rnc_cedula"] = re.sub(r"[\s-]", "", str(d["rnc_cedula"]))
        out["ncf"] = str(d["ncf"]).strip().upper()
        if not re.fullmatch(r"\d{9}|\d{11}", out["rnc_cedula"]):
            raise ValueError("RNC inválido: debe tener 9 dígitos (cédula: 11).")
        if not re.fullmatch(r"B\d{10}|E\d{12}", out["ncf"]):
            raise ValueError("NCF inválido: B y 10 dígitos (e-CF: E y 12 dígitos).")
        if out["monto"] <= 0:
            raise ValueError("El monto debe ser mayor que cero.")
        if out["itbis"] > out["monto"]:
            raise ValueError("El ITBIS no puede ser mayor que el monto.")
        if tabla == "registros_606":
            clave, args = "ncf = ? AND rnc_cedula = ?", [out["ncf"], out["rnc_cedula"]]
        else:
            clave, args = "ncf = ?", [out["ncf"]]
    with get_conn() as conn:
        if conn.execute(f"SELECT 1 FROM {tabla} WHERE {clave}", args).fetchone():
            raise ValueError("Ese registro ya existe (duplicado).")
    return out


def insert_606(fecha: date, rnc: str, ncf: str, monto: float, itbis: float) -> None:
    with get_conn() as conn:
        conn.execute(
            "INSERT INTO registros_606 (fecha, rnc_cedula, ncf, monto, itbis) VALUES (?, ?, ?, ?, ?)",
            (fecha.isoformat(), rnc.strip(), ncf.strip(), monto, itbis),
        )
        conn.commit()


def insert_607(fecha: date, rnc: str, ncf: str, monto: float, itbis: float) -> None:
    with get_conn() as conn:
        conn.execute(
            "INSERT INTO registros_607 (fecha, rnc_cedula, ncf, monto, itbis) VALUES (?, ?, ?, ?, ?)",
            (fecha.isoformat(), rnc.strip(), ncf.strip(), monto, itbis),
        )
        conn.commit()


def insert_cheque(fecha: date, numero: str, beneficiario: str, monto: float, estado: str) -> None:
    with get_conn() as conn:
        conn.execute(
            "INSERT INTO cheques (fecha, numero_cheque, beneficiario, monto, estado) VALUES (?, ?, ?, ?, ?)",
            (fecha.isoformat(), numero.strip(), beneficiario.strip(), monto, estado),
        )
        conn.commit()


def generar_reporte(tipo: str, periodo: str) -> None:
    periodo = periodo.strip()
    df_606 = load_table("registros_606")
    df_607 = load_table("registros_607")
    df_chq = load_table("cheques")

    df_606 = df_606[df_606["fecha"].astype(str).str.startswith(periodo)]
    df_607 = df_607[df_607["fecha"].astype(str).str.startswith(periodo)]
    df_chq = df_chq[df_chq["fecha"].astype(str).str.startswith(periodo)]
    df_chq = df_chq[df_chq["estado"] != "Anulado"]

    total_606 = float(df_606["monto"].sum()) if not df_606.empty else 0.0
    total_607 = float(df_607["monto"].sum()) if not df_607.empty else 0.0
    total_chq = float(df_chq["monto"].sum()) if not df_chq.empty else 0.0

    resumen = (
        f"606: {len(df_606)} reg (RD$ {total_606:,.2f}) | "
        f"607: {len(df_607)} reg (RD$ {total_607:,.2f}) | "
        f"Cheques: {len(df_chq)} reg (RD$ {total_chq:,.2f})"
    )
    with get_conn() as conn:
        conn.execute(
            "INSERT INTO reportes (fecha_creacion, tipo, periodo, resumen) VALUES (?, ?, ?, ?)",
            (date.today().isoformat(), tipo, periodo, resumen),
        )
        conn.commit()


def filter_by_date(df: pd.DataFrame, col: str, fecha_desde: date, fecha_hasta: date, activar: bool) -> pd.DataFrame:
    if df.empty or not activar:
        return df
    start = min(fecha_desde, fecha_hasta)
    end = max(fecha_desde, fecha_hasta)
    parsed = pd.to_datetime(df[col], errors="coerce").dt.date
    return df[(parsed >= start) & (parsed <= end)].copy()


def to_excel_bytes(df: pd.DataFrame, sheet_name: str) -> bytes:
    output = BytesIO()
    safe_sheet = sheet_name[:31]
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=safe_sheet)
    return output.getvalue()


COLUMNAS_IMPORT = {
    "registros_606": ["fecha", "rnc_cedula", "ncf", "monto", "itbis"],
    "registros_607": ["fecha", "rnc_cedula", "ncf", "monto", "itbis"],
    "cheques": ["fecha", "numero_cheque", "beneficiario", "monto", "estado"],
}


def _fecha_import(valor) -> str:
    texto = str(valor).strip()
    if len(texto) >= 10 and texto[4] == "-":
        f = pd.to_datetime(texto[:10], errors="coerce")
    else:
        f = pd.to_datetime(texto, errors="coerce", dayfirst=True)
    if pd.isna(f):
        raise ValueError("fecha inválida")
    return f.date().isoformat()


def _numero_import(valor) -> float:
    texto = str(valor).strip().replace(",", "")
    return float(texto) if texto else 0.0


def importar_archivo(tabla: str, prefix: str) -> None:
    columnas = COLUMNAS_IMPORT[tabla]
    with st.expander("Importar desde Excel o CSV"):
        st.caption("El archivo debe tener estas columnas: " + ", ".join(columnas))
        plantilla = (",".join(columnas) + "\n").encode("utf-8-sig")
        st.download_button(
            "Descargar plantilla", plantilla, file_name=f"plantilla_{prefix}.csv",
            mime="text/csv", key=f"pl_{prefix}",
        )
        archivo = st.file_uploader("Archivo", type=["csv", "xlsx"], key=f"up_{prefix}")
        if archivo is not None and st.button("Importar registros", key=f"imp_{prefix}"):
            try:
                if archivo.name.lower().endswith(".csv"):
                    df = pd.read_csv(archivo, dtype=str, sep=None, engine="python",
                                     encoding="utf-8-sig", keep_default_na=False)
                else:
                    df = pd.read_excel(archivo, dtype=str, keep_default_na=False)
            except Exception as e:
                st.error(f"No se pudo leer el archivo: {e}")
                return
            df.columns = [str(c).strip().lower() for c in df.columns]
            faltan = [c for c in columnas if c not in df.columns]
            if faltan:
                st.error("Faltan columnas: " + ", ".join(faltan))
                return
            ok, errores = 0, []
            marcas = ", ".join("?" * len(columnas))
            sql = f"INSERT INTO {tabla} ({', '.join(columnas)}) VALUES ({marcas})"
            for fila, r in enumerate(df.to_dict("records"), start=2):
                try:
                    d = {c: r[c] for c in columnas}
                    d["fecha"] = _fecha_import(d["fecha"])
                    d["monto"] = _numero_import(d["monto"])
                    if "itbis" in d:
                        d["itbis"] = _numero_import(d["itbis"])
                    d = validar(tabla, d)
                    with get_conn() as conn:
                        conn.execute(sql, [d[c] for c in columnas])
                        conn.commit()
                    ok += 1
                except Exception as e:
                    errores.append(f"Fila {fila}: {e}")
            st.session_state[f"res_{prefix}"] = (ok, errores)
            st.rerun()
        if f"res_{prefix}" in st.session_state:
            ok, errores = st.session_state.pop(f"res_{prefix}")
            st.success(f"{ok} registros importados.")
            if errores:
                st.warning(f"{len(errores)} filas no se importaron.")
                st.text("\n".join(errores))


def render_filters_and_exports(df, date_col, prefix, sheet_name, file_base):
    f1, f2, f3 = st.columns([1.2, 1.2, 1.6])
    activar = f1.checkbox("Filtrar por fecha", value=False, key=f"chk_{prefix}")
    default_start = date(date.today().year, date.today().month, 1)
    fecha_desde = f2.date_input("Desde", value=default_start, disabled=not activar, key=f"desde_{prefix}")
    fecha_hasta = f3.date_input("Hasta", value=date.today(), disabled=not activar, key=f"hasta_{prefix}")

    filtered = filter_by_date(df, date_col, fecha_desde, fecha_hasta, activar)

    e1, e2, e3 = st.columns([1, 1, 2])
    csv_bytes = filtered.to_csv(index=False).encode("utf-8-sig")
    e1.download_button(
        label="Exportar CSV",
        data=csv_bytes,
        file_name=f"{file_base}_{date.today().isoformat()}.csv",
        mime="text/csv",
        key=f"csv_{prefix}",
    )

    try:
        xlsx_bytes = to_excel_bytes(filtered, sheet_name)
        e2.download_button(
            label="Exportar Excel (.xlsx)",
            data=xlsx_bytes,
            file_name=f"{file_base}_{date.today().isoformat()}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"xlsx_{prefix}",
        )
    except Exception:
        e2.caption("Instala `openpyxl` para Excel.")

    e3.caption(f"Mostrando {len(filtered)} de {len(df)} registros.")
    return filtered


st.set_page_config(page_title="Sistema DGII y Cheques", layout="wide")
init_db()

st.title("Sistema DGII y Control de Cheques")

df_606 = load_table("registros_606")
df_607 = load_table("registros_607")
df_chq = load_table("cheques")
df_rep = load_table("reportes")

df_chq_vigentes = df_chq[df_chq["estado"] != "Anulado"] if not df_chq.empty else df_chq

c1, c2, c3, c4 = st.columns(4)
c1.metric("Compras (606)", f"RD$ {df_606['monto'].sum() if not df_606.empty else 0:,.2f}", f"{len(df_606)} reg.")
c2.metric("Ventas (607)", f"RD$ {df_607['monto'].sum() if not df_607.empty else 0:,.2f}", f"{len(df_607)} reg.")
c3.metric("Cheques (sin anulados)", f"RD$ {df_chq_vigentes['monto'].sum() if not df_chq_vigentes.empty else 0:,.2f}", f"{len(df_chq_vigentes)} reg.")
c4.metric("Reportes", len(df_rep))

tab_606, tab_607, tab_chq, tab_rep = st.tabs(["Formato 606", "Formato 607", "Cheques", "Reportes"])

with tab_606:
    with st.form("form_606", clear_on_submit=True):
        col1, col2, col3, col4, col5 = st.columns(5)
        fecha = col1.date_input("Fecha", value=date.today())
        rnc = col2.text_input("RNC / Cédula")
        ncf = col3.text_input("NCF")
        monto = col4.number_input("Monto", min_value=0.0, step=100.0)
        itbis = col5.number_input("ITBIS", min_value=0.0, step=10.0)
        if st.form_submit_button("Guardar 606"):
            try:
                d = validar("registros_606", {"rnc_cedula": rnc, "ncf": ncf, "monto": monto, "itbis": itbis})
            except ValueError as e:
                st.error(str(e))
            else:
                insert_606(fecha, d["rnc_cedula"], d["ncf"], monto, itbis)
                st.rerun()
    importar_archivo("registros_606", "606")
    view_606 = render_filters_and_exports(df_606, "fecha", "606", "Formato_606", "dgii_606")
    st.dataframe(view_606, use_container_width=True, hide_index=True)

with tab_607:
    with st.form("form_607", clear_on_submit=True):
        col1, col2, col3, col4, col5 = st.columns(5)
        fecha = col1.date_input("Fecha", value=date.today(), key="f607")
        rnc = col2.text_input("RNC / Cédula", key="r607")
        ncf = col3.text_input("NCF", key="n607")
        monto = col4.number_input("Monto", min_value=0.0, step=100.0, key="m607")
        itbis = col5.number_input("ITBIS", min_value=0.0, step=10.0, key="i607")
        if st.form_submit_button("Guardar 607"):
            try:
                d = validar("registros_607", {"rnc_cedula": rnc, "ncf": ncf, "monto": monto, "itbis": itbis})
            except ValueError as e:
                st.error(str(e))
            else:
                insert_607(fecha, d["rnc_cedula"], d["ncf"], monto, itbis)
                st.rerun()
    importar_archivo("registros_607", "607")
    view_607 = render_filters_and_exports(df_607, "fecha", "607", "Formato_607", "dgii_607")
    st.dataframe(view_607, use_container_width=True, hide_index=True)

with tab_chq:
    with st.form("form_chq", clear_on_submit=True):
        col1, col2, col3, col4, col5 = st.columns(5)
        fecha = col1.date_input("Fecha", value=date.today(), key="fchq")
        numero = col2.text_input("No. Cheque")
        beneficiario = col3.text_input("Beneficiario")
        monto = col4.number_input("Monto", min_value=0.0, step=100.0, key="mchq")
        estado = col5.selectbox("Estado", ["Emitido", "Cobrado", "Anulado"])
        if st.form_submit_button("Guardar Cheque"):
            try:
                d = validar("cheques", {"numero_cheque": numero, "beneficiario": beneficiario, "monto": monto, "estado": estado})
            except ValueError as e:
                st.error(str(e))
            else:
                insert_cheque(fecha, d["numero_cheque"], d["beneficiario"], monto, estado)
                st.rerun()
    importar_archivo("cheques", "chq")
    view_chq = render_filters_and_exports(df_chq, "fecha", "chq", "Cheques", "cheques_popular")
    st.dataframe(view_chq, use_container_width=True, hide_index=True)

with tab_rep:
    with st.form("form_rep"):
        col1, col2 = st.columns(2)
        tipo = col1.selectbox("Tipo de reporte", ["Consolidado Mensual", "Fiscal DGII", "Bancario"])
        periodo = col2.text_input("Período (ej. 2026-12)")
        if st.form_submit_button("Generar y guardar reporte"):
            if periodo:
                generar_reporte(tipo, periodo)
                st.rerun()
            else:
                st.error("Indica el período.")
    view_rep = render_filters_and_exports(df_rep, "fecha_creacion", "rep", "Reportes", "reportes_dgii")
    st.dataframe(view_rep, use_container_width=True, hide_index=True)
