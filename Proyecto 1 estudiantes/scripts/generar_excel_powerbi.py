from pathlib import Path
import pymysql
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


def cargar_env(ruta_env: Path) -> dict:
    config = {}
    for linea in ruta_env.read_text(encoding="utf-8").splitlines():
        linea = linea.strip()
        if not linea or linea.startswith("#") or "=" not in linea:
            continue
        clave, valor = linea.split("=", 1)
        config[clave.strip()] = valor.strip()
    return config


def formatear_como_tabla(ws, nombre_tabla: str):
    max_row = ws.max_row
    max_col = ws.max_column
    ref = f"A1:{get_column_letter(max_col)}{max_row}"

    tabla = Table(displayName=nombre_tabla, ref=ref)
    tabla.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium9",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(tabla)
    ws.freeze_panes = "A2"

    header_fill = PatternFill(start_color="312E81", end_color="312E81", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        muestra = [c.value for c in col[:200]]
        max_len = max((len(str(v)) if v is not None else 0) for v in muestra)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 36)


def main():
    proyecto = Path(__file__).resolve().parent.parent
    env = cargar_env(proyecto / ".env")
    ruta_pbi = proyecto / "reportes" / "power_bi"
    ruta_pbi.mkdir(parents=True, exist_ok=True)
    ruta_xlsx = ruta_pbi / "Modelo_Estudiantes_PowerBI.xlsx"

    conn = pymysql.connect(
        host=env["MYSQL_HOST"],
        port=int(env["MYSQL_PORT"]),
        user=env["MYSQL_USER"],
        password=env["MYSQL_PASSWORD"],
        database=env["MYSQL_DATABASE"],
        charset="utf8mb4",
    )
    try:
        df = pd.read_sql("SELECT * FROM vw_estudiantes_bi;", conn)
    finally:
        conn.close()

    df["fecha_matricula"] = pd.to_datetime(df["fecha_matricula"])
    # Normalizar tildes y ñ para presentación en español
    reemplazos = {
        "jornada": {"Manana": "Mañana"},
        "nivel_educativo": {"Basica Secundaria": "Básica Secundaria"},
        "medio_transporte": {
            "Transporte publico": "Transporte público",
            "Vehiculo particular": "Vehículo particular",
        },
        "rango_desempeno": {"Basico": "Básico"},
        "tiene_beca": {"Si": "Sí"},
        "riesgo_academico": {"Si": "Sí"},
    }
    for col, mapa in reemplazos.items():
        if col in df.columns:
            df[col] = df[col].replace(mapa)

    meses_es = {
        1: "01-Ene", 2: "02-Feb", 3: "03-Mar", 4: "04-Abr",
        5: "05-May", 6: "06-Jun", 7: "07-Jul", 8: "08-Ago",
        9: "09-Sep", 10: "10-Oct", 11: "11-Nov", 12: "12-Dic",
    }
    df["mes_matricula"] = df["fecha_matricula"].dt.month.map(meses_es)
    df["estrato_lbl"] = "Estrato " + df["estrato"].astype(str)
    df["riesgo_critico"] = (
        (df["porcentaje_asistencia"] < 80) & (df["promedio_notas"] < 3.0)
    ).map({True: "Sí", False: "No"})

    # 1. Fact_Estudiantes
    fact_df = df.copy()
    fact_df["fecha_matricula"] = fact_df["fecha_matricula"].dt.date

    # 2. Dim_Calendario
    fechas = pd.date_range(df["fecha_matricula"].min(), df["fecha_matricula"].max(), freq="D")
    dim_cal = pd.DataFrame({
        "fecha": fechas.date,
        "anio": fechas.year,
        "mes_num": fechas.month,
        "mes_corto": fechas.month.map(meses_es),
        "trimestre": "T" + fechas.quarter.astype(str),
        "dia_semana": fechas.day_name(),
    })

    # 3. Dim_Grado (para ordenar grados y niveles en Power BI sin errores)
    dim_grado = (
        df[["grado", "nivel_educativo"]]
        .drop_duplicates()
        .sort_values("grado")
        .reset_index(drop=True)
    )
    orden_nivel = {"Primaria": 1, "Básica Secundaria": 2, "Media": 3}
    dim_grado["orden_nivel"] = dim_grado["nivel_educativo"].map(orden_nivel)

    # Guardar Excel con tablas estructuradas (ListObjects) para Power BI
    with pd.ExcelWriter(ruta_xlsx, engine="openpyxl") as writer:
        fact_df.to_excel(writer, sheet_name="Fact_Estudiantes", index=False)
        dim_cal.to_excel(writer, sheet_name="Dim_Calendario", index=False)
        dim_grado.to_excel(writer, sheet_name="Dim_Grado", index=False)

        formatear_como_tabla(writer.sheets["Fact_Estudiantes"], "Fact_Estudiantes")
        formatear_como_tabla(writer.sheets["Dim_Calendario"], "Dim_Calendario")
        formatear_como_tabla(writer.sheets["Dim_Grado"], "Dim_Grado")

    # Actualizar también los CSV por si prefiere CSV
    fact_df.to_csv(ruta_pbi / "fact_estudiantes_bi.csv", index=False, encoding="utf-8-sig")
    dim_cal.to_csv(ruta_pbi / "dim_calendario.csv", index=False, encoding="utf-8-sig")
    dim_grado.to_csv(ruta_pbi / "dim_grado.csv", index=False, encoding="utf-8-sig")

    print(f"Excel modelo estrella para Power BI generado en: {ruta_xlsx}")
    print(f"Filas -> Fact_Estudiantes: {len(fact_df):,} | Dim_Calendario: {len(dim_cal):,} | Dim_Grado: {len(dim_grado)}")


if __name__ == "__main__":
    main()
