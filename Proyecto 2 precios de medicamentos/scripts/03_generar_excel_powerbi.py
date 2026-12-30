from pathlib import Path
import pandas as pd
import pymysql
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


def cargar_env(ruta_env: Path) -> dict:
    config = {}
    for linea in ruta_env.read_text(encoding="utf-8").splitlines():
        linea = linea.strip()
        if not linea or linea.startswith("#") or "=" not in linea:
            continue
        k, v = linea.split("=", 1)
        config[k.strip()] = v.strip()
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

    header_fill = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        muestra = [c.value for c in col[:200]]
        max_len = max((len(str(v)) if v is not None else 0) for v in muestra)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 38)


def main():
    proyecto = Path(__file__).resolve().parent.parent
    env = cargar_env(proyecto / ".env")
    ruta_pbi = proyecto / "reportes" / "power_bi"
    ruta_pbi.mkdir(parents=True, exist_ok=True)

    conn = pymysql.connect(
        host=env["MYSQL_HOST"],
        port=int(env["MYSQL_PORT"]),
        user=env["MYSQL_USER"],
        password=env["MYSQL_PASSWORD"],
        database=env["MYSQL_DATABASE"],
        charset="utf8mb4",
    )
    try:
        dim_pa = pd.read_sql("SELECT * FROM dim_principio_activo;", conn)
        dim_mr = pd.read_sql("SELECT * FROM dim_mercado_relevante;", conn)
        dim_fab = pd.read_sql("SELECT * FROM dim_fabricante;", conn)
        dim_fac = pd.read_sql("SELECT * FROM dim_factor_precio;", conn)
        fact_pm = pd.read_sql("SELECT * FROM vw_bi_precios_maximos;", conn)
        fact_tp = pd.read_sql("SELECT * FROM vw_bi_termometro_precios;", conn)
    finally:
        conn.close()

    fact_pm["fecha_inicio_vigencia"] = pd.to_datetime(fact_pm["fecha_inicio_vigencia"]).dt.date

    ruta_xlsx = ruta_pbi / "Modelo_Mercado_Farma_PowerBI.xlsx"
    tablas = [
        ("Fact_Precios_Maximos", fact_pm),
        ("Fact_Termometro", fact_tp),
        ("Dim_Principio_Activo", dim_pa),
        ("Dim_Mercado_Relevante", dim_mr),
        ("Dim_Fabricante", dim_fab),
        ("Dim_Factor_Precio", dim_fac),
    ]
    with pd.ExcelWriter(ruta_xlsx, engine="openpyxl") as writer:
        for nombre, df in tablas:
            df.to_excel(writer, sheet_name=nombre, index=False)
            formatear_como_tabla(writer.sheets[nombre], nombre)

    print(f"Modelo Power BI generado en: {ruta_xlsx}")
    for nombre, df in tablas:
        print(f"  - {nombre:24s}: {len(df):,} filas")


if __name__ == "__main__":
    main()
