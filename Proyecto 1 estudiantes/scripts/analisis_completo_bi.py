from pathlib import Path
import pymysql
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, Reference


def cargar_env(ruta_env: Path) -> dict:
    config = {}
    for linea in ruta_env.read_text(encoding="utf-8").splitlines():
        linea = linea.strip()
        if not linea or linea.startswith("#") or "=" not in linea:
            continue
        clave, valor = linea.split("=", 1)
        config[clave.strip()] = valor.strip()
    return config


def estilizar_hoja(ws):
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"

    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 42)


def escribir_bloque(ws, df: pd.DataFrame, start_row: int, titulo: str) -> int:
    title_cell = ws.cell(row=start_row, column=1, value=titulo)
    title_cell.font = Font(bold=True, size=12, color="1F4E78")

    header_row = start_row + 1
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    for col_idx, col_name in enumerate(df.columns, start=1):
        c = ws.cell(row=header_row, column=col_idx, value=col_name)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")

    for r_offset, row_vals in enumerate(df.itertuples(index=False), start=1):
        for col_idx, val in enumerate(row_vals, start=1):
            ws.cell(row=header_row + r_offset, column=col_idx, value=val)

    return header_row + len(df) + 2


def main():
    proyecto = Path(__file__).resolve().parent.parent
    env = cargar_env(proyecto / ".env")
    ruta_excel = proyecto / "reportes" / "reporte_ejecutivo_estudiantes.xlsx"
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
        df = pd.read_sql("SELECT * FROM vw_estudiantes_bi;", conn)
    finally:
        conn.close()

    df["fecha_matricula"] = pd.to_datetime(df["fecha_matricula"])
    df["mes_matricula"] = df["fecha_matricula"].dt.to_period("M").astype(str)
    df["riesgo_critico"] = (
        (df["porcentaje_asistencia"] < 80) & (df["promedio_notas"] < 3.0)
    ).map({True: "Si", False: "No"})

    # --- 1. KPIs Principales ---
    total = len(df)
    activos = int((df["estado"] == "Activo").sum())
    retirados = int((df["estado"] == "Retirado").sum())
    tasa_desercion = round(retirados / total * 100, 2)
    tasa_retencion = round(activos / total * 100, 2)
    prom_notas = round(df["promedio_notas"].mean(), 2)
    prom_asistencia = round(df["porcentaje_asistencia"].mean(), 2)
    en_riesgo = int((df["riesgo_academico"] == "Si").sum())
    pct_riesgo = round(en_riesgo / total * 100, 2)
    activos_criticos = int(((df["estado"] == "Activo") & (df["riesgo_critico"] == "Si")).sum())
    prom_icfes = round(df["puntaje_icfes_2026"].dropna().mean(), 1)
    cobertura_beca = round((df["tiene_beca"] == "Si").mean() * 100, 2)

    df_kpis = pd.DataFrame([
        ("Matrícula Total", total),
        ("Estudiantes Activos", activos),
        ("Estudiantes Retirados", retirados),
        ("Tasa de Deserción (%)", tasa_desercion),
        ("Tasa de Retención (%)", tasa_retencion),
        ("Promedio General de Notas", prom_notas),
        ("Asistencia Promedio (%)", prom_asistencia),
        ("En Riesgo Académico (Asist <80% o Nota <3.0)", en_riesgo),
        ("Índice de Riesgo Académico (%)", pct_riesgo),
        ("Activos en Riesgo Crítico (Asist <80% y Nota <3.0)", activos_criticos),
        ("Promedio ICFES 2026 (Grado 11)", prom_icfes),
        ("Cobertura de Becas (%)", cobertura_beca),
    ], columns=["KPI", "Valor"])

    # --- 2. Deserción ---
    des_grado = (
        df.groupby(["nivel_educativo", "grado"], as_index=False)
        .agg(
            total=("id_estudiante", "count"),
            retirados=("es_retirado", "sum"),
            tasa_desercion_pct=("es_retirado", lambda s: round(s.mean() * 100, 2)),
        )
        .sort_values("grado")
    )
    des_jornada = df.groupby("jornada", as_index=False).agg(
        total=("id_estudiante", "count"),
        retirados=("es_retirado", "sum"),
        tasa_desercion_pct=("es_retirado", lambda s: round(s.mean() * 100, 2)),
    )
    des_estrato = (
        df.groupby("estrato", as_index=False)
        .agg(
            total=("id_estudiante", "count"),
            retirados=("es_retirado", "sum"),
            tasa_desercion_pct=("es_retirado", lambda s: round(s.mean() * 100, 2)),
        )
        .sort_values("estrato")
    )
    des_beca = df.groupby("tiene_beca", as_index=False).agg(
        total=("id_estudiante", "count"),
        retirados=("es_retirado", "sum"),
        tasa_desercion_pct=("es_retirado", lambda s: round(s.mean() * 100, 2)),
    )

    # --- 3. Rendimiento e ICFES ---
    df["rango_asistencia"] = pd.cut(
        df["porcentaje_asistencia"],
        bins=[0, 75, 85, 92, 100],
        labels=["<75%", "75-85%", "85-92%", ">92%"],
    )
    rend_asistencia = df.groupby("rango_asistencia", observed=False, as_index=False).agg(
        estudiantes=("id_estudiante", "count"),
        promedio_notas=("promedio_notas", lambda s: round(s.mean(), 2)),
    )
    rend_estrato_beca = df.groupby(["estrato", "tiene_beca"], as_index=False).agg(
        estudiantes=("id_estudiante", "count"),
        promedio_notas=("promedio_notas", lambda s: round(s.mean(), 2)),
        asistencia_pct=("porcentaje_asistencia", lambda s: round(s.mean(), 2)),
    )
    df_g11 = df[df["grado"] == 11].copy()
    icfes_jornada_beca = df_g11.groupby(["jornada", "tiene_beca"], as_index=False).agg(
        estudiantes_g11=("id_estudiante", "count"),
        promedio_icfes=("puntaje_icfes_2026", lambda s: round(s.mean(), 1)),
        promedio_notas=("promedio_notas", lambda s: round(s.mean(), 2)),
    )
    icfes_estrato = (
        df_g11.groupby("estrato", as_index=False)
        .agg(
            estudiantes_g11=("id_estudiante", "count"),
            promedio_icfes=("puntaje_icfes_2026", lambda s: round(s.mean(), 1)),
        )
        .sort_values("estrato")
    )

    # --- 4. Transporte y Matrícula ---
    transporte = df.groupby("medio_transporte", as_index=False).agg(
        estudiantes=("id_estudiante", "count"),
        asistencia_pct=("porcentaje_asistencia", lambda s: round(s.mean(), 2)),
        tasa_desercion_pct=("es_retirado", lambda s: round(s.mean() * 100, 2)),
        promedio_notas=("promedio_notas", lambda s: round(s.mean(), 2)),
    ).sort_values("tasa_desercion_pct", ascending=False)

    matricula_mes = (
        df.groupby("mes_matricula", as_index=False)
        .agg(
            matriculas=("id_estudiante", "count"),
            retirados=("es_retirado", "sum"),
            tasa_desercion_pct=("es_retirado", lambda s: round(s.mean() * 100, 2)),
        )
        .sort_values("mes_matricula")
    )

    # --- 5. Alerta Riesgo Crítico ---
    alerta_critica = (
        df[(df["estado"] == "Activo") & (df["riesgo_critico"] == "Si")]
        [[
            "codigo_estudiante", "nombre_completo", "grado", "grupo",
            "jornada", "estrato", "porcentaje_asistencia", "promedio_notas",
            "tiene_beca", "medio_transporte"
        ]]
        .sort_values(["grado", "promedio_notas"])
    )

    # --- Exportar Excel con gráficos ---
    with pd.ExcelWriter(ruta_excel, engine="openpyxl") as writer:
        df_kpis.to_excel(writer, sheet_name="Dashboard_Resumen", index=False)
        estilizar_hoja(writer.sheets["Dashboard_Resumen"])

        ws_des = writer.book.create_sheet("Desercion")
        r = escribir_bloque(ws_des, des_grado, 1, "Deserción por Nivel y Grado")
        r = escribir_bloque(ws_des, des_jornada, r, "Deserción por Jornada")
        r = escribir_bloque(ws_des, des_estrato, r, "Deserción por Estrato")
        escribir_bloque(ws_des, des_beca, r, "Deserción según Beca")
        for col in ws_des.columns:
            col_letter = get_column_letter(col[0].column)
            ws_des.column_dimensions[col_letter].width = 20

        chart_des = BarChart()
        chart_des.title = "Tasa de Deserción (%) por Grado"
        chart_des.y_axis.title = "% Deserción"
        data_ref = Reference(ws_des, min_col=5, min_row=2, max_row=2 + len(des_grado))
        cats_ref = Reference(ws_des, min_col=2, min_row=3, max_row=2 + len(des_grado))
        chart_des.add_data(data_ref, titles_from_data=True)
        chart_des.set_categories(cats_ref)
        chart_des.legend = None
        ws_des.add_chart(chart_des, "G2")

        ws_ren = writer.book.create_sheet("Rendimiento_ICFES")
        r = escribir_bloque(ws_ren, rend_asistencia, 1, "Notas según Rango de Asistencia")
        r = escribir_bloque(ws_ren, icfes_jornada_beca, r, "ICFES 2026 (Grado 11) por Jornada y Beca")
        r = escribir_bloque(ws_ren, icfes_estrato, r, "ICFES 2026 (Grado 11) por Estrato")
        escribir_bloque(ws_ren, rend_estrato_beca, r, "Notas y Asistencia por Estrato y Beca")
        for col in ws_ren.columns:
            col_letter = get_column_letter(col[0].column)
            ws_ren.column_dimensions[col_letter].width = 20

        chart_icfes = BarChart()
        chart_icfes.title = "Promedio Notas por Rango de Asistencia"
        data_r = Reference(ws_ren, min_col=3, min_row=2, max_row=2 + len(rend_asistencia))
        cats_r = Reference(ws_ren, min_col=1, min_row=3, max_row=2 + len(rend_asistencia))
        chart_icfes.add_data(data_r, titles_from_data=True)
        chart_icfes.set_categories(cats_r)
        chart_icfes.legend = None
        ws_ren.add_chart(chart_icfes, "G2")

        ws_tm = writer.book.create_sheet("Transporte_y_Matricula")
        r = escribir_bloque(ws_tm, transporte, 1, "Impacto del Medio de Transporte")
        escribir_bloque(ws_tm, matricula_mes, r, "Estacionalidad Mensual de Matrículas 2026")
        for col in ws_tm.columns:
            col_letter = get_column_letter(col[0].column)
            ws_tm.column_dimensions[col_letter].width = 22

        chart_mat = LineChart()
        chart_mat.title = "Matrículas por Mes (2026)"
        row_start_mat = r + 1
        data_m = Reference(ws_tm, min_col=2, min_row=row_start_mat, max_row=row_start_mat + len(matricula_mes))
        cats_m = Reference(ws_tm, min_col=1, min_row=row_start_mat + 1, max_row=row_start_mat + len(matricula_mes))
        chart_mat.add_data(data_m, titles_from_data=True)
        chart_mat.set_categories(cats_m)
        ws_tm.add_chart(chart_mat, "G2")

        alerta_critica.to_excel(writer, sheet_name="Alerta_Riesgo_Critico", index=False)
        estilizar_hoja(writer.sheets["Alerta_Riesgo_Critico"])

    # --- Exportar insumos para Power BI ---
    df.to_csv(ruta_pbi / "fact_estudiantes_bi.csv", index=False, encoding="utf-8-sig")

    fechas = pd.date_range(df["fecha_matricula"].min(), df["fecha_matricula"].max(), freq="D")
    dim_cal = pd.DataFrame({
        "fecha": fechas.strftime("%Y-%m-%d"),
        "anio": fechas.year,
        "mes_num": fechas.month,
        "mes_nombre": fechas.strftime("%Y-%m"),
        "trimestre": "T" + fechas.quarter.astype(str),
        "dia_semana": fechas.day_name(),
    })
    dim_cal.to_csv(ruta_pbi / "dim_calendario.csv", index=False, encoding="utf-8-sig")

    # --- Imprimir hallazgos clave ---
    print("=== KPIs PRINCIPALES ===")
    print(df_kpis.to_string(index=False))
    print("\n=== TOP 3 GRADOS CON MAYOR DESERCIÓN ===")
    print(des_grado.sort_values("tasa_desercion_pct", ascending=False).head(3).to_string(index=False))
    print("\n=== DESERCIÓN POR BECA ===")
    print(des_beca.to_string(index=False))
    print("\n=== NOTAS POR ASISTENCIA ===")
    print(rend_asistencia.to_string(index=False))
    print("\n=== TRANSPORTE ===")
    print(transporte.to_string(index=False))
    print(f"\nExcel generado: {ruta_excel}")
    print(f"Archivos Power BI en: {ruta_pbi}")


if __name__ == "__main__":
    main()
