from pathlib import Path
import pymysql
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


def cargar_env(ruta_env: Path) -> dict:
    config = {}
    for linea in ruta_env.read_text(encoding="utf-8").splitlines():
        linea = linea.strip()
        if not linea or linea.startswith("#") or "=" not in linea:
            continue
        clave, valor = linea.split("=", 1)
        config[clave.strip()] = valor.strip()
    return config


def ajustar_hoja(ws):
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
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 40)


def main():
    proyecto = Path(__file__).resolve().parent.parent
    env = cargar_env(proyecto / ".env")
    ruta_salida = proyecto / "reportes" / "reporte_estudiantes_bi.xlsx"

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

    # --- 1. Auditoría de calidad ---
    total = len(df)
    duplicados_id = int(df["id_estudiante"].duplicated().sum())
    duplicados_cod = int(df["codigo_estudiante"].duplicated().sum())
    nulos_icfes_g11 = int(df.loc[df["grado"] == 11, "puntaje_icfes_2026"].isna().sum())

    # --- 2. KPIs generales ---
    activos = int((df["estado"] == "Activo").sum())
    retirados = int((df["estado"] == "Retirado").sum())
    tasa_desercion = round(retirados / total * 100, 2)
    prom_notas = round(df["promedio_notas"].mean(), 2)
    prom_asistencia = round(df["porcentaje_asistencia"].mean(), 2)
    en_riesgo = int((df["riesgo_academico"] == "Si").sum())
    pct_riesgo = round(en_riesgo / total * 100, 2)
    prom_icfes = round(df["puntaje_icfes_2026"].dropna().mean(), 1)

    resumen_kpis = pd.DataFrame([
        ("Total estudiantes", total),
        ("Estudiantes Activos", activos),
        ("Estudiantes Retirados", retirados),
        ("Tasa de Deserción (%)", tasa_desercion),
        ("Promedio General de Notas", prom_notas),
        ("Promedio Asistencia (%)", prom_asistencia),
        ("Estudiantes en Riesgo Académico", en_riesgo),
        ("% en Riesgo Académico", pct_riesgo),
        ("Promedio ICFES 2026 (Grado 11)", prom_icfes),
        ("Duplicados por id_estudiante", duplicados_id),
        ("Duplicados por codigo_estudiante", duplicados_cod),
        ("Grado 11 sin puntaje ICFES", nulos_icfes_g11),
    ], columns=["Indicador", "Valor"])

    # --- 3. Tablas resumen ---
    por_grado = (
        df.groupby(["nivel_educativo", "grado"], as_index=False)
        .agg(
            estudiantes=("id_estudiante", "count"),
            retirados=("es_retirado", "sum"),
            tasa_desercion_pct=("es_retirado", lambda s: round(s.mean() * 100, 2)),
            promedio_notas=("promedio_notas", lambda s: round(s.mean(), 2)),
            asistencia_pct=("porcentaje_asistencia", lambda s: round(s.mean(), 2)),
        )
        .sort_values("grado")
    )

    por_jornada_beca = (
        df.groupby(["jornada", "tiene_beca"], as_index=False)
        .agg(
            estudiantes=("id_estudiante", "count"),
            tasa_desercion_pct=("es_retirado", lambda s: round(s.mean() * 100, 2)),
            promedio_notas=("promedio_notas", lambda s: round(s.mean(), 2)),
            asistencia_pct=("porcentaje_asistencia", lambda s: round(s.mean(), 2)),
        )
    )

    por_estrato = (
        df.groupby("estrato", as_index=False)
        .agg(
            estudiantes=("id_estudiante", "count"),
            tasa_desercion_pct=("es_retirado", lambda s: round(s.mean() * 100, 2)),
            promedio_notas=("promedio_notas", lambda s: round(s.mean(), 2)),
            asistencia_pct=("porcentaje_asistencia", lambda s: round(s.mean(), 2)),
        )
        .sort_values("estrato")
    )

    with pd.ExcelWriter(ruta_salida, engine="openpyxl") as writer:
        resumen_kpis.to_excel(writer, sheet_name="Resumen_KPIs", index=False)
        por_grado.to_excel(writer, sheet_name="Por_Nivel_y_Grado", index=False)
        por_jornada_beca.to_excel(writer, sheet_name="Por_Jornada_y_Beca", index=False)
        por_estrato.to_excel(writer, sheet_name="Por_Estrato", index=False)
        df.to_excel(writer, sheet_name="Base_Estudiantes_BI", index=False)

        for nombre_hoja in writer.sheets:
            ajustar_hoja(writer.sheets[nombre_hoja])

    print(f"Reporte generado en: {ruta_salida}")
    print("\n--- RESUMEN KPIs ---")
    print(resumen_kpis.to_string(index=False))


if __name__ == "__main__":
    main()
