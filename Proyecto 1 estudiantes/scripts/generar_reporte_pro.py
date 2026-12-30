from pathlib import Path
import pymysql
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage


sns.set_theme(style="whitegrid", font_scale=1.05)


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


def graficar_desercion_grado(des_grado: pd.DataFrame, ruta_img: Path):
    fig, ax = plt.subplots(figsize=(9, 4.8))
    max_val = des_grado["tasa_desercion_pct"].max()
    colores = [
        "#C0392B" if v >= max_val - 1.0 else "#1F4E78"
        for v in des_grado["tasa_desercion_pct"]
    ]
    bars = ax.bar(des_grado["grado"].astype(str), des_grado["tasa_desercion_pct"], color=colores, width=0.62)
    ax.set_title("Tasa de Deserción (%) por Grado", fontsize=14, fontweight="bold", color="#1F4E78", pad=14)
    ax.set_xlabel("Grado", fontsize=11)
    ax.set_ylabel("Deserción (%)", fontsize=11)
    ax.set_ylim(0, max_val + 6)
    sns.despine(ax=ax)

    for bar in bars:
        h = bar.get_height()
        ax.text(bar.get_x() + bar.get_width() / 2, h + 0.6, f"{h:.1f}%", ha="center", va="bottom", fontsize=9.5, fontweight="bold", color="#222222")

    plt.tight_layout()
    fig.savefig(ruta_img, dpi=200)
    plt.close(fig)


def graficar_icfes_jornada_beca(icfes_jb: pd.DataFrame, ruta_img: Path):
    fig, ax = plt.subplots(figsize=(8.2, 4.6))
    sns.barplot(
        data=icfes_jb,
        x="jornada",
        y="promedio_icfes",
        hue="tiene_beca",
        palette={"Si": "#2E86C1", "No": "#85929E"},
        ax=ax,
    )
    ax.set_title("Promedio ICFES 2026 (Grado 11) por Jornada y Beca", fontsize=13.5, fontweight="bold", color="#1F4E78", pad=14)
    ax.set_xlabel("Jornada", fontsize=11)
    ax.set_ylabel("Puntaje ICFES Promedio", fontsize=11)
    ax.set_ylim(0, icfes_jb["promedio_icfes"].max() + 55)
    ax.legend(title="¿Tiene beca?", frameon=True)
    sns.despine(ax=ax)

    for container in ax.containers:
        ax.bar_label(container, fmt="%.1f", padding=4, fontsize=9.5, fontweight="bold")

    plt.tight_layout()
    fig.savefig(ruta_img, dpi=200)
    plt.close(fig)


def graficar_matriculas_mes(matricula_mes: pd.DataFrame, ruta_img: Path):
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(
        matricula_mes["mes_matricula"],
        matricula_mes["matriculas"],
        marker="o",
        linewidth=2.6,
        markersize=7,
        color="#1F4E78",
    )
    ax.fill_between(range(len(matricula_mes)), matricula_mes["matriculas"], color="#1F4E78", alpha=0.10)
    ax.set_title("Evolución Mensual de Matrículas (2026)", fontsize=13.5, fontweight="bold", color="#1F4E78", pad=14)
    ax.set_xlabel("Mes", fontsize=11)
    ax.set_ylabel("Cantidad de Matrículas", fontsize=11)
    ax.set_ylim(0, matricula_mes["matriculas"].max() * 1.18)
    sns.despine(ax=ax)

    for i, val in enumerate(matricula_mes["matriculas"]):
        ax.text(i, val + matricula_mes["matriculas"].max() * 0.03, f"{val:,}", ha="center", va="bottom", fontsize=9.5, fontweight="bold", color="#1F4E78")

    plt.tight_layout()
    fig.savefig(ruta_img, dpi=200)
    plt.close(fig)


def main():
    proyecto = Path(__file__).resolve().parent.parent
    env = cargar_env(proyecto / ".env")
    ruta_graficas = proyecto / "reportes" / "graficas"
    ruta_graficas.mkdir(parents=True, exist_ok=True)
    ruta_excel = proyecto / "reportes" / "reporte_ejecutivo_estudiantes_pro.xlsx"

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

    total = len(df)
    activos = int((df["estado"] == "Activo").sum())
    retirados = int((df["estado"] == "Retirado").sum())
    df_kpis = pd.DataFrame([
        ("Matrícula Total", total),
        ("Estudiantes Activos", activos),
        ("Estudiantes Retirados", retirados),
        ("Tasa de Deserción (%)", round(retirados / total * 100, 2)),
        ("Tasa de Retención (%)", round(activos / total * 100, 2)),
        ("Promedio General de Notas", round(df["promedio_notas"].mean(), 2)),
        ("Asistencia Promedio (%)", round(df["porcentaje_asistencia"].mean(), 2)),
        ("En Riesgo Académico", int((df["riesgo_academico"] == "Si").sum())),
        ("Índice de Riesgo Académico (%)", round((df["riesgo_academico"] == "Si").mean() * 100, 2)),
        ("Activos en Riesgo Crítico", int(((df["estado"] == "Activo") & (df["riesgo_critico"] == "Si")).sum())),
        ("Promedio ICFES 2026 (Grado 11)", round(df["puntaje_icfes_2026"].dropna().mean(), 1)),
        ("Cobertura de Becas (%)", round((df["tiene_beca"] == "Si").mean() * 100, 2)),
    ], columns=["KPI", "Valor"])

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

    df["rango_asistencia"] = pd.cut(
        df["porcentaje_asistencia"],
        bins=[0, 75, 85, 92, 100],
        labels=["<75%", "75-85%", "85-92%", ">92%"],
    )
    rend_asistencia = df.groupby("rango_asistencia", observed=False, as_index=False).agg(
        estudiantes=("id_estudiante", "count"),
        promedio_notas=("promedio_notas", lambda s: round(s.mean(), 2)),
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

    alerta_critica = (
        df[(df["estado"] == "Activo") & (df["riesgo_critico"] == "Si")]
        [[
            "codigo_estudiante", "nombre_completo", "grado", "grupo",
            "jornada", "estrato", "porcentaje_asistencia", "promedio_notas",
            "tiene_beca", "medio_transporte"
        ]]
        .sort_values(["grado", "promedio_notas"])
    )

    img_des = ruta_graficas / "desercion_por_grado.png"
    img_icfes = ruta_graficas / "icfes_jornada_beca.png"
    img_mat = ruta_graficas / "matriculas_por_mes.png"
    graficar_desercion_grado(des_grado, img_des)
    graficar_icfes_jornada_beca(icfes_jornada_beca, img_icfes)
    graficar_matriculas_mes(matricula_mes, img_mat)

    with pd.ExcelWriter(ruta_excel, engine="openpyxl") as writer:
        df_kpis.to_excel(writer, sheet_name="Dashboard_Resumen", index=False)
        estilizar_hoja(writer.sheets["Dashboard_Resumen"])

        ws_des = writer.book.create_sheet("Desercion")
        r = escribir_bloque(ws_des, des_grado, 1, "Deserción por Nivel y Grado")
        r = escribir_bloque(ws_des, des_jornada, r, "Deserción por Jornada")
        r = escribir_bloque(ws_des, des_estrato, r, "Deserción por Estrato")
        escribir_bloque(ws_des, des_beca, r, "Deserción según Beca")
        for col in ws_des.columns:
            ws_des.column_dimensions[get_column_letter(col[0].column)].width = 20
        xl_img_des = XLImage(str(img_des))
        xl_img_des.width, xl_img_des.height = 680, 365
        ws_des.add_image(xl_img_des, "G2")

        ws_ren = writer.book.create_sheet("Rendimiento_ICFES")
        r = escribir_bloque(ws_ren, rend_asistencia, 1, "Notas según Rango de Asistencia")
        r = escribir_bloque(ws_ren, icfes_jornada_beca, r, "ICFES 2026 (Grado 11) por Jornada y Beca")
        escribir_bloque(ws_ren, icfes_estrato, r, "ICFES 2026 (Grado 11) por Estrato")
        for col in ws_ren.columns:
            ws_ren.column_dimensions[get_column_letter(col[0].column)].width = 20
        xl_img_icfes = XLImage(str(img_icfes))
        xl_img_icfes.width, xl_img_icfes.height = 650, 365
        ws_ren.add_image(xl_img_icfes, "G2")

        ws_tm = writer.book.create_sheet("Transporte_y_Matricula")
        r = escribir_bloque(ws_tm, transporte, 1, "Impacto del Medio de Transporte")
        escribir_bloque(ws_tm, matricula_mes, r, "Estacionalidad Mensual de Matrículas 2026")
        for col in ws_tm.columns:
            ws_tm.column_dimensions[get_column_letter(col[0].column)].width = 22
        xl_img_mat = XLImage(str(img_mat))
        xl_img_mat.width, xl_img_mat.height = 680, 355
        ws_tm.add_image(xl_img_mat, "G2")

        alerta_critica.to_excel(writer, sheet_name="Alerta_Riesgo_Critico", index=False)
        estilizar_hoja(writer.sheets["Alerta_Riesgo_Critico"])

    print(f"Reporte profesional generado en: {ruta_excel}")
    print(f"Gráficas guardadas en: {ruta_graficas}")


if __name__ == "__main__":
    main()
