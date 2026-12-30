from pathlib import Path
import pandas as pd
import pymysql
import matplotlib.pyplot as plt
import seaborn as sns


def cargar_env(ruta_env: Path) -> dict:
    config = {}
    for linea in ruta_env.read_text(encoding="utf-8").splitlines():
        linea = linea.strip()
        if not linea or linea.startswith("#") or "=" not in linea:
            continue
        k, v = linea.split("=", 1)
        config[k.strip()] = v.strip()
    return config


def main():
    proyecto = Path(__file__).resolve().parent.parent
    env = cargar_env(proyecto / ".env")
    ruta_graf = proyecto / "reportes" / "graficas"
    ruta_graf.mkdir(parents=True, exist_ok=True)

    conn = pymysql.connect(
        host=env["MYSQL_HOST"],
        port=int(env["MYSQL_PORT"]),
        user=env["MYSQL_USER"],
        password=env["MYSQL_PASSWORD"],
        database=env["MYSQL_DATABASE"],
        charset="utf8mb4",
    )
    try:
        df_max = pd.read_sql("SELECT * FROM vw_precios_maximos_bi;", conn)
        df_ter = pd.read_sql("SELECT * FROM vw_termometro_bi;", conn)
    finally:
        conn.close()

    sns.set_theme(style="whitegrid")

    # 1. Medicamentos regulados por año de vigencia
    fig, ax = plt.subplots(figsize=(9, 4.8))
    por_anio = df_max.dropna(subset=["anio_vigencia"]).groupby("anio_vigencia").size()
    por_anio.plot(kind="bar", color="#0F766E", ax=ax)
    ax.set_title("Medicamentos Regulados por Año de Vigencia (CNPMDM)", fontweight="bold")
    ax.set_xlabel("Año de Vigencia")
    ax.set_ylabel("Registros Regulados")
    plt.xticks(rotation=0)
    plt.tight_layout()
    plt.savefig(ruta_graf / "regulados_por_anio.png", dpi=150)
    plt.close()

    # 2. Top 10 Fabricantes en Termómetro de Precios
    fig, ax = plt.subplots(figsize=(9, 5))
    top_fab = df_ter["fabricante"].value_counts().head(10).sort_values()
    top_fab.plot(kind="barh", color="#312E81", ax=ax)
    ax.set_title("Top 10 Fabricantes por Cantidad de Presentaciones (Termómetro)", fontweight="bold")
    ax.set_xlabel("Cantidad de Presentaciones")
    ax.set_ylabel("")
    plt.tight_layout()
    plt.savefig(ruta_graf / "top_fabricantes_termometro.png", dpi=150)
    plt.close()

    # 3. Distribución de Factores de Precio (Alto / Medio / Bajo)
    fig, ax = plt.subplots(figsize=(7.5, 4.8))
    orden = ["Bajo", "Medio", "Alto"]
    conteo = df_ter["factoresprecio"].value_counts().reindex(orden)
    colores = ["#0D9488", "#F59E0B", "#DC2626"]
    conteo.plot(kind="bar", color=colores, ax=ax)
    ax.set_title("Distribución por Factor de Precio (Termómetro)", fontweight="bold")
    ax.set_xlabel("Nivel de Factor de Precio")
    ax.set_ylabel("Cantidad de Presentaciones")
    plt.xticks(rotation=0)
    for i, v in enumerate(conteo):
        ax.text(i, v + 120, f"{v:,}", ha="center", fontweight="bold")
    plt.tight_layout()
    plt.savefig(ruta_graf / "distribucion_factor_precio.png", dpi=150)
    plt.close()

    print("Gráficas generadas en:", ruta_graf)


if __name__ == "__main__":
    main()
