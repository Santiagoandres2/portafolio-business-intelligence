from pathlib import Path
import re
import unicodedata
import pandas as pd
import pymysql


def cargar_env(ruta_env: Path) -> dict:
    config = {}
    for linea in ruta_env.read_text(encoding="utf-8").splitlines():
        linea = linea.strip()
        if not linea or linea.startswith("#") or "=" not in linea:
            continue
        k, v = linea.split("=", 1)
        config[k.strip()] = v.strip()
    return config


def norm_txt(valor: str) -> str:
    if pd.isna(valor):
        return ""
    s = str(valor).strip().lower()
    s = "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")
    s = re.sub(r"\s+", " ", s)
    return s


def parse_decimal_cnpmdm(serie: pd.Series) -> pd.Series:
    """Convierte precios de Precios maximos.csv (punto decimal, 2 casos con coma decimal, 'No Regulado' -> NaN)."""
    s = serie.astype(str).str.strip()
    s = s.replace({"": None, "No Regulado": None, "No regulado": None, "nan": None})
    s = s.str.replace(",", ".", regex=False)
    return pd.to_numeric(s, errors="coerce")


def parse_decimal_colombiano(serie: pd.Series) -> pd.Series:
    """Convierte precios de Termometro de precios.csv ('11.199,8' -> 11199.8)."""
    s = serie.astype(str).str.strip()
    s = s.str.replace(".", "", regex=False).str.replace(",", ".", regex=False)
    return pd.to_numeric(s, errors="coerce")


def ejecutar_sql_file(conn, sql_path: Path):
    sql_text = sql_path.read_text(encoding="utf-8")
    # Ejecutar sentencia por sentencia ignorando comentarios vacíos
    statements = [s.strip() for s in sql_text.split(";") if s.strip()]
    with conn.cursor() as cur:
        for stmt in statements:
            cur.execute(stmt + ";")
    conn.commit()


def main():
    proyecto = Path(__file__).resolve().parent.parent
    env = cargar_env(proyecto / ".env")
    db_name = env["MYSQL_DATABASE"]

    # 1. Lectura y limpieza de Precios maximos.csv (sin tocar el original)
    df_pm = pd.read_csv(proyecto / "Precios maximos.csv", sep=";", dtype=str, keep_default_na=False)
    df_pm = df_pm.loc[:, ~df_pm.columns.str.startswith("Column") & ~df_pm.columns.str.startswith("_")]

    df_pm = df_pm.rename(columns={
        "No.": "no_registro",
        "ID MR": "id_mr",
        "Mercado Relevante": "mercado_relevante",
        "CUM/IUM": "cum_ium",
        "Medicamento": "medicamento",
        "Cantidad por unidad de medida": "cantidad_unidad",
        "Unidad de medida": "unidad_medida",
        "Precio máximo de venta transacción primaria. secundaria y final Institucional": "precio_institucional",
        "Margen para IPS": "margen_ips",
        "Precio máximo de venta transacción primaria y secundaria comercial": "precio_comercial_prim_sec_raw",
        "Precio máximo de venta transacción final comercial": "precio_comercial_final_raw",
        "Circular CNPMDM": "circular_cnpmdm",
        "Fecha de inicio vigencia precio máximo de venta": "fecha_inicio_vigencia",
        "Ajuste": "ajuste",
    })

    df_pm["no_registro"] = pd.to_numeric(df_pm["no_registro"], errors="coerce").astype(int)
    df_pm["id_mr"] = df_pm["id_mr"].str.strip()
    df_pm["mercado_relevante"] = df_pm["mercado_relevante"].str.strip()
    df_pm["cum_ium"] = df_pm["cum_ium"].str.strip()
    df_pm["medicamento"] = df_pm["medicamento"].str.strip()
    df_pm["unidad_medida"] = df_pm["unidad_medida"].str.strip()
    df_pm["circular_cnpmdm"] = df_pm["circular_cnpmdm"].str.strip()
    df_pm["ajuste"] = df_pm["ajuste"].str.strip()

    df_pm["cantidad_unidad"] = parse_decimal_cnpmdm(df_pm["cantidad_unidad"])
    df_pm["precio_institucional"] = parse_decimal_cnpmdm(df_pm["precio_institucional"])
    df_pm["margen_ips"] = parse_decimal_cnpmdm(df_pm["margen_ips"])
    df_pm["precio_comercial_prim_sec"] = parse_decimal_cnpmdm(df_pm["precio_comercial_prim_sec_raw"])
    df_pm["es_regulado_comercial"] = df_pm["precio_comercial_prim_sec"].notna().map({True: "Sí", False: "No"})
    df_pm["precio_comercial_final"] = parse_decimal_cnpmdm(df_pm["precio_comercial_final_raw"])
    df_pm["fecha_inicio_vigencia"] = pd.to_datetime(
        df_pm["fecha_inicio_vigencia"], dayfirst=True, errors="coerce"
    ).dt.date

    # Separar Mercado Relevante en Principio Activo, Forma Farmacéutica y Vía
    partes = df_pm["mercado_relevante"].str.split(" - ")
    df_pm["pa_raw"] = partes.str[0].str.strip()
    df_pm["forma_farmaceutica"] = partes.str[1].fillna("").str.strip()
    df_pm["via_administracion"] = partes.str[2].fillna("").str.strip()
    df_pm["pa_norm"] = df_pm["pa_raw"].map(norm_txt)

    # 2. Lectura y limpieza de Termometro de precios.csv (deduplicando 126 filas idénticas)
    df_tp = pd.read_csv(proyecto / "Termometro de precios.csv", sep=",", dtype=str, keep_default_na=False)
    for c in df_tp.columns:
        df_tp[c] = df_tp[c].str.strip()
    antes_tp = len(df_tp)
    df_tp = df_tp.drop_duplicates().reset_index(drop=True)
    dups_eliminados = antes_tp - len(df_tp)

    df_tp["precio_unitario"] = parse_decimal_colombiano(df_tp["precio_por_tableta"])
    df_tp["numerofactor"] = pd.to_numeric(df_tp["numerofactor"], errors="coerce").astype(int)
    df_tp["pa_norm"] = df_tp["principio_activo"].map(norm_txt)

    print(f"Precios máximos listos: {len(df_pm):,} filas")
    print(f"Termómetro listo:       {len(df_tp):,} filas ({dups_eliminados} duplicados exactos eliminados)")

    # 3. Construir tabla puente dim_principio_activo
    pa_canon = {}
    pa_reg = set(df_pm["pa_norm"].unique())
    pa_ter = set(df_tp["pa_norm"].unique())
    # Preferir el texto del Termómetro (mejor capitalización) y completar con Precios Máximos
    for r in df_pm[["pa_norm", "pa_raw"]].drop_duplicates("pa_norm").itertuples(index=False):
        pa_canon[r.pa_norm] = r.pa_raw
    for r in df_tp[["pa_norm", "principio_activo"]].drop_duplicates("pa_norm").itertuples(index=False):
        pa_canon[r.pa_norm] = r.principio_activo

    pa_rows = [
        (pa_canon[k], k, 1 if k in pa_reg else 0, 1 if k in pa_ter else 0)
        for k in sorted(pa_canon.keys())
        if k
    ]

    # 4. Conectar a MySQL y ejecutar DDL + cargas
    conn = pymysql.connect(
        host=env["MYSQL_HOST"],
        port=int(env["MYSQL_PORT"]),
        user=env["MYSQL_USER"],
        password=env["MYSQL_PASSWORD"],
        charset="utf8mb4",
    )
    try:
        ejecutar_sql_file(conn, proyecto / "scripts" / "01_schema_y_vistas.sql")

        with conn.cursor() as cur:
            cur.execute(f"USE `{db_name}`;")

            # Cargar dim_principio_activo
            cur.executemany(
                """INSERT INTO dim_principio_activo
                   (principio_activo_canonico, principio_activo_norm, esta_regulado_cnpmdm, esta_en_termometro)
                   VALUES (%s, %s, %s, %s)""",
                pa_rows,
            )
            cur.execute("SELECT id_principio_activo, principio_activo_norm FROM dim_principio_activo;")
            map_pa = {norm: pid for pid, norm in cur.fetchall()}

            # Cargar dim_mercado_relevante
            mr_df = df_pm[["id_mr", "mercado_relevante", "forma_farmaceutica", "via_administracion", "pa_norm"]].drop_duplicates(
                subset=["id_mr", "mercado_relevante"]
            )
            mr_rows = [
                (r.id_mr, r.mercado_relevante, r.forma_farmaceutica, r.via_administracion, map_pa[r.pa_norm])
                for r in mr_df.itertuples(index=False)
            ]
            cur.executemany(
                """INSERT INTO dim_mercado_relevante
                   (id_mr, mercado_relevante, forma_farmaceutica, via_administracion, id_principio_activo)
                   VALUES (%s, %s, %s, %s, %s)""",
                mr_rows,
            )
            cur.execute("SELECT id_mercado, id_mr, mercado_relevante FROM dim_mercado_relevante;")
            map_mr = {(id_mr, mr_txt): mid for mid, id_mr, mr_txt in cur.fetchall()}

            # Cargar dim_fabricante (deduplicando variantes de tildes/mayúsculas)
            df_tp["fab_norm"] = df_tp["fabricante"].map(norm_txt)
            fab_canon = {}
            for r in df_tp[["fab_norm", "fabricante"]].drop_duplicates("fab_norm").itertuples(index=False):
                if r.fab_norm:
                    fab_canon[r.fab_norm] = r.fabricante
            fab_rows = [(fab_canon[k],) for k in sorted(fab_canon.keys())]
            cur.executemany("INSERT INTO dim_fabricante (fabricante) VALUES (%s)", fab_rows)
            cur.execute("SELECT id_fabricante, fabricante FROM dim_fabricante;")
            map_fab = {norm_txt(fab): fid for fid, fab in cur.fetchall()}

            # Cargar dim_factor_precio
            cur.executemany(
                "INSERT INTO dim_factor_precio (numerofactor, factor_precio, orden_factor) VALUES (%s, %s, %s)",
                [(1, "Bajo", 1), (2, "Medio", 2), (3, "Alto", 3)],
            )

            # Cargar fact_precios_maximos
            sql_pm = """
                INSERT INTO fact_precios_maximos (
                    no_registro, cum_ium, id_mercado, id_principio_activo, medicamento,
                    cantidad_unidad, unidad_medida, precio_institucional, margen_ips,
                    precio_comercial_prim_sec, es_regulado_comercial, precio_comercial_final,
                    circular_cnpmdm, fecha_inicio_vigencia, ajuste
                ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
            """
            pm_rows = [
                (
                    int(r.no_registro),
                    r.cum_ium,
                    map_mr[(r.id_mr, r.mercado_relevante)],
                    map_pa[r.pa_norm],
                    r.medicamento,
                    float(r.cantidad_unidad) if pd.notna(r.cantidad_unidad) else None,
                    r.unidad_medida,
                    float(r.precio_institucional) if pd.notna(r.precio_institucional) else None,
                    float(r.margen_ips) if pd.notna(r.margen_ips) else None,
                    float(r.precio_comercial_prim_sec) if pd.notna(r.precio_comercial_prim_sec) else None,
                    r.es_regulado_comercial,
                    float(r.precio_comercial_final) if pd.notna(r.precio_comercial_final) else None,
                    r.circular_cnpmdm,
                    r.fecha_inicio_vigencia,
                    r.ajuste,
                )
                for r in df_pm.itertuples(index=False)
            ]
            for i in range(0, len(pm_rows), 2000):
                cur.executemany(sql_pm, pm_rows[i:i + 2000])

            # Cargar fact_termometro_precios
            sql_tp = """
                INSERT INTO fact_termometro_precios (
                    id_principio_activo, id_fabricante, numerofactor,
                    unidad_dispensacion, concentracion, unidad_base,
                    nombre_comercial, precio_unitario
                ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)
            """
            tp_rows = [
                (
                    map_pa[r.pa_norm],
                    map_fab[r.fab_norm],
                    int(r.numerofactor),
                    r.unidad_de_dispensacion,
                    r.concentracion,
                    r.unidad_base,
                    r.nombre_comercial,
                    float(r.precio_unitario),
                )
                for r in df_tp.itertuples(index=False)
            ]
            for i in range(0, len(tp_rows), 2000):
                cur.executemany(sql_tp, tp_rows[i:i + 2000])

        conn.commit()

        # Verificación final desde MySQL
        with conn.cursor() as cur:
            for tbl in [
                "dim_principio_activo",
                "dim_mercado_relevante",
                "dim_fabricante",
                "dim_factor_precio",
                "fact_precios_maximos",
                "fact_termometro_precios",
                "vw_bi_cruce_regulacion_vs_mercado",
            ]:
                cur.execute(f"SELECT COUNT(*) FROM `{tbl}`;")
                print(f"  {tbl:38s} -> {cur.fetchone()[0]:,} filas")
    finally:
        conn.close()

    print(f"\nBase de datos '{db_name}' poblada y verificada con éxito.")


if __name__ == "__main__":
    main()
