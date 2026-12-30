from pathlib import Path
import pymysql
import pandas as pd


def cargar_env(ruta_env: Path) -> dict:
    config = {}
    for linea in ruta_env.read_text(encoding="utf-8").splitlines():
        linea = linea.strip()
        if not linea or linea.startswith("#") or "=" not in linea:
            continue
        clave, valor = linea.split("=", 1)
        config[clave.strip()] = valor.strip()
    return config


def main():
    proyecto = Path(__file__).resolve().parent.parent
    env = cargar_env(proyecto / ".env")
    sql_vista = (proyecto / "scripts" / "vw_estudiantes_bi.sql").read_text(encoding="utf-8")

    conn = pymysql.connect(
        host=env["MYSQL_HOST"],
        port=int(env["MYSQL_PORT"]),
        user=env["MYSQL_USER"],
        password=env["MYSQL_PASSWORD"],
        database=env["MYSQL_DATABASE"],
        charset="utf8mb4",
        autocommit=True,
    )

    try:
        with conn.cursor() as cur:
            cur.execute(sql_vista)
            cur.execute("SELECT COUNT(*) FROM vw_estudiantes_bi;")
            total = cur.fetchone()[0]
            print(f"Vista 'vw_estudiantes_bi' creada exitosamente ({total:,} filas).")
            cur.execute("SELECT * FROM vw_estudiantes_bi LIMIT 5;")
            cols = [d[0] for d in cur.description]
            filas = cur.fetchall()
            df = pd.DataFrame(filas, columns=cols)
            print(df.to_string(index=False))
    finally:
        conn.close()


if __name__ == "__main__":
    main()
