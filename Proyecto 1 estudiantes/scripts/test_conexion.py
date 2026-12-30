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

    conn = pymysql.connect(
        host=env["MYSQL_HOST"],
        port=int(env["MYSQL_PORT"]),
        user=env["MYSQL_USER"],
        password=env["MYSQL_PASSWORD"],
        database=env["MYSQL_DATABASE"],
        charset="utf8mb4",
    )

    try:
        with conn.cursor() as cur:
            cur.execute("SHOW TABLES;")
            tablas = [fila[0] for fila in cur.fetchall()]
            print(f"Conexión exitosa a la base '{env['MYSQL_DATABASE']}'.")
            print("Tablas encontradas:", tablas)

            for tabla in tablas:
                cur.execute(f"SELECT COUNT(*) FROM `{tabla}`;")
                total = cur.fetchone()[0]
                print(f"\n--- {tabla} ({total:,} filas) ---")
                df = pd.read_sql(f"SELECT * FROM `{tabla}` LIMIT 5;", conn)
                print(df.to_string(index=False))
    finally:
        conn.close()


if __name__ == "__main__":
    main()
