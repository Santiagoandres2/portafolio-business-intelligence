import random
from datetime import date, timedelta
from pathlib import Path
import pymysql


def cargar_env(ruta_env: Path) -> dict:
    config = {}
    for linea in ruta_env.read_text(encoding="utf-8").splitlines():
        linea = linea.strip()
        if not linea or linea.startswith("#") or "=" not in linea:
            continue
        clave, valor = linea.split("=", 1)
        config[clave.strip()] = valor.strip()
    return config


NOMBRES = [
    "Santiago", "Daniel", "Andres", "Juan David", "Samuel", "Mateo", "Valentina",
    "Isabella", "Maria Jose", "Sofia", "Camila", "Luciana", "Mariana", "Sebastian",
    "Alejandro", "Nicolas", "Gabriel", "Tomas", "Emiliano", "Valeria", "Salome",
    "Antonella", "Julian", "Felipe", "Laura", "Paula", "David", "miguel Angel",
]

APELLIDOS = [
    "Rodriguez Reyes", "Martinez Navarro", "Garcia Cruz", "Lopez Aguilar",
    "Perez Medina", "Ramirez Herrera", "Torres Castillo", "Diaz Suarez",
    "Castro Diaz", "Morales Vargas", "Gomez Rojas", "Sanchez Ortiz",
    "Hernandez Silva", "Jimenez Mendoza", "Ruiz Alvarez", "Moreno Gutierrez",
    "Munoz Romero", "Alvarez Torres", "Vargas Castro", "Rojas Delgado",
]

INSTITUCION = "San Mateo Apostol - Datos ficticios"
GRUPOS = ["A", "B", "C", "D"]
JORNADAS = ["Manana", "Tarde"]
ESTADOS = ["Activo", "Activo", "Activo", "Activo", "Retirado"]  # ~20% retirados
TRANSPORTE = ["Ruta escolar", "Transporte publico", "Vehiculo particular", "Caminando"]


def main(cantidad: int = 5000):
    random.seed(2026)
    proyecto = Path(__file__).resolve().parent.parent
    env = cargar_env(proyecto / ".env")

    conn = pymysql.connect(
        host=env["MYSQL_HOST"],
        port=int(env["MYSQL_PORT"]),
        user=env["MYSQL_USER"],
        password=env["MYSQL_PASSWORD"],
        database=env["MYSQL_DATABASE"],
        charset="utf8mb4",
        autocommit=False,
    )

    try:
        with conn.cursor() as cur:
            cur.execute("SELECT COALESCE(MAX(id_estudiante), 0) FROM estudiantes;")
            max_id = cur.fetchone()[0]

            fecha_inicio = date(2026, 1, 10)
            filas_est = []
            for i in range(1, cantidad + 1):
                num_codigo = max_id + i
                codigo = f"SMA-{num_codigo:05d}"
                nombre = random.choice(NOMBRES).title()
                apellido = random.choice(APELLIDOS)
                grado = random.randint(1, 11)
                grupo = random.choice(GRUPOS)
                jornada = random.choice(JORNADAS)
                anio = 2026
                estado = random.choice(ESTADOS)
                fecha_mat = fecha_inicio + timedelta(days=random.randint(0, 180))
                icfes = random.randint(180, 440) if grado == 11 else None

                filas_est.append((
                    codigo, nombre, apellido, INSTITUCION, grado, grupo,
                    jornada, anio, estado, fecha_mat, icfes
                ))

            sql_est = """
                INSERT INTO estudiantes (
                    codigo_estudiante, nombres, apellidos, institucion, grado,
                    grupo, jornada, anio_academico, estado, fecha_matricula, puntaje_icfes_2026
                ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
            """
            cur.executemany(sql_est, filas_est)

            cur.execute(
                "SELECT id_estudiante FROM estudiantes WHERE id_estudiante > %s ORDER BY id_estudiante;",
                (max_id,)
            )
            nuevos_ids = [r[0] for r in cur.fetchall()]

            filas_perf = []
            for id_est in nuevos_ids:
                estrato = random.choices([1, 2, 3, 4, 5, 6], weights=[20, 28, 25, 14, 8, 5])[0]
                asistencia = round(random.uniform(62.0, 99.5), 2)
                notas = round(random.uniform(2.1, 4.95), 2)
                beca = "Si" if (estrato <= 3 and notas >= 4.0) or random.random() < 0.12 else "No"
                transporte = random.choice(TRANSPORTE)
                filas_perf.append((id_est, estrato, asistencia, notas, beca, transporte))

            sql_perf = """
                INSERT INTO perfil_estudiante (
                    id_estudiante, estrato, porcentaje_asistencia, promedio_notas, tiene_beca, medio_transporte
                ) VALUES (%s, %s, %s, %s, %s, %s)
            """
            cur.executemany(sql_perf, filas_perf)
            conn.commit()

            cur.execute("SELECT COUNT(*) FROM estudiantes;")
            total_est = cur.fetchone()[0]
            cur.execute("SELECT COUNT(*) FROM perfil_estudiante;")
            total_perf = cur.fetchone()[0]
            cur.execute("SELECT COUNT(*) FROM vw_estudiantes_bi;")
            total_vista = cur.fetchone()[0]

            print(f"Insertadas {len(nuevos_ids):,} filas nuevas.")
            print(f"Total estudiantes: {total_est:,}")
            print(f"Total perfil_estudiante: {total_perf:,}")
            print(f"Total vw_estudiantes_bi: {total_vista:,}")
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


if __name__ == "__main__":
    main(5000)
