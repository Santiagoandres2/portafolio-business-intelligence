# Guía de Power BI y Medidas DAX — Modelo Estrella Estudiantes

## 1. Cómo cargar los datos en Power BI Desktop (Método más rápido: Excel)
1. Abre **Power BI Desktop** → **Obtener datos** → **Libro de Excel**.
2. Selecciona **`Modelo_Estudiantes_PowerBI.xlsx`** (en `reportes/power_bi/`).
3. Marca las **3 tablas oficiales** (ícono con franja azul arriba):
   - **`Fact_Estudiantes`** (8,634 registros con `mes_matricula`, `estrato_lbl`, `riesgo_academico`, `riesgo_critico`)
   - **`Dim_Calendario`** (calendario 2026 ordenado por `mes_num`)
   - **`Dim_Grado`** (grados 1–11 y `nivel_educativo` con `orden_nivel`)
4. Haz clic en **Cargar**.
5. En la vista **Modelo**, verifica estas 2 relaciones (1 a muchos):
   - `Dim_Calendario[fecha]` (1) → `Fact_Estudiantes[fecha_matricula]` (*)
   - `Dim_Grado[grado]` (1) → `Fact_Estudiantes[grado]` (*)

*(Alternativa: también puedes conectar Power BI directo a MySQL `127.0.0.1` → base `chatgpt` → vista `vw_estudiantes_bi`, o usar los CSV actualizados de esta misma carpeta).*

---

## 2. Medidas DAX (copiar y pegar en Power BI)
Crea una tabla vacía llamada `_Medidas` (Inicio → Especificar datos) y agrega estas medidas:

```dax
Total Estudiantes = COUNTROWS(Fact_Estudiantes)

Estudiantes Activos =
CALCULATE([Total Estudiantes], Fact_Estudiantes[estado] = "Activo")

Estudiantes Retirados =
CALCULATE([Total Estudiantes], Fact_Estudiantes[estado] = "Retirado")

Tasa Desercion % =
DIVIDE([Estudiantes Retirados], [Total Estudiantes], 0)

Tasa Retencion % =
DIVIDE([Estudiantes Activos], [Total Estudiantes], 0)

Promedio Notas =
AVERAGE(Fact_Estudiantes[promedio_notas])

Promedio Asistencia % =
AVERAGE(Fact_Estudiantes[porcentaje_asistencia]) / 100

Promedio ICFES 2026 =
AVERAGE(Fact_Estudiantes[puntaje_icfes_2026])

Estudiantes en Riesgo =
CALCULATE([Total Estudiantes], Fact_Estudiantes[riesgo_academico] = "Si")

Indice Riesgo % =
DIVIDE([Estudiantes en Riesgo], [Total Estudiantes], 0)

Activos en Riesgo Critico =
CALCULATE(
    [Total Estudiantes],
    Fact_Estudiantes[estado] = "Activo",
    Fact_Estudiantes[riesgo_critico] = "Si"
)

Cobertura Becas % =
DIVIDE(
    CALCULATE([Total Estudiantes], Fact_Estudiantes[tiene_beca] = "Si"),
    [Total Estudiantes],
    0
)
```

---

## 3. Replicar el mismo diseño Pro v2 en Power BI
- **Panel izquierdo (Segmentadores):** `jornada`, `Dim_Grado[nivel_educativo]`, `tiene_beca`, `estrato_lbl`.
- **Fila superior (5 Tarjetas KPI):** `Total Estudiantes`, `Tasa Desercion %`, `Promedio Notas`, `Promedio Asistencia %`, `Promedio ICFES 2026`.
- **Fila media (2 gráficos):**
  1. Línea: `Dim_Calendario[mes_corto]` (ordenado por `mes_num`) vs `Total Estudiantes`.
  2. Columnas: `Dim_Grado[grado]` vs `Tasa Desercion %`.
- **Fila inferior (3 gráficos):**
  3. Anillo (Dona): `estado` vs `Total Estudiantes`.
  4. Barras horizontales: `estrato_lbl` vs `Total Estudiantes`.
  5. Barras horizontales: `medio_transporte` vs `Tasa Desercion %`.
- **Página 2 (Alertas):** Tarjeta `Activos en Riesgo Critico` + tabla filtrada por `estado = "Activo"` y `riesgo_critico = "Si"`.
