# 🎓 Proyecto 1: BI Académico, Deserción y Riesgo Estudiantil 2026

Proyecto **End-to-End de Business Intelligence** enfocado en analizar la retención, el rendimiento académico, los resultados ICFES y la detección temprana de estudiantes en riesgo crítico sobre una base de **8,634 registros** (datos ficticios generados para simulación analítica).

---

## 🎯 Objetivos de Negocio
1. Medir la **tasa de deserción y retención** por grado, jornada, estrato socioeconómico y medio de transporte.
2. Monitorear la evolución mensual de matrículas y el desempeño académico (`promedio_notas`, `porcentaje_asistencia`, `puntaje_icfes_2026`).
3. Detectar **estudiantes activos en riesgo crítico** (asistencia < 80% y promedio de notas < 3.0) para priorizar intervenciones oportunas.

---

## 🏗️ Arquitectura del Proyecto

```text
MySQL (vw_estudiantes_bi.sql)
        │
        ▼
Python ETL (generar_excel_powerbi.py)
  ├── Limpieza y normalización de categorías
  ├── Generación de Modelo Estrella (Fact_Estudiantes, Dim_Calendario, Dim_Grado)
  └── Exportación a Excel estructurado y CSV
        │
        ▼
Power BI Desktop (Estudiantes_BI.pbip)
  ├── Relaciones 1:N (Calendario y Grado)
  ├── Tabla _Medidas con 12 medidas DAX
  └── Dashboard de 2 páginas (Resumen Ejecutivo + Alertas y Riesgo)
```

---

## 📈 KPIs y Hallazgos Principales

| Indicador | Valor |
| :--- | :--- |
| **Total Estudiantes** | **8,634** |
| **Estudiantes Activos / Retirados** | **6,455** / **2,179** |
| **Tasa de Deserción / Retención** | **25.2%** / **74.8%** |
| **Promedio de Notas** | **3.50** / 5.00 |
| **Promedio de Asistencia** | **80.4%** |
| **Promedio ICFES 2026** | **327.2** |
| **Activos en Riesgo Crítico** | **1,011** |
| **Cobertura de Becas** | **29.3%** |

---

## 🧮 Medidas DAX Implementadas (`_Medidas`)
Las medidas principales del modelo semántico incluyen:
- `Total Estudiantes`, `Estudiantes Activos`, `Estudiantes Retirados`
- `Tasa Desercion %`, `Tasa Retencion %`
- `Promedio Notas`, `Promedio Asistencia %`, `Promedio ICFES 2026`
- `Estudiantes en Riesgo`, `Indice Riesgo %`, `Activos en Riesgo Critico`, `Cobertura Becas %`

---

## 📊 Evidencia Visual

### Dashboard Power BI — Página 1: Resumen Ejecutivo
![Dashboard Power BI - Resumen Ejecutivo](./reportes/power_bi/dashboard_pagina_1.png)

### Dashboard Power BI — Página 2: Alertas Tempranas y Riesgo Académico
![Dashboard Power BI - Alertas y Riesgo](./reportes/power_bi/dashboard_pagina_2.png)

📄 **[Descargar Dashboard Power BI en PDF](./reportes/power_bi/Dashboard_Estudiantes_BI.pdf)** · 📥 **[Descargar Dashboard Interactivo en Excel (`Dashboard_Estudiantes_Pro_v2.xlsx`)](./reportes/Dashboard_Estudiantes_Pro_v2.xlsx)**

### Versión Interactiva en Excel Avanzado (`Dashboard_Estudiantes_Pro_v2.xlsx`)
![Dashboard Estudiantes Pro v2 en Excel](./reportes/dashboard_estudiantes_excel.png)

### Gráficas de Análisis Exploratorio (Python)
| Matrículas por Mes | Deserción por Grado | ICFES por Jornada y Beca |
| :---: | :---: | :---: |
| ![Matrículas por Mes](./reportes/graficas/matriculas_por_mes.png) | ![Deserción por Grado](./reportes/graficas/desercion_por_grado.png) | ![ICFES por Jornada y Beca](./reportes/graficas/icfes_jornada_beca.png) |

---

## 📁 Estructura de la Carpeta
- `scripts/vw_estudiantes_bi.sql` — Vista SQL en MySQL.
- `scripts/generar_excel_powerbi.py` — Script ETL que construye el modelo estrella.
- `scripts/analisis_completo_bi.py` — Análisis exploratorio y generación de gráficas.
- `scripts/crear_dashboard_pro_v2.py` — Generador automatizado de dashboard en Excel.
- `reportes/power_bi/Estudiantes_BI.pbip` — Proyecto de Power BI (TMDL + PBIR).
- `reportes/power_bi/guia_y_medidas_dax.md` — Documentación del modelo y medidas DAX.
