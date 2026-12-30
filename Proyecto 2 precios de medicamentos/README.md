# 💊 Proyecto 2: BI y Pricing del Mercado Farmacéutico en Colombia

Proyecto **End-to-End de Business Intelligence y Pricing Farmacéutico** construido sobre datos oficiales de Colombia (CNPMDM y Termómetro de Precios del Ministerio de Salud), integrando **MySQL 8.0**, **Python (ETL y Auditoría de Calidad)** y **Power BI (`.pbip`, Modelo Constelación y 18 medidas DAX)**.

👉 **[Leer el Informe Ejecutivo Completo (Hallazgos y Recomendaciones)](./INFORME_EJECUTIVO.md)**

---

## 🏗️ Arquitectura del Proyecto

```text
Fuentes Oficiales CSV (CNPMDM 39,458 filas + Termómetro 12,534 filas)
        │
        ▼
Python ETL & Auditoría (scripts/02_etl_mercado_farma_col.py)
  ├── Limpieza de 8 columnas vacías, separadores mixtos y 'No Regulado'
  ├── Deduplicación de 126 filas exactas y normalización de fabricantes
  └── Creación de tabla puente 1:N por principio activo normalizado
        │
        ▼
MySQL 8.0 — Base de datos: mercado_farma_col (scripts/01_schema_y_vistas.sql)
  ├── 4 Dimensiones (dim_principio_activo, dim_mercado_relevante, dim_fabricante, dim_factor_precio)
  ├── 2 Tablas de Hechos (fact_precios_maximos, fact_termometro_precios)
  └── 3 Vistas Analíticas BI (vw_bi_precios_maximos, vw_bi_termometro_precios, vw_bi_cruce_regulacion_vs_mercado)
        │
        ▼
Power BI Desktop (reportes/power_bi/Mercado_Farma_BI.pbip)
  ├── Modelo Constelación con 5 relaciones 1:N activas
  ├── 18 Medidas DAX en _Medidas (medianas, coberturas y dispersión)
  └── 4 Páginas Ejecutivas (Regulación CNPMDM, Termómetro, Cruce y Ranking de Precios)
```

---

## 📊 Evidencia Visual (Power BI — 4 Páginas)

### Página 1: Regulación de Precios Máximos (CNPMDM)
![Página 1 - Regulación CNPMDM](./reportes/power_bi/dashboard_pagina_1.png)

### Página 2: Termómetro Comercial y Competencia
![Página 2 - Termómetro Comercial](./reportes/power_bi/dashboard_pagina_2.png)

### Página 3: Cruce Regulación vs. Mercado (393 Moléculas)
![Página 3 - Cruce Regulación vs Mercado](./reportes/power_bi/dashboard_pagina_3.png)

### Página 4: Ranking de Precios (Más Costosos vs. Más Económicos)
![Página 4 - Ranking de Precios](./reportes/power_bi/dashboard_pagina_4.png)

📄 **[Descargar Dashboard Completo en PDF](./reportes/power_bi/Mercado_Farma_BI.pdf)**

### Gráficas de Análisis Exploratorio (Python)
| Regulados por Año | Top 10 Fabricantes | Distribución Factor de Precio |
| :---: | :---: | :---: |
| ![Regulados por Año](./reportes/graficas/regulados_por_anio.png) | ![Top Fabricantes](./reportes/graficas/top_fabricantes_termometro.png) | ![Factor de Precio](./reportes/graficas/distribucion_factor_precio.png) |

---

## 📁 Estructura de la Carpeta
- `INFORME_EJECUTIVO.md` — Informe gerencial con KPIs, hallazgos (*Dato → Impacto → Acción*) y auditoría de anomalías.
- `scripts/01_schema_y_vistas.sql` — DDL completo de `mercado_farma_col` y las 3 vistas BI.
- `scripts/02_etl_mercado_farma_col.py` — Pipeline ETL de limpieza, normalización y carga en MySQL.
- `scripts/03_generar_excel_powerbi.py` — Exportador del modelo constelación para Power BI.
- `reportes/power_bi/Mercado_Farma_BI.pbip` — Proyecto de Power BI (TMDL + PBIR, 4 páginas).
- `reportes/graficas/` — Gráficas exploratorias generadas en Python.
