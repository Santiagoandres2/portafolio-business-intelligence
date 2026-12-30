# 📊 Portafolio de Business Intelligence & Analítica de Datos

**Santiago Andrés Mesa Serrano**  
*SQL (MySQL) · Python (Pandas, ETL, Visualización) · Modelado Estrella · Power BI (DAX, PBIP) · Excel Avanzado*

Bienvenido a mi portafolio de proyectos **End-to-End de Business Intelligence**, diseñados para transformar datos crudos en modelos analíticos limpios, métricas accionables y dashboards ejecutivos orientados a la toma de decisiones.

---

## 🚀 Proyectos

### 1. [Análisis de Deserción, Rendimiento Académico y Riesgo Estudiantil 2026](./Proyecto%201%20estudiantes/)
Sistema completo de BI educativo sobre **8,634 registros** de estudiantes (datos sintéticos con estructura realista):
- **Problema de negocio:** Identificar factores asociados a la deserción escolar (**25.2%**) y detectar de forma temprana a los **1,011 estudiantes activos en riesgo crítico** (asistencia < 80% y promedio < 3.0).
- **Arquitectura:** Vista analítica en **MySQL** (`vw_estudiantes_bi.sql`) → Pipeline ETL y generación de **Modelo Estrella** en **Python** → Dashboard de 2 páginas en **Power BI** (formato `.pbip` con 12 medidas DAX).
- **KPIs principales:** Total Estudiantes (`8,634`), Tasa de Deserción (`25.2%`), Promedio de Notas (`3.50`), Asistencia (`80.4%`), ICFES 2026 (`327.2`), Cobertura de Becas (`29.3%`).

👉 **[Ver documentación técnica y detalles del Proyecto 1](./Proyecto%201%20estudiantes/README.md)**

---

### 2. [BI y Pricing del Mercado Farmacéutico en Colombia (Datos Oficiales CNPMDM & MinSalud)](./Proyecto%202%20precios%20de%20medicamentos/)
Análisis **End-to-End de Pricing y Regulación Farmacéutica** sobre **39,458 medicamentos regulados (CNPMDM)** y **12,408 presentaciones del Termómetro Comercial** (452 fabricantes):
- **Problema de negocio:** Evaluar cobertura de control directo comercial (**67.3%** regulado vs **32.7%** sin tope), dispersión intra-molécula (**2.5x**) y auditoría de anomalías reales en fuentes oficiales.
- **Arquitectura:** **MySQL 8.0** (`mercado_farma_col`, modelo constelación con tabla puente `dim_principio_activo` 1:N cruzando **393 moléculas**) → **Python ETL** → **Power BI (`.pbip`)** con 18 medidas DAX y **4 páginas ejecutivas**.
- **KPIs principales:** `39,458` CUMs Regulados · `67.3%` Tope Comercial · `$65,984` Mediana Institucional · `6.55%` Margen IPS · `12,408` Presentaciones Termómetro · `$3,844` Mediana Unitaria · `2.5x` Dispersión Máx/Mín.

👉 **[Ver Informe Ejecutivo](./Proyecto%202%20precios%20de%20medicamentos/INFORME_EJECUTIVO.md)** · **[Ver documentación y código del Proyecto 2](./Proyecto%202%20precios%20de%20medicamentos/README.md)**

---

### 3. [Dashboard Interactivo de Análisis de Ventas Globales (Excel Avanzado)](./Proyecto%203%20ventas%20supermercado%20excel/)
Dashboard gerencial interactivo en **Excel Avanzado** (Tablas Dinámicas, Segmentadores y Gráficos Combinados) sobre ventas globales (2011–2014):
- **KPIs principales:** Total Facturado (`$4,299,866`) · Ticket Promedio (`$245.27`) · Volumen de Compras (`17,531`) · Clientes Únicos (`1,511`).
- **Análisis:** estacionalidad mensual (pico en diciembre con `$533,519`), Top 5 países y clientes, métodos de envío, segmentos y ventas por región.

👉 **[Ver detalles y descargar Excel del Proyecto 3](./Proyecto%203%20ventas%20supermercado%20excel/README.md)**

---

## 🛠️ Stack Tecnológico

| Área | Herramientas |
| :--- | :--- |
| **Bases de Datos & SQL** | MySQL, Vistas Analíticas, Modelado Relacional |
| **ETL & Análisis** | Python (`pandas`, `pymysql`, `openpyxl`, `matplotlib`, `seaborn`) |
| **Business Intelligence** | Power BI Desktop, DAX, Modelo Estrella, Formato Proyecto (`.pbip` / TMDL) |
| **Hojas de Cálculo** | Excel (Tablas estructuradas, Dashboards ejecutivos) |

---

## 📬 Contacto

- **Ubicación:** Bogotá - Colombia
- **Correos:** `smesas@unbosque.edu.co` · `santi30017@hotmail.com`
- **WhatsApp:** [+57 321 703 7560](https://wa.me/573217037560) (Principal) · [+57 311 853 0511](https://wa.me/573118530511) (Secundario)
