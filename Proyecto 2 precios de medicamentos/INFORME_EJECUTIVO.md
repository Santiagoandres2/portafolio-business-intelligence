# 📊 Informe Ejecutivo: Pricing y Regulación del Mercado Farmacéutico en Colombia

**Autor:** Santiago Andrés Mesa Serrano  
**Rol:** Analista de Business Intelligence & Pricing  
**Fuentes Oficiales:** Control Directo CNPMDM (`Precios maximos.csv`) y Termómetro de Precios MinSalud (`Termometro de precios.csv`)  
**Base de Datos:** `mercado_farma_col` (MySQL 8.0 · Modelo Constelación · Power BI `.pbip`)

---

## 1. Resumen Ejecutivo
Se auditó, normalizó y modeló la información oficial de **39,458 medicamentos (CUM/IUM)** bajo Control Directo de precios (CNPMDM) y **12,408 presentaciones comerciales** del Termómetro de Precios en Colombia (452 fabricantes). Mediante una tabla puente por principio activo normalizado (`dim_principio_activo`), se logró cruzar **393 moléculas compartidas** (74.1% del universo regulado) sin generar duplicación cartesiana.

**Titular principal:** Aunque el 67.3% de los CUMs regulados tiene techo en canal comercial, un **32.7% opera sin tope comercial**, y dentro de una misma molécula la mediana de dispersión entre la presentación más costosa y la más económica alcanza **2.5x**, revelando oportunidades directas de ahorro en compras institucionales y negociación con laboratorios.

---

## 2. Tablero de KPIs Clave

| Dimensión | Indicador | Valor Real |
| :--- | :--- | ---: |
| **Regulación CNPMDM** | Total CUMs Regulados | **39,458** |
| **Regulación CNPMDM** | Cobertura con Tope en Canal Comercial | **67.3%** (26,556) |
| **Regulación CNPMDM** | Sin Tope Comercial (`No Regulado`) | **32.7%** (12,902) |
| **Regulación CNPMDM** | Mediana Precio Máximo Institucional | **$65,984 COP** |
| **Regulación CNPMDM** | Margen IPS Promedio | **6.55%** |
| **Termómetro Comercial** | Presentaciones Analizadas (deduplicadas) | **12,408** |
| **Termómetro Comercial** | Mediana Precio por Unidad Mínima | **$3,844 COP** |
| **Termómetro Comercial** | Participación en Factor de Precio **Alto** | **21.8%** |
| **Cruce Estratégico** | Moléculas Compartidas (CNPMDM ∩ Termómetro) | **393** |
| **Cruce Estratégico** | Mediana de Dispersión Intra-Molécula (Máx/Mín) | **2.5x** |

---

## 3. Hallazgos Clave (*Dato → Impacto → Acción*)

### Hallazgo 1 — Brecha de Cobertura en Canal Comercial (32.7% sin tope)
- **Dato:** De los 39,458 CUMs bajo control institucional, **12,902 (32.7%)** figuran sin regulación en el canal comercial primario/secundario. En los 26,556 CUMs regulados en ambos canales, el techo comercial es idéntico al institucional; la diferencia económica la explica el **Margen IPS promedio de 6.55%**.
- **Impacto:** Exposición a sobreprecios en compras minoristas/privadas frente al referente institucional.
- **Acción:** Priorizar auditorías de precios de compra en los mercados relevantes sin tope comercial y usar el precio institucional como techo interno de negociación.

### Hallazgo 2 — Alta Concentración de CUMs en Terapias Crónicas (Pareto)
- **Dato:** Los 5 mercados relevantes con mayor cantidad de CUMs regulados son **Pregabalina** (1,071), **Montelukast** (1,016), **Quetiapina** (854), **Lamotrigina** (765) y **Enoxaparina de Sodio** (730).
- **Impacto:** Alta oferta competitiva en medicamentos crónicos de gran volumen permite negociar descuentos por volumen muy por debajo del techo CNPMDM.
- **Acción:** Concentrar licitaciones y convenios marco en estos mercados de alta concurrencia de oferentes.

### Hallazgo 3 — Dispersión de 2.5x y Persistencia del Factor Alto bajo Regulación
- **Dato:** En las 393 moléculas compartidas, el porcentaje de presentaciones en factor **Alto** es de **22.5%** en moléculas reguladas frente a **21.5%** en moléculas sin control directo, con una **mediana de dispersión de 2.5x** entre el precio máximo y mínimo por molécula.
- **Impacto:** La regulación fija techos, pero no elimina la brecha entre marcas innovadoras/premium y alternativas genéricas bioequivalentes.
- **Acción:** Implementar tableros de sustitución terapéutica por principio activo priorizando moléculas con dispersión superior a 3x.

### Hallazgo 4 — Liderazgo de Portafolio por Fabricante
- **Dato:** Los 5 fabricantes con mayor número de presentaciones en el Termómetro son **Tecnoquímicas** (580), **Procaps** (408), **Mega Labs** (348), **Lafrancol** (336) y **Genfar** (296).
- **Impacto:** Cinco laboratorios concentran una porción sustancial de la oferta comercial visible, siendo socios estratégicos clave para acuerdos de abastecimiento.
- **Acción:** Negociar canastas integrales por fabricante cruzando su participación en factores `Bajo` vs `Alto`.

### Hallazgo 5 — Auditoría de Calidad de Datos en Fuentes Oficiales (Valor Agregado BI)
- **Dato:** Al validar la lógica de precios se detectaron y documentaron 3 anomalías reales en los archivos oficiales:
  1. **126 filas 100% duplicadas** en el Termómetro (eliminadas en ETL) y variantes de tildes en fabricantes (normalizadas de 454 a 452).
  2. **26 outliers >20x su mediana** en CNPMDM (incluyendo errores de unidad en la fuente oficial como `Filgrastim` registrado en `mg` en vez de `mcg` a $635.6M, y `Fingolimod` en `50 mg` en vez de `0.5 mg` a $595.6M).
  3. **11 registros atípicos menores a $1 COP** en el Termómetro (filtrados con `precio_unitario >= 10` en el ranking de más económicos).
- **Impacto:** Usar promedios o máximos sin depuración habría distorsionado completamente el ranking y las conclusiones ejecutivas.
- **Acción:** Estandarizar la **Mediana** como métrica principal de pricing y mantener reglas automáticas de validación de outliers en el pipeline ETL.

---

## 4. Conclusiones y Próximos Pasos
1. **Compras basadas en Mediana y Referente Institucional:** Establecer alertas automáticas cuando una cotización supere el percentil 75 o el techo institucional CNPMDM.
2. **Enfoque en Terapias de Alto Costo Legítimas:** Monitorear con trazabilidad individual las terapias huérfanas de mayor mediana institucional (`Nusinersen $270.6M`, `Alemtuzumab $196.1M`, `Ácido Cólico $149.6M`, `Taliglucerasa Alfa $93.3M`).
3. **Actualización Continua:** Automatizar la re-ejecución del pipeline (`02_etl_mercado_farma_col.py` → `03_generar_excel_powerbi.py`) ante cada nueva Circular CNPMDM.
