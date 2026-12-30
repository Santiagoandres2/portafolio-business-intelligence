-- ============================================================================
-- Proyecto 2: Business Intelligence y Pricing Farmacéutico (Colombia)
-- Base de datos: mercado_farma_col (MySQL 8.0)
-- Modelo Constelación: 4 Dimensiones + 2 Tablas de Hechos + 3 Vistas BI
-- ============================================================================

CREATE DATABASE IF NOT EXISTS mercado_farma_col
  CHARACTER SET utf8mb4
  COLLATE utf8mb4_unicode_ci;

USE mercado_farma_col;

DROP VIEW IF EXISTS vw_bi_cruce_regulacion_vs_mercado;
DROP VIEW IF EXISTS vw_bi_termometro_precios;
DROP VIEW IF EXISTS vw_bi_precios_maximos;

DROP TABLE IF EXISTS fact_precios_maximos;
DROP TABLE IF EXISTS fact_termometro_precios;
DROP TABLE IF EXISTS dim_mercado_relevante;
DROP TABLE IF EXISTS dim_fabricante;
DROP TABLE IF EXISTS dim_factor_precio;
DROP TABLE IF EXISTS dim_principio_activo;

-- 1. Tabla puente 1:N por principio activo normalizado
CREATE TABLE dim_principio_activo (
    id_principio_activo INT AUTO_INCREMENT PRIMARY KEY,
    principio_activo_canonico VARCHAR(350) NOT NULL,
    principio_activo_norm VARCHAR(350) NOT NULL,
    esta_regulado_cnpmdm TINYINT(1) NOT NULL DEFAULT 0,
    esta_en_termometro TINYINT(1) NOT NULL DEFAULT 0,
    UNIQUE KEY uq_pa_norm (principio_activo_norm(250))
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

-- 2. Dimensión Mercado Relevante (soporta IDs alfanuméricos como '1259j' y distintas formas)
CREATE TABLE dim_mercado_relevante (
    id_mercado INT AUTO_INCREMENT PRIMARY KEY,
    id_mr VARCHAR(30) NOT NULL,
    mercado_relevante VARCHAR(400) NOT NULL,
    forma_farmaceutica VARCHAR(120),
    via_administracion VARCHAR(120),
    id_principio_activo INT NOT NULL,
    INDEX idx_mr_id (id_mr),
    CONSTRAINT fk_mr_pa FOREIGN KEY (id_principio_activo)
        REFERENCES dim_principio_activo(id_principio_activo)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

-- 3. Dimensión Fabricante
CREATE TABLE dim_fabricante (
    id_fabricante INT AUTO_INCREMENT PRIMARY KEY,
    fabricante VARCHAR(255) NOT NULL,
    UNIQUE KEY uq_fabricante (fabricante(200))
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

-- 4. Dimensión Factor de Precio (Termómetro)
CREATE TABLE dim_factor_precio (
    numerofactor INT PRIMARY KEY,
    factor_precio VARCHAR(20) NOT NULL,
    orden_factor INT NOT NULL
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

-- 5. Tabla de Hechos: Control Directo CNPMDM (Precios Máximos)
CREATE TABLE fact_precios_maximos (
    id_registro INT AUTO_INCREMENT PRIMARY KEY,
    no_registro INT NOT NULL,
    cum_ium VARCHAR(80) NOT NULL,
    id_mercado INT NOT NULL,
    id_principio_activo INT NOT NULL,
    medicamento TEXT NOT NULL,
    cantidad_unidad DECIMAL(18,4),
    unidad_medida VARCHAR(80),
    precio_institucional DECIMAL(18,2),
    margen_ips DECIMAL(18,4),
    precio_comercial_prim_sec DECIMAL(18,2) NULL,
    es_regulado_comercial VARCHAR(5) NOT NULL,
    precio_comercial_final DECIMAL(18,2) NULL,
    circular_cnpmdm VARCHAR(120) NOT NULL,
    fecha_inicio_vigencia DATE NOT NULL,
    ajuste VARCHAR(120),
    UNIQUE KEY uq_cum_ium (cum_ium),
    INDEX idx_pm_fecha (fecha_inicio_vigencia),
    INDEX idx_pm_pa (id_principio_activo),
    INDEX idx_pm_mr (id_mercado),
    CONSTRAINT fk_pm_mr FOREIGN KEY (id_mercado)
        REFERENCES dim_mercado_relevante(id_mercado),
    CONSTRAINT fk_pm_pa FOREIGN KEY (id_principio_activo)
        REFERENCES dim_principio_activo(id_principio_activo)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

-- 6. Tabla de Hechos: Termómetro de Precios (deduplicada)
CREATE TABLE fact_termometro_precios (
    id_registro INT AUTO_INCREMENT PRIMARY KEY,
    id_principio_activo INT NOT NULL,
    id_fabricante INT NOT NULL,
    numerofactor INT NOT NULL,
    unidad_dispensacion VARCHAR(120) NOT NULL,
    concentracion TEXT NOT NULL,
    unidad_base VARCHAR(80),
    nombre_comercial TEXT NOT NULL,
    precio_unitario DECIMAL(18,4) NOT NULL,
    INDEX idx_tp_pa (id_principio_activo),
    INDEX idx_tp_fab (id_fabricante),
    INDEX idx_tp_fac (numerofactor),
    CONSTRAINT fk_tp_pa FOREIGN KEY (id_principio_activo)
        REFERENCES dim_principio_activo(id_principio_activo),
    CONSTRAINT fk_tp_fab FOREIGN KEY (id_fabricante)
        REFERENCES dim_fabricante(id_fabricante),
    CONSTRAINT fk_tp_fac FOREIGN KEY (numerofactor)
        REFERENCES dim_factor_precio(numerofactor)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

-- ============================================================================
-- VISTAS ANALÍTICAS PARA BI Y POWER BI
-- ============================================================================

CREATE VIEW vw_bi_precios_maximos AS
SELECT
    f.id_registro,
    f.cum_ium,
    f.id_mercado,
    mr.id_mr,
    mr.mercado_relevante,
    mr.forma_farmaceutica,
    mr.via_administracion,
    f.id_principio_activo,
    pa.principio_activo_canonico AS principio_activo,
    f.medicamento,
    f.cantidad_unidad,
    f.unidad_medida,
    f.precio_institucional,
    f.margen_ips,
    ROUND(
        CASE WHEN f.precio_institucional > 0
             THEN (f.margen_ips / f.precio_institucional) * 100
             ELSE 0 END, 2
    ) AS porcentaje_margen_ips,
    ROUND(
        CASE WHEN f.cantidad_unidad > 0
             THEN f.precio_institucional / f.cantidad_unidad
             ELSE NULL END, 4
    ) AS precio_inst_por_unidad,
    f.precio_comercial_prim_sec,
    f.es_regulado_comercial,
    ROUND(
        CASE WHEN f.precio_comercial_prim_sec IS NOT NULL
             THEN f.precio_comercial_prim_sec - f.precio_institucional
             ELSE NULL END, 2
    ) AS brecha_comercial_inst_cop,
    ROUND(
        CASE WHEN f.precio_comercial_prim_sec IS NOT NULL AND f.precio_institucional > 0
             THEN ((f.precio_comercial_prim_sec - f.precio_institucional) / f.precio_institucional) * 100
             ELSE NULL END, 2
    ) AS brecha_comercial_inst_pct,
    f.precio_comercial_final,
    f.circular_cnpmdm,
    f.fecha_inicio_vigencia,
    YEAR(f.fecha_inicio_vigencia) AS anio_vigencia,
    f.ajuste
FROM fact_precios_maximos f
JOIN dim_mercado_relevante mr ON f.id_mercado = mr.id_mercado
JOIN dim_principio_activo pa ON f.id_principio_activo = pa.id_principio_activo;

CREATE VIEW vw_bi_termometro_precios AS
SELECT
    t.id_registro,
    t.id_principio_activo,
    pa.principio_activo_canonico AS principio_activo,
    CASE WHEN pa.esta_regulado_cnpmdm = 1 THEN 'Regulado CNPMDM' ELSE 'Sin Control Directo' END AS estado_regulacion,
    t.id_fabricante,
    fab.fabricante,
    t.numerofactor,
    fac.factor_precio,
    t.unidad_dispensacion,
    t.concentracion,
    t.unidad_base,
    t.nombre_comercial,
    t.precio_unitario
FROM fact_termometro_precios t
JOIN dim_principio_activo pa ON t.id_principio_activo = pa.id_principio_activo
JOIN dim_fabricante fab ON t.id_fabricante = fab.id_fabricante
JOIN dim_factor_precio fac ON t.numerofactor = fac.numerofactor;

CREATE VIEW vw_bi_cruce_regulacion_vs_mercado AS
WITH pm_agg AS (
    SELECT
        id_principio_activo,
        COUNT(*) AS total_cums_regulados,
        SUM(CASE WHEN es_regulado_comercial = 'Sí' THEN 1 ELSE 0 END) AS cums_regulados_comercial,
        ROUND(AVG(precio_institucional), 2) AS precio_inst_promedio,
        ROUND(AVG(margen_ips), 2) AS margen_ips_promedio
    FROM fact_precios_maximos
    GROUP BY id_principio_activo
),
tp_agg AS (
    SELECT
        id_principio_activo,
        COUNT(*) AS total_presentaciones_termometro,
        COUNT(DISTINCT id_fabricante) AS total_fabricantes,
        ROUND(AVG(precio_unitario), 2) AS precio_unitario_promedio,
        ROUND(MIN(precio_unitario), 2) AS precio_unitario_min,
        ROUND(MAX(precio_unitario), 2) AS precio_unitario_max,
        ROUND(
            CASE WHEN MIN(precio_unitario) > 0
                 THEN MAX(precio_unitario) / MIN(precio_unitario)
                 ELSE NULL END, 2
        ) AS ratio_dispersion_max_min,
        ROUND(SUM(CASE WHEN numerofactor = 3 THEN 1 ELSE 0 END) * 100.0 / COUNT(*), 2) AS pct_factor_alto
    FROM fact_termometro_precios
    GROUP BY id_principio_activo
)
SELECT
    pa.id_principio_activo,
    pa.principio_activo_canonico AS principio_activo,
    pa.esta_regulado_cnpmdm,
    pa.esta_en_termometro,
    COALESCE(pm.total_cums_regulados, 0) AS total_cums_regulados,
    COALESCE(pm.cums_regulados_comercial, 0) AS cums_regulados_comercial,
    pm.precio_inst_promedio,
    pm.margen_ips_promedio,
    COALESCE(tp.total_presentaciones_termometro, 0) AS total_presentaciones_termometro,
    COALESCE(tp.total_fabricantes, 0) AS total_fabricantes,
    tp.precio_unitario_promedio,
    tp.precio_unitario_min,
    tp.precio_unitario_max,
    tp.ratio_dispersion_max_min,
    tp.pct_factor_alto
FROM dim_principio_activo pa
LEFT JOIN pm_agg pm ON pa.id_principio_activo = pm.id_principio_activo
LEFT JOIN tp_agg tp ON pa.id_principio_activo = tp.id_principio_activo
WHERE pa.esta_regulado_cnpmdm = 1 AND pa.esta_en_termometro = 1;
