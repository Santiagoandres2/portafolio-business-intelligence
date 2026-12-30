CREATE OR REPLACE VIEW vw_estudiantes_bi AS
SELECT
    e.id_estudiante,
    e.codigo_estudiante,
    CONCAT(e.nombres, ' ', e.apellidos) AS nombre_completo,
    e.institucion,
    e.grado,
    CASE
        WHEN e.grado BETWEEN 1 AND 5 THEN 'Primaria'
        WHEN e.grado BETWEEN 6 AND 9 THEN 'Basica Secundaria'
        ELSE 'Media'
    END AS nivel_educativo,
    e.grupo,
    e.jornada,
    e.anio_academico,
    e.estado,
    CASE WHEN e.estado = 'Retirado' THEN 1 ELSE 0 END AS es_retirado,
    e.fecha_matricula,
    e.puntaje_icfes_2026,
    p.estrato,
    p.porcentaje_asistencia,
    p.promedio_notas,
    CASE
        WHEN p.promedio_notas < 3.0 THEN 'Bajo'
        WHEN p.promedio_notas < 4.0 THEN 'Basico'
        WHEN p.promedio_notas < 4.6 THEN 'Alto'
        ELSE 'Superior'
    END AS rango_desempeno,
    CASE
        WHEN p.porcentaje_asistencia < 80 OR p.promedio_notas < 3.0 THEN 'Si'
        ELSE 'No'
    END AS riesgo_academico,
    p.tiene_beca,
    p.medio_transporte
FROM estudiantes e
LEFT JOIN perfil_estudiante p
    ON e.id_estudiante = p.id_estudiante;
