-- Carga de CSV desde etl/salida_csv

COPY especialidades (
    id_especialidad, nombre, hoja_origen, tipo_protocolo, tiene_conflictos_en_cuarentena
)
FROM '/seed/especialidades.csv'
WITH (FORMAT csv, HEADER true, NULL '', ENCODING 'UTF8');

COPY estudios (
    id_estudio, nombre_estandar, categoria, descripcion, objetivo, aliases_origen
)
FROM '/seed/estudios.csv'
WITH (FORMAT csv, HEADER true, NULL '', ENCODING 'UTF8');

COPY factores_riesgo (
    id_factor, codigo, nombre_factor, tipo, pregunta_sugerida
)
FROM '/seed/factores_riesgo.csv'
WITH (FORMAT csv, HEADER true, NULL '', ENCODING 'UTF8');

COPY reglas_tamizaje (
    id_regla, id_estudio, id_especialidad, contexto_clinico, estado_recomendacion,
    etapa_texto, edad_min_meses, edad_max_meses, sexo_aplica, poblacion_objetivo,
    frecuencia_texto, intervalo_meses, que_no_hacer, evidencia_guia, notas_origen, es_unica_vez
)
FROM '/seed/reglas_tamizaje.csv'
WITH (FORMAT csv, HEADER true, NULL '', ENCODING 'UTF8');

COPY regla_factores_riesgo (
    id_regla, id_factor, operador, valor_umbral, grupo_logico
)
FROM '/seed/regla_factores_riesgo.csv'
WITH (FORMAT csv, HEADER true, NULL '', ENCODING 'UTF8');

COPY control_prenatal (
    id_control, id_especialidad, etapa_gestacional, semana_min, semana_max,
    profesional_responsable, anamnesis, exploraciones, analiticas, consejos, notas_origen
)
FROM '/seed/control_prenatal.csv'
WITH (FORMAT csv, HEADER true, NULL '', ENCODING 'UTF8');

COPY cuarentena_revision (
    id_cuarentena, id_especialidad, hoja_origen, ubicacion_celda, motivo_cuarentena,
    texto_original_crudo, texto_limpio, accion_sugerida, especialidades_en_conflicto
)
FROM '/seed/cuarentena_revision.csv'
WITH (FORMAT csv, HEADER true, NULL '', ENCODING 'UTF8');

COPY auditoria_revision_medica (
    id_incidencia, hoja_origen, celda, tipo_incidencia, antes, despues, detalle
)
FROM '/seed/auditoria_revision_medica.csv'
WITH (FORMAT csv, HEADER true, NULL '', ENCODING 'UTF8');

-- Sincronizar secuencias IDENTITY al MAX(id) real (p. ej. reglas_tamizaje llega a 433 con 431 filas)
SELECT setval(pg_get_serial_sequence('especialidades', 'id_especialidad'), COALESCE((SELECT MAX(id_especialidad) FROM especialidades), 1), true);
SELECT setval(pg_get_serial_sequence('estudios', 'id_estudio'), COALESCE((SELECT MAX(id_estudio) FROM estudios), 1), true);
SELECT setval(pg_get_serial_sequence('factores_riesgo', 'id_factor'), COALESCE((SELECT MAX(id_factor) FROM factores_riesgo), 1), true);
SELECT setval(pg_get_serial_sequence('reglas_tamizaje', 'id_regla'), COALESCE((SELECT MAX(id_regla) FROM reglas_tamizaje), 1), true);
SELECT setval(pg_get_serial_sequence('control_prenatal', 'id_control'), COALESCE((SELECT MAX(id_control) FROM control_prenatal), 1), true);
SELECT setval(pg_get_serial_sequence('cuarentena_revision', 'id_cuarentena'), COALESCE((SELECT MAX(id_cuarentena) FROM cuarentena_revision), 1), true);
SELECT setval(pg_get_serial_sequence('auditoria_revision_medica', 'id_incidencia'), COALESCE((SELECT MAX(id_incidencia) FROM auditoria_revision_medica), 1), true);
