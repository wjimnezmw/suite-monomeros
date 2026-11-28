-- Base de datos para reportes de mantenimiento (MySQL 8+)
-- Ejecutar desde MySQL Shell: \source ruta/schema_mysql.sql
-- O pegar por partes en Workbench.

CREATE DATABASE IF NOT EXISTS mantenimientos
  CHARACTER SET utf8mb4
  COLLATE utf8mb4_unicode_ci;

USE mantenimientos;

DROP TABLE IF EXISTS mantenimientos_registros;

CREATE TABLE mantenimientos_registros (
    id INT UNSIGNED NOT NULL AUTO_INCREMENT,
    serial VARCHAR(128) NOT NULL,
    nombre_archivo VARCHAR(512) NOT NULL,
    fecha_importacion VARCHAR(64) NOT NULL,
    version_formato VARCHAR(32) NULL,
    fecha_mantenimiento VARCHAR(128) NULL,
    operado_por VARCHAR(512) NULL,
    operado_por_login VARCHAR(128) NULL,
    responsable_si VARCHAR(32) NULL,
    responsable_no VARCHAR(32) NULL,
    responsable_equipo VARCHAR(512) NULL,
    soporte_tecnico VARCHAR(512) NULL,
    ciudad VARCHAR(256) NULL,
    marca VARCHAR(256) NULL,
    modelo VARCHAR(256) NULL,
    nombre_equipo VARCHAR(256) NULL,
    sistema_operativo VARCHAR(512) NULL,
    tipo_equipo VARCHAR(512) NULL,
    checklist_tipo_fisico VARCHAR(32) NULL,
    checklist_tipo_logico VARCHAR(32) NULL,
    checklist_bloque LONGTEXT NULL,
    checklist_items_json LONGTEXT NULL,
    diagnostico_equipo_funcional_si VARCHAR(32) NULL,
    diagnostico_equipo_funcional_no VARCHAR(32) NULL,
    diagnostico_estado_general VARCHAR(32) NULL,
    recomendaciones LONGTEXT NULL,
    procesador VARCHAR(512) NULL,
    memoria_ram VARCHAR(256) NULL,
    slots_memoria VARCHAR(512) NULL,
    discos_fisicos TEXT NULL,
    smart_salud VARCHAR(128) NULL,
    particiones TEXT NULL,
    bateria VARCHAR(256) NULL,
    ultimo_reinicio VARCHAR(128) NULL,
    observaciones_entrega LONGTEXT NULL,
    certificado_serie VARCHAR(128) NULL,
    certificado_huella VARCHAR(256) NULL,
    certificado_vigencia VARCHAR(256) NULL,
    texto_completo LONGTEXT NULL,
    PRIMARY KEY (id),
    UNIQUE KEY uq_serial_fecha_archivo (serial, fecha_mantenimiento, nombre_archivo)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;
