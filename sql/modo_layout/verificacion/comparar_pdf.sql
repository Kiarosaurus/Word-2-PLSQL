-- Verificación de RPT_LAYOUT: el mismo reporte, con los mismos parámetros, debe dar el mismo
-- PDF byte a byte antes y después de instalar una versión nueva del motor.
--
-- Se ejecuta en el esquema de los reportes (APEX > SQL Workshop > SQL Commands), una sentencia
-- o bloque a la vez. No necesita permisos de DBA: usa DBMS_LOB, UTL_RAW y DBMS_SCHEDULER.
--
-- Orden:
--   1. Con el motor actual instalado: secciones 1 a 4 (objetos y PDF de referencia "antes").
--   2. Instalar la versión nueva (rpt_pdf.pkb si cambió, luego rpt_layout.pkb).
--   3. Sección 5 (PDF "despues") y sección 6 (comparación).
--
-- {{GENERATED_AT}} imprime la fecha y hora de la ejecución: en los reportes que la usan los PDF
-- difieren solo en ese texto (mismo tamaño). La sección 6 muestra cada diferencia con su
-- contexto para comprobar que no hay otras. Los datos de las consultas tampoco deben cambiar
-- entre "antes" y "despues".

-- ---------------------------------------------------------------- 1. tabla de resultados
CREATE TABLE rpt_ref (
    id        NUMBER GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    reporte   VARCHAR2(60),
    etiqueta  VARCHAR2(30),                -- 'antes' o 'despues'
    llamada   VARCHAR2(4000),
    inicio    TIMESTAMP,
    fin       TIMESTAMP,
    segundos  NUMBER,
    bytes     NUMBER,
    error     VARCHAR2(4000),
    pdf       BLOB
);

-- ---------------------------------------------------------------- 2. ejecución medida
-- p_llamada: expresión PL/SQL que devuelve el BLOB, por ejemplo rpt_fcr106.build(p_mes => '01').
CREATE OR REPLACE PROCEDURE rpt_ref_run(
    p_reporte  IN VARCHAR2,
    p_etiqueta IN VARCHAR2,
    p_llamada  IN VARCHAR2
) IS
    l_id  NUMBER;
    l_pdf BLOB;
    l_t0  PLS_INTEGER;
    l_err VARCHAR2(4000);
BEGIN
    INSERT INTO rpt_ref (reporte, etiqueta, llamada, inicio)
    VALUES (p_reporte, p_etiqueta, p_llamada, SYSTIMESTAMP)
    RETURNING id INTO l_id;
    COMMIT;
    l_t0 := DBMS_UTILITY.GET_TIME;
    EXECUTE IMMEDIATE 'BEGIN :r := ' || p_llamada || '; END;' USING OUT l_pdf;
    UPDATE rpt_ref
    SET    fin = SYSTIMESTAMP,
           segundos = (DBMS_UTILITY.GET_TIME - l_t0) / 100,
           bytes = DBMS_LOB.GETLENGTH(l_pdf),
           pdf = l_pdf
    WHERE  id = l_id;
    COMMIT;
EXCEPTION
    WHEN OTHERS THEN
        l_err := SUBSTR(SQLERRM || ' ' || DBMS_UTILITY.FORMAT_ERROR_BACKTRACE, 1, 4000);
        UPDATE rpt_ref SET fin = SYSTIMESTAMP, error = l_err WHERE id = l_id;
        COMMIT;
END rpt_ref_run;

-- ---------------------------------------------------------------- 3. primeras diferencias
-- Posición (byte) y texto alrededor de las primeras p_max diferencias entre dos PDF.
CREATE OR REPLACE FUNCTION rpt_pdf_diff(
    p_a   IN BLOB,
    p_b   IN BLOB,
    p_max IN PLS_INTEGER DEFAULT 8
) RETURN VARCHAR2 IS
    c_chunk CONSTANT PLS_INTEGER := 32000;
    l_len_a NUMBER := NVL(DBMS_LOB.GETLENGTH(p_a), 0);
    l_len_b NUMBER := NVL(DBMS_LOB.GETLENGTH(p_b), 0);
    l_pos   NUMBER := 1;
    l_at    NUMBER;
    l_found PLS_INTEGER := 0;
    l_out   VARCHAR2(32767);

    FUNCTION around(p_lob IN BLOB, p_at IN NUMBER) RETURN VARCHAR2 IS
    BEGIN
        RETURN TRANSLATE(UTL_RAW.CAST_TO_VARCHAR2(DBMS_LOB.SUBSTR(p_lob, 50, GREATEST(p_at - 25, 1))),
                         CHR(10) || CHR(13), '  ');
    END around;
BEGIN
    IF l_len_a <> l_len_b THEN
        l_out := 'Tamaños distintos: ' || l_len_a || ' y ' || l_len_b || ' bytes. ';
    END IF;
    WHILE l_pos <= LEAST(l_len_a, l_len_b) AND l_found < p_max LOOP
        l_at := UTL_RAW.COMPARE(DBMS_LOB.SUBSTR(p_a, c_chunk, l_pos), DBMS_LOB.SUBSTR(p_b, c_chunk, l_pos));
        IF l_at = 0 THEN
            l_pos := l_pos + c_chunk;
        ELSE
            l_at := l_pos + l_at - 1;
            l_found := l_found + 1;
            l_out := l_out || 'Byte ' || l_at || ': antes [' || around(p_a, l_at)
                     || '] despues [' || around(p_b, l_at) || '] ';
            l_pos := l_at + 50;                 -- la siguiente, después de esta zona
        END IF;
    END LOOP;
    RETURN SUBSTR(NVL(l_out, 'Idénticos'), 1, 3900);
END rpt_pdf_diff;

-- ---------------------------------------------------------------- 4. PDF "antes"
-- FCR208_ANUAL ya se generó con el motor actual (rpt_perf, fila 1): se copia sin repetirlo.
INSERT INTO rpt_ref (reporte, etiqueta, llamada, inicio, fin, segundos, bytes, pdf)
SELECT 'FCR208_ANUAL', 'antes', q'[rpt_fcr208_anual.build(p_ano => '2024')]',
       inicio, fin, segundos, bytes, pdf
FROM   rpt_perf
WHERE  id = 1;

COMMIT;

-- Reportes que cubren el resto del diseño (grupos con varios cierres, GROUP_BOTTOM, celdas
-- combinadas en vertical, sangrías, disparadores de grupo, columnas laterales, KEEP).
-- Se ejecutan uno tras otro en segundo plano. FCR207_A_ANUAL y FCR107_A no tienen valores por
-- omisión para todos sus parámetros: ajústelos o quítelos. Use los mismos en la sección 5.
-- FCR108_B: la versión instalada no tiene valores por omisión; se pasan los iniciales de Reports.
BEGIN
    DBMS_SCHEDULER.CREATE_JOB(
        job_name   => 'RPT_REF_ANTES',
        job_type   => 'PLSQL_BLOCK',
        job_action => q'[BEGIN
            rpt_ref_run('FCR200_A', 'antes', 'rpt_fcr200_a.build');
            rpt_ref_run('FCR106',   'antes', 'rpt_fcr106.build');
            rpt_ref_run('FCR108_B', 'antes',
                        q'~rpt_fcr108_b.build(p_ano => '2025', p_compro1 => '25558089', p_compro2 => '25570156', p_fondo => '5', p_mes => '05', p_tip_comp1 => 'B')~');
            rpt_ref_run('FCR119_A', 'antes', 'rpt_fcr119_a.build');
            rpt_ref_run('FCR107_A', 'antes', 'rpt_fcr107_a.build(p_numero1 => 1, p_numero2 => 2, p_numero3 => 3)');
            rpt_ref_run('FCR207_A_ANUAL', 'antes',
                        q'~rpt_fcr207_a_anual.build(p_ano => '2024', p_tipo1 => 3, p_tipo2 => 7, p_tipo3 => 1)~');
        END;]',
        enabled    => TRUE);
END;

-- Avance (repetir hasta que todas las filas tengan "fin"):
SELECT id, reporte, etiqueta, segundos, bytes, error FROM rpt_ref ORDER BY id;

-- ---------------------------------------------------------------- 5. PDF "despues"
-- Solo después de instalar la versión nueva del motor y comprobar que compiló:
--   SELECT name, type, line, text FROM user_errors WHERE name IN ('RPT_PDF', 'RPT_LAYOUT');
BEGIN
    DBMS_SCHEDULER.CREATE_JOB(
        job_name   => 'RPT_REF_DESPUES',
        job_type   => 'PLSQL_BLOCK',
        job_action => q'[BEGIN
            rpt_ref_run('FCR200_A', 'despues', 'rpt_fcr200_a.build');
            rpt_ref_run('FCR106',   'despues', 'rpt_fcr106.build');
            rpt_ref_run('FCR108_B', 'despues',
                        q'~rpt_fcr108_b.build(p_ano => '2025', p_compro1 => '25558089', p_compro2 => '25570156', p_fondo => '5', p_mes => '05', p_tip_comp1 => 'B')~');
            rpt_ref_run('FCR119_A', 'despues', 'rpt_fcr119_a.build');
            rpt_ref_run('FCR107_A', 'despues', 'rpt_fcr107_a.build(p_numero1 => 1, p_numero2 => 2, p_numero3 => 3)');
            rpt_ref_run('FCR207_A_ANUAL', 'despues',
                        q'~rpt_fcr207_a_anual.build(p_ano => '2024', p_tipo1 => 3, p_tipo2 => 7, p_tipo3 => 1)~');
            rpt_ref_run('FCR208_ANUAL', 'despues', q'~rpt_fcr208_anual.build(p_ano => '2024')~');
        END;]',
        enabled    => TRUE);
END;

-- ---------------------------------------------------------------- 6. comparación
-- Última ejecución de cada reporte con las dos etiquetas de "e". Para comparar otras
-- versiones del motor, cambie solo esas dos etiquetas.
WITH e AS (SELECT 'antes' AS a, 'despues' AS d FROM dual)
SELECT a.reporte,
       a.segundos AS seg_antes,
       d.segundos AS seg_despues,
       a.bytes    AS bytes_antes,
       d.bytes    AS bytes_despues,
       CASE WHEN a.pdf IS NULL OR d.pdf IS NULL THEN 'SIN PDF'
            WHEN DBMS_LOB.COMPARE(a.pdf, d.pdf) = 0 THEN 'IDENTICO'
            ELSE 'DISTINTO' END AS resultado,
       CASE WHEN a.pdf IS NOT NULL AND d.pdf IS NOT NULL AND DBMS_LOB.COMPARE(a.pdf, d.pdf) <> 0
            THEN rpt_pdf_diff(a.pdf, d.pdf) END AS diferencias,
       a.error AS error_antes,
       d.error AS error_despues
FROM   e, rpt_ref a, rpt_ref d
WHERE  d.reporte = a.reporte
AND    a.id = (SELECT MAX(x.id) FROM rpt_ref x WHERE x.reporte = a.reporte AND x.etiqueta = e.a)
AND    d.id = (SELECT MAX(x.id) FROM rpt_ref x WHERE x.reporte = d.reporte AND x.etiqueta = e.d)
ORDER  BY a.reporte;

-- ---------------------------------------------------------------- 7. todas las diferencias
-- rpt_pdf_diff muestra solo las primeras: en un reporte de muchas hojas, la fecha y hora de
-- cada hoja las agotan. Esta función recorre el PDF entero (mismo tamaño) y cuenta las
-- diferencias que NO son fecha u hora: su contexto tiene una fecha (02/12/2026, 02/DEC/2...) u
-- hora (18:07) y, cambiando cada dígito por #, queda igual en los dos PDF.
CREATE OR REPLACE FUNCTION rpt_pdf_diff_resto(p_a IN BLOB, p_b IN BLOB) RETURN VARCHAR2 IS
    c_chunk CONSTANT PLS_INTEGER := 32000;
    c_fecha CONSTANT VARCHAR2(100) := '[0-9]{2}/([0-9]{2}|[A-Z]{3})/[0-9]|[0-9]{1,2}:[0-9]{2}';
    l_len   NUMBER := NVL(DBMS_LOB.GETLENGTH(p_a), 0);
    l_pos   NUMBER := 1;
    l_at    NUMBER;
    l_total PLS_INTEGER := 0;
    l_otras PLS_INTEGER := 0;
    l_a     VARCHAR2(200);
    l_b     VARCHAR2(200);
    l_first VARCHAR2(1000);

    FUNCTION around(p_lob IN BLOB, p_at IN NUMBER) RETURN VARCHAR2 IS
    BEGIN
        RETURN TRANSLATE(UTL_RAW.CAST_TO_VARCHAR2(DBMS_LOB.SUBSTR(p_lob, 50, GREATEST(p_at - 25, 1))),
                         CHR(10) || CHR(13), '  ');
    END around;
BEGIN
    IF l_len <> NVL(DBMS_LOB.GETLENGTH(p_b), 0) THEN
        RETURN 'Tamaños distintos: compárelos por texto';
    END IF;
    WHILE l_pos <= l_len LOOP
        l_at := UTL_RAW.COMPARE(DBMS_LOB.SUBSTR(p_a, c_chunk, l_pos), DBMS_LOB.SUBSTR(p_b, c_chunk, l_pos));
        IF l_at = 0 THEN
            l_pos := l_pos + c_chunk;
        ELSE
            l_at := l_pos + l_at - 1;
            l_total := l_total + 1;
            l_a := around(p_a, l_at);
            l_b := around(p_b, l_at);
            IF NOT (REGEXP_LIKE(l_a, c_fecha)
                    AND REGEXP_REPLACE(l_a, '[0-9]', '#') = REGEXP_REPLACE(l_b, '[0-9]', '#')) THEN
                l_otras := l_otras + 1;
                IF l_first IS NULL THEN
                    l_first := ' Primera: byte ' || l_at || ' antes [' || l_a || '] despues [' || l_b || ']';
                END IF;
            END IF;
            l_pos := l_at + 50;
        END IF;
    END LOOP;
    RETURN 'Diferencias: ' || l_total || '; que no son fecha u hora: ' || l_otras || l_first;
END rpt_pdf_diff_resto;

WITH e AS (SELECT 'antes' AS a, 'despues' AS d FROM dual)
SELECT a.reporte, rpt_pdf_diff_resto(a.pdf, d.pdf) AS resto
FROM   e, rpt_ref a, rpt_ref d
WHERE  d.reporte = a.reporte
AND    a.id = (SELECT MAX(x.id) FROM rpt_ref x WHERE x.reporte = a.reporte AND x.etiqueta = e.a)
AND    d.id = (SELECT MAX(x.id) FROM rpt_ref x WHERE x.reporte = d.reporte AND x.etiqueta = e.d)
ORDER  BY a.reporte;

-- Al terminar las pruebas:
--   DROP FUNCTION rpt_pdf_diff_resto;
--   DROP FUNCTION rpt_pdf_diff;
--   DROP PROCEDURE rpt_ref_run;
--   DROP TABLE rpt_ref PURGE;
