-- Medición de la lectura por lotes y el dibujo con filas sintéticas.
-- Solo mide: no cambia RPT_LAYOUT, RPT_PDF ni los reportes.
--
-- Se ejecuta en el esquema de los reportes (APEX > SQL Workshop > SQL Commands o DataGrip), una
-- sentencia o bloque a la vez. La opción COMPLETO reutiliza la carga sintética de ../comparar_pdf.sql.
--
-- Orden:
--   0. Comprobar qué motor está instalado y que no haya jobs corriendo.
--   1. Comprobar el acceso a las estadísticas de memoria (v$mystat).
--   2. y 3. Crear la tabla de resultados y el procedimiento de medición.
--   4. Lanzar los jobs, de a uno: cada uno empieza cuando terminó el anterior.
--   5. Consultar resultados y el perfil por subprograma.
--   6. Si v$mystat no está disponible: medir la memoria desde DataGrip.

-- ---------------------------------------------------------------- 0. motor instalado
-- 5 = motor con el diseño en registros (5b26350 o posterior). Si es 0, el tiempo no sirve.
SELECT COUNT(*) AS lineas_clear_layout
FROM   user_source
WHERE  name = 'RPT_LAYOUT' AND type = 'PACKAGE BODY' AND UPPER(text) LIKE '%CLEAR_LAYOUT%';

-- 0 = main (5b26350); 3 = rama continued-header. Anótelo junto a los resultados.
SELECT COUNT(*) AS lineas_continued_header
FROM   user_source
WHERE  name = 'RPT_LAYOUT' AND type = 'PACKAGE BODY' AND UPPER(text) LIKE '%CONTINUED_HEADER%';

-- Debe salir vacío antes de lanzar un job o de instalar un package.
SELECT job_name, session_id, elapsed_time FROM user_scheduler_running_jobs;

-- ---------------------------------------------------------------- 1. acceso a memoria
-- Si alguna falla con ORA-00942, anote cuál y siga: la sección 6 da otra forma de medir.
SELECT n.name, ROUND(m.value / 1048576, 1) AS mb
FROM   v$mystat m
JOIN   v$statname n ON n.statistic# = m.statistic#
WHERE  n.name IN ('session pga memory', 'session pga memory max', 'session uga memory max');

SELECT name, value
FROM   v$parameter
WHERE  name IN ('pga_aggregate_limit', 'pga_aggregate_target', 'processes', 'sessions');

SELECT name, ROUND(value / 1048576) AS mb
FROM   v$pgastat
WHERE  name IN ('aggregate PGA target parameter', 'total PGA allocated', 'maximum PGA allocated');

-- ---------------------------------------------------------------- 2. tabla de resultados
CREATE TABLE rpt_medicion (
    id         NUMBER GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    etiqueta   VARCHAR2(60),
    prueba     VARCHAR2(30),
    filas      NUMBER,
    segundos   NUMBER,
    pga_mb     NUMBER,                -- memoria PGA de la sesión al terminar la prueba
    pga_max_mb NUMBER,                -- máximo de la sesión (cada job es una sesión nueva)
    nota       VARCHAR2(4000),
    creado     TIMESTAMP DEFAULT SYSTIMESTAMP
);

-- ---------------------------------------------------------------- 3. procedimiento de medición
-- p_prueba:
--   FILA     lee Q_1 como RPT_LAYOUT hoy: DBMS_SQL fila por fila (FETCH_ROWS + COLUMN_VALUE)
--            y arma un t_value_map por fila, igual que read_row. No guarda las filas.
--   LOTE     lo mismo con DBMS_SQL.DEFINE_ARRAY (p_lote filas por FETCH_ROWS) y el mismo
--            t_value_map por fila. FILA - LOTE = ahorro máximo de leer por lotes.
--   SOLO_SQL lectura por lotes sin armar las filas: piso del costo de la consulta.
--   GUARDAR  FILA guardando cada fila (con 18 valores más) en una
--            colección t_rows, como l_rows en data_table. Mide cuánta memoria ocupan.
--   COLUMNAS FILA guardando los mismos valores que GUARDAR, pero por columna: una lista por
--            columna con un valor por fila, sin el nombre del valor en cada fila. Después
--            arma otra vez cada fila (t_value_map) desde las columnas, como haría el dibujo.
--            Compara memoria con GUARDAR; la nota trae el tiempo de volver a armar las filas.
--   FORMULA  p_veces llamadas a la fórmula de prueba con DBMS_SQL, como eval_formula: costo de cada
--            fórmula por fila, sin la consulta.
--   COMPLETO rpt_ref_run (PDF sintético, sin perfil) y la PGA máxima de la sesión.
-- La consulta de medición se genera a partir de DUAL.
CREATE OR REPLACE FUNCTION rpt_medir_formula RETURN VARCHAR2 IS
BEGIN
    RETURN TO_CHAR(MOD(12345, 123) * 10);
END rpt_medir_formula;
/

CREATE OR REPLACE PROCEDURE rpt_medir(
    p_prueba   IN VARCHAR2,
    p_filas    IN PLS_INTEGER DEFAULT 80000,
    p_etiqueta IN VARCHAR2 DEFAULT NULL,
    p_lote     IN PLS_INTEGER DEFAULT 500,
    p_veces    IN PLS_INTEGER DEFAULT 80000
) IS
    c_sql CONSTANT VARCHAR2(32767) := q'~SELECT LEVEL AS ID,
        DATE '2024-01-01' + MOD(LEVEL, 365) AS FECHA,
        'Fila ' || TO_CHAR(LEVEL) AS TEXTO, MOD(LEVEL, 10000) / 10 AS IMPORTE
        FROM dual CONNECT BY LEVEL <= :FILAS~';
    -- Los mismos tipos que RPT_LAYOUT usa para una fila.
    TYPE t_value IS RECORD (kind VARCHAR2(1), t VARCHAR2(4000), n NUMBER, d DATE);
    TYPE t_value_map IS TABLE OF t_value INDEX BY VARCHAR2(261);
    TYPE t_rows IS TABLE OF t_value_map INDEX BY PLS_INTEGER;
    TYPE t_ntabs IS TABLE OF DBMS_SQL.NUMBER_TABLE INDEX BY PLS_INTEGER;
    TYPE t_dtabs IS TABLE OF DBMS_SQL.DATE_TABLE INDEX BY PLS_INTEGER;
    TYPE t_vtabs IS TABLE OF DBMS_SQL.VARCHAR2_TABLE INDEX BY PLS_INTEGER;
    -- COLUMNAS: un valor por fila en cada columna; las columnas van por posición.
    TYPE t_ncol IS TABLE OF NUMBER INDEX BY PLS_INTEGER;
    TYPE t_dcol IS TABLE OF DATE INDEX BY PLS_INTEGER;
    TYPE t_tcol IS TABLE OF VARCHAR2(4000) INDEX BY PLS_INTEGER;
    TYPE t_ncols IS TABLE OF t_ncol INDEX BY PLS_INTEGER;
    TYPE t_dcols IS TABLE OF t_dcol INDEX BY PLS_INTEGER;
    TYPE t_tcols IS TABLE OF t_tcol INDEX BY PLS_INTEGER;
    TYPE t_names IS TABLE OF VARCHAR2(261) INDEX BY PLS_INTEGER;
    l_cn      t_ncols;
    l_cd      t_dcols;
    l_ct      t_tcols;
    l_ncempty t_ncol;
    l_dcempty t_dcol;
    l_tcempty t_tcol;
    l_names   t_names;                                -- columnas de la consulta y calculados
    l_t1      PLS_INTEGER;
    l_cursor  INTEGER;
    l_desc    DBMS_SQL.DESC_TAB3;
    l_count   INTEGER;
    l_ignore  INTEGER;
    l_fetched INTEGER;
    l_filas   NUMBER := 0;
    l_t0      PLS_INTEGER;
    l_pga0    NUMBER;
    l_row     t_value_map;
    l_rows    t_rows;
    l_v       t_value;
    l_number  NUMBER;
    l_date    DATE;
    l_text    VARCHAR2(4000);
    l_ntabs   t_ntabs;
    l_dtabs   t_dtabs;
    l_vtabs   t_vtabs;
    l_nempty  DBMS_SQL.NUMBER_TABLE;
    l_dempty  DBMS_SQL.DATE_TABLE;
    l_vempty  DBMS_SQL.VARCHAR2_TABLE;
    l_first   PLS_INTEGER;
    l_last    PLS_INTEGER;

    -- Memoria de la sesión en MB; NULL si el usuario no puede leer v$mystat.
    FUNCTION stat(p_name IN VARCHAR2) RETURN NUMBER IS
        l NUMBER;
    BEGIN
        EXECUTE IMMEDIATE 'SELECT m.value FROM v$mystat m JOIN v$statname n '
                          || 'ON n.statistic# = m.statistic# WHERE n.name = :n'
            INTO l USING p_name;
        RETURN ROUND(l / 1048576, 1);
    EXCEPTION
        WHEN OTHERS THEN
            RETURN NULL;
    END stat;

    -- Los valores se calculan antes del INSERT: una función local no puede usarse dentro de SQL
    -- (PLS-00231).
    PROCEDURE guardar(p_nota IN VARCHAR2) IS
        l_seg     NUMBER := (DBMS_UTILITY.GET_TIME - l_t0) / 100;
        l_pga     NUMBER := stat('session pga memory');
        l_pga_max NUMBER := stat('session pga memory max');
        l_nota    VARCHAR2(4000) := SUBSTR(p_nota, 1, 4000);
    BEGIN
        INSERT INTO rpt_medicion (etiqueta, prueba, filas, segundos, pga_mb, pga_max_mb, nota)
        VALUES (p_etiqueta, p_prueba, l_filas, l_seg, l_pga, l_pga_max, l_nota);
        COMMIT;
    END guardar;

    FUNCTION es_numero(p_type IN PLS_INTEGER) RETURN BOOLEAN IS
    BEGIN
        RETURN p_type IN (2, 100, 101);
    END es_numero;

    FUNCTION es_fecha(p_type IN PLS_INTEGER) RETURN BOOLEAN IS
    BEGIN
        RETURN p_type IN (12, 180, 181, 231);
    END es_fecha;

    PROCEDURE abrir IS
    BEGIN
        l_cursor := DBMS_SQL.OPEN_CURSOR;
        DBMS_SQL.PARSE(l_cursor, c_sql, DBMS_SQL.NATIVE);
        DBMS_SQL.BIND_VARIABLE(l_cursor, ':FILAS', p_filas);
        DBMS_SQL.DESCRIBE_COLUMNS3(l_cursor, l_count, l_desc);
    END abrir;

    -- Valores sintéticos adicionales por fila para simular el costo de fórmulas y posiciones.
    PROCEDURE agregar_calculados IS
        l t_value;
    BEGIN
        l.kind := 'T';
        FOR i IN 1 .. 6 LOOP
            l.t := 'RESULTADO DE FORMULA ' || i || ' DE LA FILA ' || l_filas;
            l_row('CF_FORMULA_' || i) := l;
        END LOOP;
        FOR i IN 1 .. 12 LOOP
            l.t := 'MARCADOR ' || i || ' NOMBRE APELLIDO';
            l_row('CP_MARCADOR_' || i) := l;
        END LOOP;
    END agregar_calculados;
BEGIN
    l_t0 := DBMS_UTILITY.GET_TIME;
    l_pga0 := stat('session pga memory');

    IF p_prueba IN ('FILA', 'GUARDAR', 'COLUMNAS') THEN
        abrir;
        -- COLUMNAS: nombre de cada posición; después de las de la consulta, los 18 calculados.
        FOR i IN 1 .. l_count LOOP
            l_names(i) := UPPER(l_desc(i).col_name);
        END LOOP;
        FOR i IN 1 .. 6 LOOP
            l_names(l_count + i) := 'CF_FORMULA_' || i;
        END LOOP;
        FOR i IN 1 .. 12 LOOP
            l_names(l_count + 6 + i) := 'CP_MARCADOR_' || i;
        END LOOP;
        IF p_prueba = 'COLUMNAS' THEN
            FOR i IN 1 .. l_names.COUNT LOOP
                l_cn(i) := l_ncempty;
                l_cd(i) := l_dcempty;
                l_ct(i) := l_tcempty;
            END LOOP;
        END IF;
        FOR i IN 1 .. l_count LOOP                       -- como define_columns
            IF es_numero(l_desc(i).col_type) THEN
                DBMS_SQL.DEFINE_COLUMN(l_cursor, i, l_number);
            ELSIF es_fecha(l_desc(i).col_type) THEN
                DBMS_SQL.DEFINE_COLUMN(l_cursor, i, l_date);
            ELSE
                DBMS_SQL.DEFINE_COLUMN(l_cursor, i, l_text, 4000);
            END IF;
        END LOOP;
        l_ignore := DBMS_SQL.EXECUTE(l_cursor);
        WHILE DBMS_SQL.FETCH_ROWS(l_cursor) > 0 LOOP     -- como read_row
            l_row.DELETE;
            FOR i IN 1 .. l_count LOOP
                l_v := NULL;
                IF es_numero(l_desc(i).col_type) THEN
                    l_v.kind := 'N'; DBMS_SQL.COLUMN_VALUE(l_cursor, i, l_v.n);
                ELSIF es_fecha(l_desc(i).col_type) THEN
                    l_v.kind := 'D'; DBMS_SQL.COLUMN_VALUE(l_cursor, i, l_v.d);
                ELSE
                    l_v.kind := 'T'; DBMS_SQL.COLUMN_VALUE(l_cursor, i, l_v.t);
                END IF;
                l_row(UPPER(l_desc(i).col_name)) := l_v;
            END LOOP;
            l_filas := l_filas + 1;
            IF p_prueba = 'GUARDAR' THEN
                agregar_calculados;
                l_rows(l_filas) := l_row;
            ELSIF p_prueba = 'COLUMNAS' THEN
                agregar_calculados;                      -- la fila completa, como en GUARDAR
                FOR i IN 1 .. l_names.COUNT LOOP
                    l_v := l_row(l_names(i));
                    IF l_v.kind = 'N' THEN
                        l_cn(i)(l_filas) := l_v.n;
                    ELSIF l_v.kind = 'D' THEN
                        l_cd(i)(l_filas) := l_v.d;
                    ELSE
                        l_ct(i)(l_filas) := l_v.t;
                    END IF;
                END LOOP;
            END IF;
        END LOOP;
        DBMS_SQL.CLOSE_CURSOR(l_cursor);
        IF p_prueba = 'COLUMNAS' THEN
            -- Volver a armar cada fila desde las columnas, como lo haría el dibujo.
            l_t1 := DBMS_UTILITY.GET_TIME;
            FOR r IN 1 .. l_filas LOOP
                l_row.DELETE;
                FOR i IN 1 .. l_names.COUNT LOOP
                    l_v := NULL;
                    IF i <= l_count AND es_numero(l_desc(i).col_type) THEN
                        l_v.kind := 'N'; l_v.n := l_cn(i)(r);
                    ELSIF i <= l_count AND es_fecha(l_desc(i).col_type) THEN
                        l_v.kind := 'D'; l_v.d := l_cd(i)(r);
                    ELSE
                        l_v.kind := 'T'; l_v.t := l_ct(i)(r);
                    END IF;
                    l_row(l_names(i)) := l_v;
                END LOOP;
            END LOOP;
            l_t1 := DBMS_UTILITY.GET_TIME - l_t1;
        END IF;
        -- GUARDAR y COLUMNAS: se mide con las filas todavía en memoria.
        guardar('PGA al empezar: ' || l_pga0 || ' MB'
                || CASE WHEN p_prueba = 'COLUMNAS'
                        THEN '; volver a armar las filas: ' || l_t1 / 100 || ' s' END);
        l_rows.DELETE;
        l_cn.DELETE;
        l_cd.DELETE;
        l_ct.DELETE;

    ELSIF p_prueba IN ('LOTE', 'SOLO_SQL') THEN
        abrir;
        FOR i IN 1 .. l_count LOOP
            IF es_numero(l_desc(i).col_type) THEN
                l_ntabs(i) := l_nempty;
                DBMS_SQL.DEFINE_ARRAY(l_cursor, i, l_ntabs(i), p_lote, 1);
            ELSIF es_fecha(l_desc(i).col_type) THEN
                l_dtabs(i) := l_dempty;
                DBMS_SQL.DEFINE_ARRAY(l_cursor, i, l_dtabs(i), p_lote, 1);
            ELSE
                l_vtabs(i) := l_vempty;
                DBMS_SQL.DEFINE_ARRAY(l_cursor, i, l_vtabs(i), p_lote, 1);
            END IF;
        END LOOP;
        l_ignore := DBMS_SQL.EXECUTE(l_cursor);
        LOOP
            l_fetched := DBMS_SQL.FETCH_ROWS(l_cursor);
            EXIT WHEN l_fetched = 0;
            FOR i IN 1 .. l_count LOOP
                IF es_numero(l_desc(i).col_type) THEN
                    DBMS_SQL.COLUMN_VALUE(l_cursor, i, l_ntabs(i));
                ELSIF es_fecha(l_desc(i).col_type) THEN
                    DBMS_SQL.COLUMN_VALUE(l_cursor, i, l_dtabs(i));
                ELSE
                    DBMS_SQL.COLUMN_VALUE(l_cursor, i, l_vtabs(i));
                END IF;
            END LOOP;
            -- Filas de este lote (los índices pueden seguir creciendo entre lotes).
            IF es_numero(l_desc(1).col_type) THEN
                l_first := l_ntabs(1).FIRST; l_last := l_ntabs(1).LAST;
            ELSIF es_fecha(l_desc(1).col_type) THEN
                l_first := l_dtabs(1).FIRST; l_last := l_dtabs(1).LAST;
            ELSE
                l_first := l_vtabs(1).FIRST; l_last := l_vtabs(1).LAST;
            END IF;
            FOR r IN l_first .. l_last LOOP
                IF p_prueba = 'LOTE' THEN                -- la misma fila que arma read_row
                    l_row.DELETE;
                    FOR i IN 1 .. l_count LOOP
                        l_v := NULL;
                        IF es_numero(l_desc(i).col_type) THEN
                            l_v.kind := 'N'; l_v.n := l_ntabs(i)(r);
                        ELSIF es_fecha(l_desc(i).col_type) THEN
                            l_v.kind := 'D'; l_v.d := l_dtabs(i)(r);
                        ELSE
                            l_v.kind := 'T'; l_v.t := l_vtabs(i)(r);
                        END IF;
                        l_row(UPPER(l_desc(i).col_name)) := l_v;
                    END LOOP;
                END IF;
                l_filas := l_filas + 1;
            END LOOP;
            FOR i IN 1 .. l_count LOOP
                IF es_numero(l_desc(i).col_type) THEN
                    l_ntabs(i).DELETE;
                ELSIF es_fecha(l_desc(i).col_type) THEN
                    l_dtabs(i).DELETE;
                ELSE
                    l_vtabs(i).DELETE;
                END IF;
            END LOOP;
            EXIT WHEN l_fetched < p_lote;
        END LOOP;
        DBMS_SQL.CLOSE_CURSOR(l_cursor);
        guardar('Lote de ' || p_lote || ' filas');

    ELSIF p_prueba = 'FORMULA' THEN
        -- Valores que lee la fórmula con rpt_layout.txt (fuera de render quedan en g_ctx).
        rpt_layout.set_txt('COD_ADM', NULL);
        rpt_layout.set_txt('ORD_ING', '12345');
        rpt_layout.set_txt('ORD_EGR', NULL);
        l_cursor := DBMS_SQL.OPEN_CURSOR;
        DBMS_SQL.PARSE(l_cursor, 'BEGIN :r := rpt_medir_formula(); END;', DBMS_SQL.NATIVE);
        FOR k IN 1 .. p_veces LOOP                       -- como eval_formula
            DBMS_APPLICATION_INFO.SET_CLIENT_INFO(SUBSTR('RPT_MEDIR formula ' || k, 1, 64));
            DBMS_SQL.BIND_VARIABLE(l_cursor, ':r', l_text, 4000);
            l_ignore := DBMS_SQL.EXECUTE(l_cursor);
            DBMS_SQL.VARIABLE_VALUE(l_cursor, ':r', l_text);
            l_filas := l_filas + 1;
        END LOOP;
        DBMS_SQL.CLOSE_CURSOR(l_cursor);
        guardar('Llamadas a la fórmula de prueba; resultado: ' || l_text);

    ELSIF p_prueba = 'COMPLETO' THEN
        rpt_ref_run('SINTETICO', NVL(p_etiqueta, 'lectura'), 'rpt_ref_sample(' || TO_CHAR(p_filas, 'FM9999999990') || ')');
        guardar('Render de la carga sintética. El detalle y los errores quedan en RPT_REF.');

    ELSE
        RAISE_APPLICATION_ERROR(-20900, 'rpt_medir: prueba desconocida ' || p_prueba);
    END IF;
EXCEPTION
    WHEN OTHERS THEN
        IF l_cursor IS NOT NULL AND DBMS_SQL.IS_OPEN(l_cursor) THEN
            DBMS_SQL.CLOSE_CURSOR(l_cursor);
        END IF;
        guardar('ERROR: ' || SQLERRM || ' ' || DBMS_UTILITY.FORMAT_ERROR_BACKTRACE);
END rpt_medir;

SELECT line, position, text FROM user_errors WHERE name = 'RPT_MEDIR' ORDER BY sequence;

-- ---------------------------------------------------------------- 4. mediciones
-- Ejecute los bloques de a uno y mantenga el mismo número de filas para comparar.
-- COMPLETO requiere RPT_REF, RPT_REF_RUN y RPT_REF_SAMPLE de ../comparar_pdf.sql.
BEGIN
    rpt_medir('FILA', p_etiqueta => 'lectura por fila');
    rpt_medir('LOTE', p_etiqueta => 'lectura por lotes');
    rpt_medir('SOLO_SQL', p_etiqueta => 'solo consulta');
END;
/

BEGIN
    rpt_medir('GUARDAR', p_etiqueta => 'guardar por fila');
    rpt_medir('COLUMNAS', p_etiqueta => 'guardar por columna');
    rpt_medir('FORMULA', p_etiqueta => 'costo de formula');
END;
/

BEGIN
    rpt_medir('COMPLETO', p_etiqueta => 'render completo');
END;
/

SELECT * FROM rpt_medicion ORDER BY id;
SELECT id, etiqueta, segundos, bytes, error FROM rpt_ref WHERE reporte = 'SINTETICO' ORDER BY id;
