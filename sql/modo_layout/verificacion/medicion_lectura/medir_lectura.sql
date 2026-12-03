-- Medición para evaluar la lectura por lotes y el dibujo sin guardar todas las filas (FCR208_ANUAL).
-- Solo mide: no cambia RPT_LAYOUT, RPT_PDF ni los reportes.
--
-- Se ejecuta en el esquema de los reportes (APEX > SQL Workshop > SQL Commands o DataGrip), una
-- sentencia o bloque a la vez. Reutiliza rpt_perf / rpt_perf_run (DBMS_PROFILER).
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
--   GUARDAR  FILA guardando cada fila (con 18 valores más, como las 6 fórmulas y los 12
--            marcadores de posición que RPT_LAYOUT agrega a cada fila de FCR208) en una
--            colección t_rows, como l_rows en data_table. Mide cuánta memoria ocupan.
--   COLUMNAS FILA guardando los mismos valores que GUARDAR, pero por columna: una lista por
--            columna con un valor por fila, sin el nombre del valor en cada fila. Después
--            arma otra vez cada fila (t_value_map) desde las columnas, como haría el dibujo.
--            Compara memoria con GUARDAR; la nota trae el tiempo de volver a armar las filas.
--   FORMULA  p_veces llamadas a CF_COD_ADM con DBMS_SQL, como eval_formula: costo de cada
--            fórmula por fila, sin la consulta.
--   COMPLETO rpt_perf_run (FCR208 completo, sin perfil) y la PGA máxima de la sesión.
-- La consulta es la Q_1 de proyectos/FCR208_ANUAL/generado/layout.json.
CREATE OR REPLACE PROCEDURE rpt_medir(
    p_prueba   IN VARCHAR2,
    p_ano      IN VARCHAR2 DEFAULT '2024',
    p_etiqueta IN VARCHAR2 DEFAULT NULL,
    p_lote     IN PLS_INTEGER DEFAULT 500,
    p_veces    IN PLS_INTEGER DEFAULT 78640          -- 2 fórmulas por fila x 39.320 filas
) IS
    c_sql CONSTANT VARCHAR2(32767) := q'~SELECT   A.TIP_FON,  A.TIP_COM, A.NRO_COM,
                TO_DATE(A.DIA_CON||A.MES_CON||A.ANO_CON,'DDMMYYYY')FEC_COM,
                A.MES_CON,
                (SELECT NOM_MES FROM MESES WHERE NUM_MES=A.MES_CON) MES,
                DES_COM, A.ANO_CON, A.DIA_CON,
                B.NRO_SEC, B.CTA_CON,
                B.COD_ADM, B.NOMBRE, B.NRO_CHE, B.ORD_ING, B.ORD_EGR,
                B.TIP_DOC, B.NRO_DOC, B.IMP_CAR, B.IMP_ABO, B.CONC
FROM    PDESCOM A,
            FINGCONA_2013 B
WHERE A.TIP_FON='5'
            AND A.ANO_CON=:ANO
            AND A.TIP_FON=B.TIP_FON
            AND A.TIP_COM=B.TIP_COM
            AND A.NRO_COM=B.NRO_COM
            AND A.FLA_AJU IS NULL
ORDER BY 5, 6, 4, 3, 2, 7, 5, 6, A.ANO_CON, A.MES_CON, A.DIA_CON, A.TIP_COM, B.NRO_SEC~';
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
        DBMS_SQL.BIND_VARIABLE(l_cursor, ':ANO', p_ano, 4000);
        DBMS_SQL.DESCRIBE_COLUMNS3(l_cursor, l_count, l_desc);
    END abrir;

    -- Valores que RPT_LAYOUT agrega a cada fila de FCR208: 6 fórmulas y 12 marcadores.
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
        DBMS_SQL.PARSE(l_cursor, 'BEGIN :r := rpt_fcr208_anual.cf_cod_admformula; END;', DBMS_SQL.NATIVE);
        FOR k IN 1 .. p_veces LOOP                       -- como eval_formula
            DBMS_APPLICATION_INFO.SET_CLIENT_INFO(SUBSTR('RPT_MEDIR formula ' || k, 1, 64));
            DBMS_SQL.BIND_VARIABLE(l_cursor, ':r', l_text, 4000);
            l_ignore := DBMS_SQL.EXECUTE(l_cursor);
            DBMS_SQL.VARIABLE_VALUE(l_cursor, ':r', l_text);
            l_filas := l_filas + 1;
        END LOOP;
        DBMS_SQL.CLOSE_CURSOR(l_cursor);
        guardar('Llamadas a CF_COD_ADM; resultado: ' || l_text);

    ELSIF p_prueba = 'COMPLETO' THEN
        rpt_perf_run(NVL(p_etiqueta, 'medicion pga'), p_ano);
        guardar('FCR208 completo con rpt_perf_run; el tiempo exacto queda en rpt_perf');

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

-- ---------------------------------------------------------------- 4. jobs (de a uno)
-- 4a. Lectura y fórmulas, en una sola sesión (unos minutos).
BEGIN
    DBMS_SCHEDULER.CREATE_JOB(
        job_name   => 'RPT_MED_LECTURA',
        job_type   => 'PLSQL_BLOCK',
        job_action => q'[BEGIN
            rpt_medir('SOLO_SQL', '2024', 'lectura');
            rpt_medir('FILA',     '2024', 'lectura');
            rpt_medir('LOTE',     '2024', 'lectura');
            rpt_medir('FORMULA',  '2024', 'lectura');
        END;]',
        enabled    => TRUE);
END;

-- 4b. Memoria de las filas guardadas (sesión propia).
BEGIN
    DBMS_SCHEDULER.CREATE_JOB(
        job_name   => 'RPT_MED_GUARDAR',
        job_type   => 'PLSQL_BLOCK',
        job_action => q'[BEGIN rpt_medir('GUARDAR', '2024', 'memoria'); END;]',
        enabled    => TRUE);
END;

-- 4c. FCR208 completo sin perfil: tiempo real y PGA máxima (unos 5 minutos).
BEGIN
    DBMS_SCHEDULER.CREATE_JOB(
        job_name   => 'RPT_MED_COMPLETO',
        job_type   => 'PLSQL_BLOCK',
        job_action => q'[BEGIN rpt_medir('COMPLETO', '2024', 'motor registros'); END;]',
        enabled    => TRUE);
END;

-- 4d. FCR208 completo con DBMS_PROFILER (unos 7 minutos).
BEGIN
    DBMS_SCHEDULER.CREATE_JOB(
        job_name   => 'RPT_MED_PERFIL',
        job_type   => 'PLSQL_BLOCK',
        job_action => q'[BEGIN rpt_perf_run('perfil motor registros', '2024', 'P'); END;]',
        enabled    => TRUE);
END;

-- ---------------------------------------------------------------- 5. resultados
SELECT id, etiqueta, prueba, filas, segundos, pga_mb, pga_max_mb, nota FROM rpt_medicion ORDER BY id;

SELECT id, etiqueta, modo, segundos, bytes, hprof_runid, error FROM rpt_perf ORDER BY id;

-- Tiempo total del perfil y cuánto quedó en código propio. El resto (sin atribuir) es tiempo
-- dentro de SYS: DBMS_SQL (consulta y FETCH), DBMS_LOB, UTL_RAW, JSON.
SELECT p.segundos AS total,
       ROUND(SUM(d.total_time) / 1e9, 1) AS en_codigo_propio,
       ROUND(p.segundos - SUM(d.total_time) / 1e9, 1) AS sin_atribuir
FROM   rpt_perf p
JOIN   plsql_profiler_data d ON d.runid = p.hprof_runid
WHERE  p.id = (SELECT MAX(id) FROM rpt_perf WHERE hprof_runid IS NOT NULL)
GROUP  BY p.segundos;

-- Tiempo por subprograma (incluye los internos de data_table) y su parte: lectura o dibujo.
-- Cada línea se asigna al subprograma más interno que la contiene, según user_source.
WITH src AS (
    SELECT name, line, text
    FROM   user_source
    WHERE  type = 'PACKAGE BODY' AND name IN ('RPT_LAYOUT', 'RPT_PDF', 'RPT_FCR208_ANUAL')
), starts AS (
    SELECT name, line AS ini,
           UPPER(REGEXP_SUBSTR(text, '^\s*(PROCEDURE|FUNCTION)\s+(\w+)', 1, 1, 'i', 2)) AS sub
    FROM   src
    WHERE  REGEXP_LIKE(text, '^\s*(PROCEDURE|FUNCTION)\s+\w+', 'i')
    AND    NOT REGEXP_LIKE(text, ';\s*$')
), ranges AS (
    SELECT s.name, s.sub, s.ini,
           (SELECT MIN(e.line) FROM src e
            WHERE  e.name = s.name AND e.line > s.ini
            AND    REGEXP_LIKE(e.text, '^\s*END\s+' || s.sub || '\s*;', 'i')) AS fin
    FROM   starts s
), loop_ini AS (                      -- bucle de lectura de data_table: FETCH_ROWS .. CLOSE_CURSOR
    SELECT MIN(s.line) AS a
    FROM   src s, ranges r
    WHERE  r.name = 'RPT_LAYOUT' AND r.sub = 'DATA_TABLE'
    AND    s.name = 'RPT_LAYOUT' AND s.line BETWEEN r.ini AND r.fin
    AND    s.text LIKE '%WHILE DBMS_SQL.FETCH_ROWS(l_cursor) > 0 LOOP%'
), loop_dt AS (
    SELECT li.a,
           (SELECT MIN(c.line) FROM src c
            WHERE  c.name = 'RPT_LAYOUT' AND c.line > li.a
            AND    c.text LIKE '%DBMS_SQL.CLOSE_CURSOR(l_cursor);%') AS b
    FROM   loop_ini li
), prof AS (
    SELECT u.unit_name AS name, d.line#, d.total_occur, d.total_time
    FROM   plsql_profiler_units u
    JOIN   plsql_profiler_data d ON d.runid = u.runid AND d.unit_number = u.unit_number
    WHERE  u.runid = (SELECT MAX(hprof_runid) FROM rpt_perf)
    AND    u.unit_type = 'PACKAGE BODY'
), owned AS (
    SELECT p.name, p.line#, p.total_occur, p.total_time,
           (SELECT MAX(r.sub) KEEP (DENSE_RANK FIRST ORDER BY r.fin - r.ini)
            FROM   ranges r
            WHERE  r.name = p.name AND p.line# BETWEEN r.ini AND r.fin) AS sub
    FROM   prof p
), parted AS (
    SELECT o.name, o.sub, o.total_occur, o.total_time,
           CASE
               WHEN o.name = 'RPT_PDF' THEN 'dibujo'
               WHEN o.name <> 'RPT_LAYOUT' THEN 'lectura (fórmulas)'
               WHEN o.sub = 'DATA_TABLE' AND o.line# BETWEEN l.a AND l.b THEN 'lectura (bucle de data_table)'
               WHEN o.sub IN ('OPEN_QUERY', 'DEFINE_COLUMNS', 'NULL_DEFAULT', 'READ_ROW', 'QUERY_LIST',
                              'REMEMBER', 'ON_ROW', 'MATCHES', 'MATCHES_LINK', 'MATCHES_RDF_ROW',
                              'LOAD_SCALAR_QUERY', 'QUERY_ROW', 'FORGET_QUERY', 'SCOPE_WALK', 'IN_SCOPE',
                              'SCOPE_COLS', 'CURRENT_KEY', 'EVAL_FORMULA', 'ACCUMULATE', 'ACCUMULATED',
                              'BUILD_SCOPED', 'SUMMARY', 'NUM', 'TXT', 'DAT', 'SET_NUM', 'SET_TXT',
                              'SET_DAT', 'ADD_TOTAL', 'ADVANCE_RUNNING', 'TAKE_ROW', 'VISIBLE_ROW',
                              'CACHE_QUERY_ROWS') THEN 'lectura'
               WHEN o.sub IN ('VALUE_OF', 'HAS_KEY', 'INHERIT_LINKS', 'END_LINKS', 'GROUP_KEY', 'AS_NUMBER',
                              'AS_TEXT', 'AS_DATE', 'VALUE_IS_NULL', 'COMPARE', 'TEXT_VALUE', 'PROGRESS',
                              'IS_COMPUTED', 'IS_ROW_FORMULA') THEN 'ambas'
               WHEN o.sub IN ('TO_KEYS', 'TO_NUMS', 'SIDE', 'LOAD_SIDE', 'LOAD_PARA', 'LOAD_CELL', 'LOAD_ROW',
                              'LOAD_ROWS', 'LOAD_FOOTER', 'LOAD_TABLE', 'LOAD_BLOCK', 'LOAD_BLOCKS',
                              'CLEAR_LAYOUT', 'RENDER') THEN 'preparación'
               ELSE 'dibujo'
           END AS parte
    FROM   owned o CROSS JOIN loop_dt l
)
SELECT name AS unidad, NVL(sub, '(sin subprograma)') AS subprograma, parte,
       ROUND(SUM(total_time) / 1e9, 2) AS seg, SUM(total_occur) AS veces
FROM   parted
GROUP  BY name, sub, parte
ORDER  BY seg DESC;

-- El mismo perfil sumado por parte.
-- (Repita la consulta anterior cambiando la última SELECT por:
--  SELECT parte, ROUND(SUM(total_time) / 1e9, 1) AS seg FROM parted GROUP BY parte ORDER BY seg DESC;)

-- Las 40 líneas más caras del perfil, con su texto.
SELECT * FROM (
    SELECT u.unit_name, d.line#, d.total_occur AS veces, ROUND(d.total_time / 1e9, 2) AS seg,
           TRIM(s.text) AS texto
    FROM   plsql_profiler_units u
    JOIN   plsql_profiler_data d ON d.runid = u.runid AND d.unit_number = u.unit_number
    LEFT JOIN user_source s ON s.name = u.unit_name AND s.type = u.unit_type AND s.line = d.line#
    WHERE  u.runid = (SELECT MAX(hprof_runid) FROM rpt_perf)
    ORDER  BY d.total_time DESC
) WHERE ROWNUM <= 40;

-- ---------------------------------------------------------------- 6. memoria sin v$mystat en jobs
-- Si pga_mb sale vacío en rpt_medicion pero la sección 1 funcionó, el permiso llega por un rol
-- (los procedimientos no lo usan). Mida en APEX SQL Commands con un solo bloque anónimo: cada
-- ejecución puede caer en otra sesión del pool, así que la prueba y la lectura van juntas.
-- "max antes" debe salir bajo (20-50 MB); si sale alto, APEX repitió una sesión ya usada:
-- vuelva a ejecutarlo. El máximo solo sube: mida primero lo que ocupa menos.
-- Resultado del 2026-12-03 (FCR208 2024): antes 19,4; FILA 38,7; GUARDAR 1295,2;
-- FCR208 completo (rpt_perf_run) 1296,8 MB.
DECLARE
    l_antes NUMBER;
    l_fila  NUMBER;
    FUNCTION pga_max RETURN NUMBER IS
        l NUMBER;
    BEGIN
        EXECUTE IMMEDIATE q'[
            SELECT ROUND(m.value / 1048576, 1)
            FROM   v$mystat m JOIN v$statname n ON n.statistic# = m.statistic#
            WHERE  n.name = 'session pga memory max']' INTO l;
        RETURN l;
    END pga_max;
BEGIN
    l_antes := pga_max;
    rpt_medir('FILA', '2024', 'memoria apex');        -- lee sin guardar
    l_fila := pga_max;
    rpt_medir('COLUMNAS', '2024', 'memoria apex');    -- cambie por GUARDAR para la forma actual
    DBMS_OUTPUT.PUT_LINE('max antes = ' || l_antes || ' MB');
    DBMS_OUTPUT.PUT_LINE('max FILA  = ' || l_fila  || ' MB');
    DBMS_OUTPUT.PUT_LINE('max final = ' || pga_max || ' MB');
END;

-- FCR208 completo, en el mismo bloque (unos 5 minutos; APEX puede cortarlo por tiempo):
--   DECLARE l_mb NUMBER; BEGIN rpt_perf_run('pga apex', '2024');
--   EXECUTE IMMEDIATE q'[SELECT ROUND(m.value / 1048576, 1) FROM v$mystat m JOIN v$statname n
--   ON n.statistic# = m.statistic# WHERE n.name = 'session pga memory max']' INTO l_mb;
--   DBMS_OUTPUT.PUT_LINE('pga_max_mb = ' || l_mb); END;
-- Si v$mystat tampoco se puede leer en APEX, pida al DBA solo lectura sobre V_$MYSTAT y
-- V_$STATNAME, o la PGA máxima de la sesión del job mientras corre (v$process.pga_max_mem).

-- Al terminar:
--   DROP PROCEDURE rpt_medir;
--   DROP TABLE rpt_medicion PURGE;
