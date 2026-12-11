CREATE OR REPLACE PACKAGE BODY rpt_layout AS
    -- El estado de este package se comparte durante un render. Las rutinas privadas de
    -- consultas, fórmulas y dibujo conservan aquí la fila actual y el diseño cargado.

    c_nls      CONSTANT VARCHAR2(40) := 'NLS_NUMERIC_CHARACTERS=''.,''';
    c_pt_to_mm CONSTANT NUMBER := 25.4 / 72;
    -- Margen (mm) para dibujar sin recortar un texto que entra completo en su celda.
    c_clip_margin CONSTANT NUMBER := 0.000001;
    -- Sufijo del conteo de valores no nulos de una columna de 'sm' ({{AVG:}} y {{COUNT:}}),
    -- guardado junto a su suma en g_sums y en los subtotales por grupo.
    c_cnt      CONSTANT VARCHAR2(2) := CHR(1) || 'N';
    -- Marca de fila fantasma ({{SHOW_EMPTY}}): fila padre sin filas en la consulta del detalle.
    c_ph       CONSTANT VARCHAR2(3) := CHR(1) || 'PH';

    TYPE t_value IS RECORD (
        kind VARCHAR2(1),
        t    VARCHAR2(4000),
        n    NUMBER,
        d    DATE
    );
    TYPE t_value_map IS TABLE OF t_value INDEX BY VARCHAR2(261);
    TYPE t_formula_rows IS TABLE OF t_value_map INDEX BY VARCHAR2(128);
    TYPE t_flag_map  IS TABLE OF BOOLEAN INDEX BY VARCHAR2(128);
    TYPE t_name_map  IS TABLE OF VARCHAR2(128) INDEX BY VARCHAR2(128);
    TYPE t_rows      IS TABLE OF t_value_map INDEX BY PLS_INTEGER;     -- filas leídas de una tabla de datos
    TYPE t_row_flags IS TABLE OF BOOLEAN INDEX BY PLS_INTEGER;
    TYPE t_heights   IS TABLE OF NUMBER INDEX BY PLS_INTEGER;
    TYPE t_num_map   IS TABLE OF NUMBER INDEX BY VARCHAR2(4000);       -- subtotales por grupo
    TYPE t_keys      IS TABLE OF VARCHAR2(4000) INDEX BY PLS_INTEGER;
    TYPE t_text_map  IS TABLE OF VARCHAR2(4000) INDEX BY VARCHAR2(128);
    -- Columnas de un grupo (claves 'g' del layout o 'rk' de un acumulado), desde 0.
    -- ok FALSE equivale al arreglo JSON ausente (NULL).
    TYPE r_keys IS RECORD (ok BOOLEAN, k t_keys);
    TYPE t_big_map   IS TABLE OF t_value INDEX BY VARCHAR2(4300);         -- total + fila padre
    TYPE t_big_flags IS TABLE OF BOOLEAN INDEX BY VARCHAR2(4300);
    TYPE t_query_rows IS TABLE OF t_rows INDEX BY VARCHAR2(128);       -- filas de una consulta en memoria
    TYPE t_acc_state IS RECORD (total NUMBER, rows PLS_INTEGER, result t_value);
    TYPE t_acc_map   IS TABLE OF t_acc_state INDEX BY VARCHAR2(4300);   -- total + fila del grupo
    TYPE t_pos_map   IS TABLE OF PLS_INTEGER INDEX BY VARCHAR2(128);    -- consulta -> posición de su fila
    -- Filas guardadas de una tabla de datos, por columna. Un t_value_map por fila repite el
    -- nombre de cada valor en cada fila: un reporte de 80.000 filas ocupaba 1,3 GB de PGA. Por
    -- columna, cada fila guarda solo sus valores; row_at vuelve a armar la fila idéntica.
    -- Cada campo no nulo del valor (n, d, t) va en su lista. 'x' guarda el tipo solo cuando
    -- difiere del de la columna o cuando el valor no tiene campos (existe, pero es nulo);
    -- '-' representa un tipo nulo. Sin ningún elemento, la fila no tiene esa columna.
    TYPE t_num_col   IS TABLE OF NUMBER INDEX BY PLS_INTEGER;
    TYPE t_date_col  IS TABLE OF DATE INDEX BY PLS_INTEGER;
    TYPE t_text_col  IS TABLE OF VARCHAR2(4000) INDEX BY PLS_INTEGER;
    TYPE t_kind_col  IS TABLE OF VARCHAR2(1) INDEX BY PLS_INTEGER;
    TYPE t_num_cols  IS TABLE OF t_num_col INDEX BY PLS_INTEGER;
    TYPE t_date_cols IS TABLE OF t_date_col INDEX BY PLS_INTEGER;
    TYPE t_text_cols IS TABLE OF t_text_col INDEX BY PLS_INTEGER;
    TYPE t_kind_cols IS TABLE OF t_kind_col INDEX BY PLS_INTEGER;
    TYPE t_col_pos   IS TABLE OF PLS_INTEGER INDEX BY VARCHAR2(261);
    TYPE t_col_names IS TABLE OF VARCHAR2(261) INDEX BY PLS_INTEGER;
    TYPE r_store IS RECORD (
        pos   t_col_pos,          -- nombre del valor -> columna (desde 1)
        names t_col_names,        -- columna -> nombre del valor
        kinds t_kind_col,         -- columna -> tipo de su primer valor
        n     t_num_cols,         -- columna -> fila -> campo n
        d     t_date_cols,
        t     t_text_cols,
        x     t_kind_cols         -- columna -> fila -> tipo, solo si hace falta (ver arriba)
    );
    -- Total acumulado fila a fila (numeración y acumulados de Reports).
    TYPE t_acc IS RECORD (
        name   VARCHAR2(128),
        source VARCHAR2(128),
        fn     VARCHAR2(30),
        keys   r_keys,           -- columnas del grupo que lo vuelve a cero (vacío: nunca)
        each   BOOLEAN,          -- vuelve a cero en cada fila
        prev   VARCHAR2(4000),
        total  NUMBER,
        rows   PLS_INTEGER,
        result t_value
    );
    TYPE t_accs IS TABLE OF t_acc INDEX BY PLS_INTEGER;

    -- Diseño en memoria. Rendimiento: el layout JSON se lee una vez por render y queda en
    -- estos registros con índices numéricos (colecciones desde 0, como los arreglos JSON).
    -- Medir y dibujar una fila ya no llama a JSON_OBJECT_T / JSON_ARRAY_T: cada llamada cuesta
    -- microsegundos y una tabla de miles de filas hacía cientos de millones.
    TYPE t_list IS TABLE OF PLS_INTEGER INDEX BY PLS_INTEGER;     -- índices de filas o bloques
    TYPE t_nums IS TABLE OF NUMBER INDEX BY PLS_INTEGER;
    TYPE r_run IS RECORD (                     -- texto o imagen en línea ('ln' de un párrafo)
        t VARCHAR2(32767), f NUMBER, s NUMBER, c VARCHAR2(4000), u BOOLEAN, x BOOLEAN,
        img VARCHAR2(4000), iw NUMBER, ih NUMBER);
    TYPE r_line IS RECORD (ini PLS_INTEGER, cnt PLS_INTEGER);       -- g_runs(ini .. ini + cnt - 1)
    TYPE r_picture IS RECORD (
        img VARCHAR2(4000), w NUMBER, h NUMBER, z VARCHAR2(1),
        hr VARCHAR2(1), vr VARCHAR2(1), hx NUMBER, vy NUMBER,
        ha VARCHAR2(1), va VARCHAR2(1));
    TYPE r_para IS RECORD (
        al VARCHAR2(4000), bf NUMBER, af NUMBER, es NUMBER, li NUMBER, ri NUMBER, fi NUMBER,
        ini PLS_INTEGER, cnt PLS_INTEGER,                            -- g_lines(ini ..)
        im_ini PLS_INTEGER, im_cnt PLS_INTEGER,                        -- imágenes flotantes
        si VARCHAR2(4000));                     -- {{SHOW_IF_NONZERO}} del párrafo: CONSULTA.COLUMNA separadas por comas
    TYPE r_side IS RECORD (ok BOOLEAN, w NUMBER, c VARCHAR2(4000), st VARCHAR2(4000));
    TYPE r_cell IS RECORD (
        c NUMBER, sp NUMBER, fl BOOLEAN, flc VARCHAR2(4000), va VARCHAR2(4000), clip BOOLEAN,
        rs BOOLEAN, rsn NUMBER, b BOOLEAN, bt r_side, bb r_side, bl r_side, br r_side,
        ini PLS_INTEGER, cnt PLS_INTEGER);                           -- párrafos: g_paras(ini ..)
    TYPE r_trow IS RECORD (                    -- fila de una tabla del diseño
        h NUMBER, hr VARCHAR2(4000), kr BOOLEAN, krn NUMBER, hg BOOLEAN, g r_keys,
        gh BOOLEAN, gr BOOLEAN, ho BOOLEAN, hrep BOOLEAN, hx BOOLEAN, se BOOLEAN, sen VARCHAR2(4000),
        ini PLS_INTEGER, cnt PLS_INTEGER);                           -- celdas: g_cells(ini ..)
    TYPE r_footer IS RECORD (                  -- cierre de grupo; tb y bb son tablas
        g r_keys, nb BOOLEAN, hx BOOLEAN, rs t_list, bl BOOLEAN, bln PLS_INTEGER,
        tb PLS_INTEGER, bb PLS_INTEGER);
    TYPE r_table IS RECORD (
        x NUMBER, w t_nums, pd t_nums, q VARCHAR2(4000), rs t_list, hd t_list, ft t_list,
        bd PLS_INTEGER, sm t_keys, he BOOLEAN, hs BOOLEAN, vb BOOLEAN, vg BOOLEAN, vh BOOLEAN,
        vis JSON_ARRAY_T, gt JSON_ARRAY_T,     -- reglas poco frecuentes: siguen en JSON
        gf PLS_INTEGER, hgfs BOOLEAN, gfs t_list);
    TYPE r_block IS RECORD (
        k VARCHAR2(4000), skip BOOLEAN, kg BOOLEAN, kgn NUMBER, side BOOLEAN,
        s_start BOOLEAN, s_end BOOLEAN, s_lane NUMBER, s_id VARCHAR2(4000), s_after VARCHAR2(4000),
        s_x NUMBER, s_width NUMBER, s_before NUMBER, s_tail NUMBER,
        para PLS_INTEGER, tbl PLS_INTEGER);
    TYPE t_runs    IS TABLE OF r_run    INDEX BY PLS_INTEGER;
    TYPE t_pictures IS TABLE OF r_picture INDEX BY PLS_INTEGER;
    TYPE t_lines   IS TABLE OF r_line   INDEX BY PLS_INTEGER;
    TYPE t_paras   IS TABLE OF r_para   INDEX BY PLS_INTEGER;
    TYPE t_cells   IS TABLE OF r_cell   INDEX BY PLS_INTEGER;
    TYPE t_trows   IS TABLE OF r_trow   INDEX BY PLS_INTEGER;
    TYPE t_footers IS TABLE OF r_footer INDEX BY PLS_INTEGER;
    TYPE t_tables  IS TABLE OF r_table  INDEX BY PLS_INTEGER;
    TYPE t_blocks  IS TABLE OF r_block  INDEX BY PLS_INTEGER;
    TYPE t_blists  IS TABLE OF t_list   INDEX BY PLS_INTEGER;      -- listas de bloques
    g_runs    t_runs;
    g_pictures t_pictures;
    g_lines   t_lines;
    g_paras   t_paras;
    g_cells   t_cells;
    g_trows   t_trows;
    g_footers t_footers;
    g_tables  t_tables;
    g_blocks  t_blocks;
    g_blists  t_blists;
    TYPE t_image_ids IS TABLE OF PLS_INTEGER INDEX BY VARCHAR2(255);
    g_image_ids t_image_ids;       -- cada archivo estático se registra una vez por PDF
    g_page_w NUMBER;
    g_page_h NUMBER;
    g_margin_top NUMBER;
    g_margin_bottom NUMBER;
    -- Celdas que mide o dibuja table_row.
    c_row_all   CONSTANT PLS_INTEGER := 0;     -- todas las de la fila
    c_row_plain CONSTANT PLS_INTEGER := 1;     -- sin las de combinación vertical (van aparte)
    c_row_cell  CONSTANT PLS_INTEGER := 2;     -- una sola celda, con alto automático

    g_queries  JSON_OBJECT_T;
    g_values   JSON_OBJECT_T;
    g_binds    t_binds;
    g_scalars  t_value_map;      -- "CONSULTA.COLUMNA", parámetros y constantes
    g_loaded   t_flag_map;       -- consultas escalares ya leídas
    g_empty    t_flag_map;       -- consultas escalares sin filas: sus fórmulas no se calculan
    g_row      t_value_map;      -- fila actual de una tabla de datos
    g_sums     t_value_map;      -- totales de la tabla de datos actual
    -- Código convertido de Oracle Reports (p_model).
    g_package   VARCHAR2(130);
    g_formulas  JSON_OBJECT_T;
    g_holders   JSON_OBJECT_T;
    g_summaries JSON_OBJECT_T;
    g_ctx       t_value_map;     -- último valor de cada columna, fórmula y marcador de posición
    g_fresh     t_flag_map;      -- fórmulas ya calculadas para la fila actual de su consulta
    g_formula_rows t_formula_rows; -- claves del grupo para el que se calculó cada fórmula
    g_formula_calls PLS_INTEGER := 0;
    g_busy      t_flag_map;      -- fórmulas en cálculo (corta referencias circulares)
    -- Rendimiento: cada fórmula se prepara una vez por reporte (DBMS_SQL) y se reutiliza en
    -- cada fila, en vez de un EXECUTE IMMEDIATE que vuelve a analizarse en cada llamada.
    TYPE t_cursor_map IS TABLE OF INTEGER INDEX BY VARCHAR2(128);
    g_fcursors  t_cursor_map;
    g_sumcache  t_big_map;       -- totales sin Data Link (o por fila padre heredada), una vez
    g_owner     t_name_map;      -- columna de Reports -> consulta
    -- Fila padre heredada por Data Links desde la fila de detalle que se imprime.
    g_link_sig  t_text_map;      -- consulta padre -> claves heredadas (COL=valor...)
    g_link_read t_text_map;      -- consulta padre -> claves de la fila ya leída
    g_link_keys t_value_map;     -- CONSULTA || CHR(2) || COLUMNA -> valor heredado
    g_keysets   t_big_flags;     -- claves de filas padre existentes (ámbito de totales)
    g_qrows     t_query_rows;    -- filas padre leídas una vez (herencia por Data Links)
    g_qcached   t_flag_map;      -- consultas cuyas filas ya están en g_qrows
    g_sumbuilt  t_flag_map;      -- consultas cuyos totales con ámbito ya se calcularon
    g_sumcols   t_text_map;      -- total -> columnas del grupo donde vuelve a cero
    g_sumaccs   t_acc_map;       -- total || CHR(3) || claves del grupo -> acumulado
    g_scalar_sig t_text_map;     -- consulta escalar con Data Links -> valores del padre ya leídos
    g_nulls     JSON_OBJECT_T;   -- «Valor si es nulo» de Reports: columna/total -> texto
    g_link_pos  t_pos_map;       -- consulta padre -> posición (en su SQL) de la fila heredada
    g_page     PLS_INTEGER := 1;
    g_pages    PLS_INTEGER := 1;
    g_now      DATE;
    g_top      NUMBER;
    g_limit    NUMBER;
    g_left     NUMBER;
    g_width    NUMBER;
    g_y        NUMBER;
    -- Mientras se dibuja el cierre de un grupo: si salta de página, la hoja nueva repite solo los
    -- títulos {{GROUP_REPEAT}} del grupo (no los títulos de columna: no hay detalle debajo).
    g_repeat_table PLS_INTEGER;
    g_repeat_rows  t_list;
    -- Rendimiento: alto de cada celda y de la fila que table_row acaba de medir, para dibujar
    -- la misma fila sin volver a medirla (data_row mide, comprueba si cabe y luego dibuja).
    g_measured_cells t_heights;
    g_measured_h     NUMBER;
    -- Rendimiento: líneas de cada párrafo que table_row acaba de medir, para dibujarlo sin
    -- resolver ni medir el texto otra vez. Se guardan al medir (g_record) y se usan al dibujar
    -- la misma fila (g_replay), con el mismo ancho. Cada medición de fila las reemplaza.
    TYPE r_frag IS RECORD (
        txt VARCHAR2(32767),
        run_index PLS_INTEGER,
        width_mm NUMBER
    );
    TYPE t_frags IS TABLE OF r_frag INDEX BY PLS_INTEGER;
    TYPE r_play IS RECORD (
        w     NUMBER,              -- ancho con que se midió
        clip  BOOLEAN,
        empty BOOLEAN,             -- solo marcadores vacíos: no ocupa alto
        c1    PLS_INTEGER,         -- líneas en g_play_lines
        cn    PLS_INTEGER,
        tail  PLS_INTEGER          -- texto (g_runs) de la última fuente medida después de dibujar
    );
    TYPE t_plays IS TABLE OF r_play INDEX BY PLS_INTEGER;
    TYPE r_play_line IS RECORD (
        line PLS_INTEGER,          -- línea de origen (g_lines)
        h    NUMBER,
        w    NUMBER,
        f1   PLS_INTEGER,          -- fragmentos en g_play_frags
        fn   PLS_INTEGER
    );
    TYPE t_play_lines IS TABLE OF r_play_line INDEX BY PLS_INTEGER;
    g_plays      t_plays;          -- por párrafo (g_paras)
    g_play_lines t_play_lines;
    g_play_frags t_frags;
    g_record     BOOLEAN := FALSE;
    g_replay     BOOLEAN := FALSE;

    -- ------------------------ Binds tipados y ejecución de consultas ------------------------
    FUNCTION bind_text(p_name IN VARCHAR2, p_value IN VARCHAR2) RETURN t_bind IS
        l t_bind;
    BEGIN
        l.name := UPPER(p_name); l.kind := 'T'; l.v_text := p_value;
        RETURN l;
    END bind_text;

    FUNCTION bind_number(p_name IN VARCHAR2, p_value IN NUMBER) RETURN t_bind IS
        l t_bind;
    BEGIN
        l.name := UPPER(p_name); l.kind := 'N'; l.v_number := p_value;
        RETURN l;
    END bind_number;

    FUNCTION bind_date(p_name IN VARCHAR2, p_value IN DATE) RETURN t_bind IS
        l t_bind;
    BEGIN
        l.name := UPPER(p_name); l.kind := 'D'; l.v_date := p_value;
        RETURN l;
    END bind_date;

    -- ------------------------ Valores de filas y parámetros ------------------------
    FUNCTION fmt(p_value IN t_value, p_mask IN VARCHAR2) RETURN VARCHAR2 IS
    BEGIN
        IF p_value.kind = 'N' THEN
            IF p_value.n IS NULL THEN RETURN NULL; END IF;
            RETURN CASE WHEN p_mask IS NULL THEN TO_CHAR(p_value.n, 'TM9', c_nls)
                        ELSE TRIM(TO_CHAR(p_value.n, p_mask, c_nls)) END;
        ELSIF p_value.kind = 'D' THEN
            RETURN TO_CHAR(p_value.d, NVL(p_mask, 'DD/MM/YYYY'));
        END IF;
        RETURN p_value.t;
    END fmt;

    FUNCTION text_value(p_text IN VARCHAR2) RETURN t_value IS
        l t_value;
    BEGIN
        l.kind := 'T'; l.t := p_text;
        RETURN l;
    END text_value;

    FUNCTION value_of(p_name IN VARCHAR2) RETURN t_value;
    PROCEDURE forget_query(p_name IN VARCHAR2);
    PROCEDURE blocks(p_list IN PLS_INTEGER, p_flow IN BOOLEAN);
    PROCEDURE draw_rows(p_table IN PLS_INTEGER, p_rows IN t_list, p_flow IN BOOLEAN DEFAULT TRUE);

    FUNCTION open_query(p_name IN VARCHAR2) RETURN INTEGER IS
        l_query  JSON_OBJECT_T;
        l_names  JSON_ARRAY_T;
        l_cursor INTEGER;
        l_found  BOOLEAN;
        l_ignore INTEGER;
        l_refs   JSON_ARRAY_T;
        l_value  t_value;
    BEGIN
        IF NOT g_queries.has(p_name) THEN
            RAISE_APPLICATION_ERROR(-20730, 'RPT_LAYOUT: la consulta ' || p_name || ' no está definida.');
        END IF;
        l_query  := g_queries.get_object(p_name);
        l_cursor := DBMS_SQL.OPEN_CURSOR;
        DBMS_SQL.PARSE(l_cursor, l_query.get_clob('sql'), DBMS_SQL.NATIVE);
        l_names := l_query.get_array('binds');
        FOR i IN 0 .. l_names.get_size - 1 LOOP
            l_found := FALSE;
            FOR j IN 1 .. g_binds.COUNT LOOP
                IF g_binds(j).name = UPPER(l_names.get_string(i)) THEN
                    l_found := TRUE;
                    IF g_binds(j).kind = 'N' THEN
                        DBMS_SQL.BIND_VARIABLE(l_cursor, ':' || g_binds(j).name, g_binds(j).v_number);
                    ELSIF g_binds(j).kind = 'D' THEN
                        DBMS_SQL.BIND_VARIABLE(l_cursor, ':' || g_binds(j).name, g_binds(j).v_date);
                    ELSE
                        DBMS_SQL.BIND_VARIABLE(l_cursor, ':' || g_binds(j).name, g_binds(j).v_text, 4000);
                    END IF;
                END IF;
            END LOOP;
            IF NOT l_found AND l_query.has('refs') THEN
                -- :COLUMNA de otro grupo de Oracle Reports: valor de la fila actual de ese grupo.
                l_refs := l_query.get_array('refs');
                FOR j IN 0 .. l_refs.get_size - 1 LOOP
                    IF UPPER(l_refs.get_string(j)) = UPPER(l_names.get_string(i)) THEN
                        l_found := TRUE;
                        l_value := value_of(l_refs.get_string(j));
                        IF l_value.kind = 'N' THEN
                            DBMS_SQL.BIND_VARIABLE(l_cursor, ':' || l_names.get_string(i), l_value.n);
                        ELSIF l_value.kind = 'D' THEN
                            DBMS_SQL.BIND_VARIABLE(l_cursor, ':' || l_names.get_string(i), l_value.d);
                        ELSE
                            DBMS_SQL.BIND_VARIABLE(l_cursor, ':' || l_names.get_string(i), l_value.t, 4000);
                        END IF;
                    END IF;
                END LOOP;
            END IF;
            IF NOT l_found THEN
                RAISE_APPLICATION_ERROR(-20731, 'RPT_LAYOUT: falta el parámetro ' || l_names.get_string(i)
                    || ' de la consulta ' || p_name || '.');
            END IF;
        END LOOP;
        l_ignore := DBMS_SQL.EXECUTE(l_cursor);
        RETURN l_cursor;
    EXCEPTION
        WHEN OTHERS THEN
            -- Hasta RETURN, el cursor pertenece a esta función. El llamador solo puede
            -- cerrarlo si recibió su identificador; conservar el error de PARSE o BIND.
            IF l_cursor IS NOT NULL THEN
                BEGIN
                    IF DBMS_SQL.IS_OPEN(l_cursor) THEN
                        DBMS_SQL.CLOSE_CURSOR(l_cursor);
                    END IF;
                EXCEPTION
                    WHEN OTHERS THEN NULL; -- la limpieza no sustituye el error original
                END;
            END IF;
            RAISE;
    END open_query;

    -- Describe y define las columnas. Si la consulta trae "columns" (nombres del Modelo
    -- de Datos de Oracle Reports, en el orden del SELECT), esos nombres reemplazan a
    -- los alias por posición; las columnas sobrantes o con nombre null conservan su alias.
    PROCEDURE define_columns(
        p_query IN VARCHAR2, p_cursor IN INTEGER, p_desc OUT DBMS_SQL.DESC_TAB3, p_count OUT INTEGER
    ) IS
        l_number NUMBER;
        l_date   DATE;
        l_text   VARCHAR2(4000);
        l_query  JSON_OBJECT_T := g_queries.get_object(p_query);
        l_names  JSON_ARRAY_T;
    BEGIN
        DBMS_SQL.DESCRIBE_COLUMNS3(p_cursor, p_count, p_desc);
        IF l_query.has('columns') THEN
            l_names := l_query.get_array('columns');
            FOR i IN 1 .. LEAST(p_count, l_names.get_size) LOOP
                IF NOT l_names.get(i - 1).is_null THEN
                    p_desc(i).col_name := l_names.get_string(i - 1);
                END IF;
            END LOOP;
        END IF;
        FOR i IN 1 .. p_count LOOP
            IF p_desc(i).col_type IN (2, 100, 101) THEN
                DBMS_SQL.DEFINE_COLUMN(p_cursor, i, l_number);
            ELSIF p_desc(i).col_type IN (12, 180, 181, 231) THEN
                DBMS_SQL.DEFINE_COLUMN(p_cursor, i, l_date);
            ELSE
                DBMS_SQL.DEFINE_COLUMN(p_cursor, i, l_text, 4000);
            END IF;
        END LOOP;
    END define_columns;

    -- Lee la fila actual en p_target con claves p_prefix || COLUMNA.
    -- Como Reports: un valor NULL con "Valor si es nulo" se reemplaza por ese valor
    -- (en el tipo del dato: "0.00" en una columna numérica es el número 0).
    FUNCTION null_default(p_name IN VARCHAR2, p_value IN t_value) RETURN t_value IS
        l t_value := p_value;
        l_text VARCHAR2(4000);
    BEGIN
        IF g_nulls IS NULL OR NOT g_nulls.has(p_name)
           OR p_value.n IS NOT NULL OR p_value.d IS NOT NULL OR p_value.t IS NOT NULL THEN
            RETURN p_value;
        END IF;
        l_text := g_nulls.get_string(p_name);
        IF NVL(p_value.kind, 'N') = 'N' THEN
            l.kind := 'N';
            BEGIN
                l.n := TO_NUMBER(l_text, '9999999999999999999999D9999999999', c_nls);
            EXCEPTION WHEN VALUE_ERROR OR INVALID_NUMBER THEN
                l.n := NULL;
            END;
        ELSIF p_value.kind = 'T' THEN
            l.t := l_text;
        END IF;
        RETURN l;
    END null_default;

    PROCEDURE read_row(
        p_cursor IN INTEGER, p_desc IN DBMS_SQL.DESC_TAB3, p_count IN INTEGER,
        p_prefix IN VARCHAR2, p_target IN OUT NOCOPY t_value_map
    ) IS
        l t_value;
    BEGIN
        FOR i IN 1 .. p_count LOOP
            l := NULL;
            IF p_desc(i).col_type IN (2, 100, 101) THEN
                l.kind := 'N'; DBMS_SQL.COLUMN_VALUE(p_cursor, i, l.n);
            ELSIF p_desc(i).col_type IN (12, 180, 181, 231) THEN
                l.kind := 'D'; DBMS_SQL.COLUMN_VALUE(p_cursor, i, l.d);
            ELSE
                l.kind := 'T'; DBMS_SQL.COLUMN_VALUE(p_cursor, i, l.t);
            END IF;
            p_target(p_prefix || UPPER(p_desc(i).col_name)) := l;
        END LOOP;
        IF g_nulls IS NOT NULL THEN                   -- «Valor si es nulo» de cada columna
            FOR i IN 1 .. p_count LOOP
                p_target(p_prefix || UPPER(p_desc(i).col_name)) :=
                    null_default(UPPER(p_desc(i).col_name), p_target(p_prefix || UPPER(p_desc(i).col_name)));
            END LOOP;
        END IF;
    END read_row;

    -- Avance visible desde otra sesión: SELECT client_info FROM v$session WHERE ...
    PROCEDURE progress(p_text IN VARCHAR2) IS
    BEGIN
        DBMS_APPLICATION_INFO.SET_CLIENT_INFO(SUBSTR('RPT_LAYOUT ' || p_text, 1, 64));
    END progress;

    -- ------------------------ Modelo y fórmulas de Oracle Reports ------------------------

    FUNCTION has_key(p_object IN JSON_OBJECT_T, p_key IN VARCHAR2) RETURN BOOLEAN IS
    BEGIN
        RETURN p_object IS NOT NULL AND p_object.has(p_key);
    END has_key;

    FUNCTION query_list(p_query IN VARCHAR2, p_key IN VARCHAR2) RETURN JSON_ARRAY_T IS
        l_query JSON_OBJECT_T;
    BEGIN
        IF NOT g_queries.has(p_query) THEN
            RETURN NULL;
        END IF;
        l_query := g_queries.get_object(p_query);
        IF NOT l_query.has(p_key) OR l_query.get(p_key).is_null THEN
            RETURN NULL;
        END IF;
        RETURN l_query.get_array(p_key);
    END query_list;

    FUNCTION as_number(p_value IN t_value) RETURN NUMBER IS
    BEGIN
        IF p_value.kind = 'N' THEN
            RETURN p_value.n;
        ELSIF p_value.kind = 'D' THEN
            RETURN NULL;
        END IF;
        RETURN TO_NUMBER(p_value.t);
    EXCEPTION
        WHEN VALUE_ERROR OR INVALID_NUMBER THEN
            RETURN NULL;
    END as_number;

    FUNCTION value_is_null(p_value IN t_value) RETURN BOOLEAN IS
    BEGIN
        RETURN CASE p_value.kind WHEN 'N' THEN p_value.n IS NULL
                                 WHEN 'D' THEN p_value.d IS NULL
                                 ELSE p_value.t IS NULL END;
    END value_is_null;

    FUNCTION as_text(p_value IN t_value) RETURN VARCHAR2 IS
    BEGIN
        RETURN CASE p_value.kind WHEN 'N' THEN TO_CHAR(p_value.n) WHEN 'D' THEN TO_CHAR(p_value.d) ELSE p_value.t END;
    END as_text;

    FUNCTION as_date(p_value IN t_value) RETURN DATE IS
    BEGIN
        IF p_value.kind = 'D' THEN
            RETURN p_value.d;
        ELSIF p_value.kind = 'N' THEN
            RETURN NULL;
        END IF;
        RETURN TO_DATE(p_value.t);
    EXCEPTION
        WHEN OTHERS THEN
            RETURN NULL;
    END as_date;

    -- Comparación de un Data Link (como en SQL: con NULL nunca se cumple).
    FUNCTION compare(p_left IN t_value, p_right IN t_value, p_op IN VARCHAR2) RETURN BOOLEAN IS
        l_cmp   PLS_INTEGER;
        l_left  VARCHAR2(4000);
        l_right VARCHAR2(4000);
    BEGIN
        IF p_left.kind = 'D' OR p_right.kind = 'D' THEN
            IF as_date(p_left) IS NULL OR as_date(p_right) IS NULL THEN RETURN FALSE; END IF;
            l_cmp := SIGN(as_date(p_left) - as_date(p_right));
        ELSIF (p_left.kind = 'N' OR p_right.kind = 'N') AND as_number(p_left) IS NOT NULL
              AND as_number(p_right) IS NOT NULL THEN
            l_cmp := SIGN(as_number(p_left) - as_number(p_right));
        ELSE
            l_left := as_text(p_left);
            l_right := as_text(p_right);
            IF l_left IS NULL OR l_right IS NULL THEN RETURN FALSE; END IF;
            l_cmp := CASE WHEN l_left < l_right THEN -1 WHEN l_left > l_right THEN 1 ELSE 0 END;
        END IF;
        RETURN CASE p_op
            WHEN 'eq' THEN l_cmp = 0  WHEN 'ne' THEN l_cmp <> 0
            WHEN 'lt' THEN l_cmp < 0  WHEN 'le' THEN l_cmp <= 0
            WHEN 'gt' THEN l_cmp > 0  WHEN 'ge' THEN l_cmp >= 0
            ELSE FALSE END;
    END compare;

    -- Data Links: la fila de una consulta escalar hija debe coincidir con la fila actual del padre.
    FUNCTION matches(p_query IN VARCHAR2, p_row IN t_value_map) RETURN BOOLEAN IS
        l_filters JSON_ARRAY_T := query_list(p_query, 'filters');
        l_filter  JSON_OBJECT_T;
        l_child   t_value;
    BEGIN
        IF l_filters IS NULL THEN
            RETURN TRUE;
        END IF;
        FOR i IN 0 .. l_filters.get_size - 1 LOOP
            l_filter := TREAT(l_filters.get(i) AS JSON_OBJECT_T);
            l_child := CASE WHEN p_row.EXISTS(l_filter.get_string('c')) THEN p_row(l_filter.get_string('c'))
                            ELSE text_value(NULL) END;
            IF NOT compare(l_child, value_of(UPPER(l_filter.get_string('p'))), l_filter.get_string('op')) THEN
                RETURN FALSE;
            END IF;
        END LOOP;
        RETURN TRUE;
    END matches;

    -- Fila heredada: coincide con todas las claves que la fila de detalle fijó para esta consulta.
    FUNCTION matches_link(p_query IN VARCHAR2, p_row IN t_value_map) RETURN BOOLEAN IS
        l_prefix VARCHAR2(261) := p_query || CHR(2);
        l_key    VARCHAR2(261) := g_link_keys.FIRST;
        l_col    VARCHAR2(261);
    BEGIN
        -- Recorrido completo: el orden de un arreglo asociativo depende de NLS_SORT.
        WHILE l_key IS NOT NULL LOOP
            IF SUBSTR(l_key, 1, LENGTH(l_prefix)) = l_prefix THEN
                l_col := SUBSTR(l_key, LENGTH(l_prefix) + 1);
                IF NOT p_row.EXISTS(l_col) OR NOT compare(p_row(l_col), g_link_keys(l_key), 'eq') THEN
                    RETURN FALSE;
                END IF;
            END IF;
            l_key := g_link_keys.NEXT(l_key);
        END LOOP;
        RETURN TRUE;
    END matches_link;

    -- La fila pasa a ser la actual de su consulta: sus fórmulas deben recalcularse.
    PROCEDURE remember(p_query IN VARCHAR2, p_row IN t_value_map) IS
        l_key      VARCHAR2(261) := p_row.FIRST;
        l_formulas JSON_ARRAY_T := query_list(p_query, 'formulas');
        l_name     VARCHAR2(128);
        l_keys     JSON_ARRAY_T;
        l_col      VARCHAR2(128);
        l_same     BOOLEAN;
    BEGIN
        WHILE l_key IS NOT NULL LOOP
            g_ctx(l_key) := p_row(l_key);
            l_key := p_row.NEXT(l_key);
        END LOOP;
        -- Fila nueva: sus fórmulas quedan pendientes. Los marcadores que ellas asignan
        -- conservan su valor (como en Reports) hasta que value_of vuelve a ejecutarlas.
        IF l_formulas IS NOT NULL THEN
            FOR i IN 0 .. l_formulas.get_size - 1 LOOP
                l_name := l_formulas.get_string(i);
                l_keys := CASE WHEN has_key(g_formulas, l_name) THEN g_formulas.get_object(l_name).get_array('g') END;
                l_same := l_keys IS NOT NULL AND g_formula_rows.EXISTS(l_name) AND NOT g_empty.EXISTS(p_query);
                IF l_same THEN
                    FOR j IN 0 .. l_keys.get_size - 1 LOOP
                        l_col := l_keys.get_string(j);
                        IF NOT p_row.EXISTS(l_col) OR NOT g_formula_rows(l_name).EXISTS(l_col) THEN
                            l_same := FALSE;
                            EXIT;
                        END IF;
                        IF NOT (value_is_null(p_row(l_col)) AND value_is_null(g_formula_rows(l_name)(l_col)))
                           AND NOT compare(p_row(l_col), g_formula_rows(l_name)(l_col), 'eq') THEN
                            l_same := FALSE;
                            EXIT;
                        END IF;
                    END LOOP;
                END IF;
                IF NOT l_same THEN g_fresh.DELETE(l_name); END IF;
            END LOOP;
        END IF;
    END remember;

    -- Como Reports: al leer una fila se calculan las fórmulas de su grupo (en ese orden).
    PROCEDURE on_row(p_query IN VARCHAR2, p_row IN OUT NOCOPY t_value_map,
                     p_remember IN BOOLEAN DEFAULT TRUE) IS
        l_formulas JSON_ARRAY_T := query_list(p_query, 'formulas');
    BEGIN
        g_empty.DELETE(p_query);
        IF p_remember THEN remember(p_query, p_row); END IF;
        IF l_formulas IS NOT NULL THEN
            FOR i IN 0 .. l_formulas.get_size - 1 LOOP
                p_row(l_formulas.get_string(i)) := value_of(l_formulas.get_string(i));
            END LOOP;
        END IF;
    END on_row;

    -- Filtros PL/SQL simples de grupos de Reports, compartidos por el detalle
    -- impreso y por los resúmenes CS_ que vuelven a leer la consulta.
    FUNCTION matches_rdf_row(p_query IN VARCHAR2) RETURN BOOLEAN IS
        l_rules JSON_ARRAY_T := query_list(p_query, 'rf');
        l_rule JSON_OBJECT_T;
        l_value NUMBER;
    BEGIN
        IF l_rules IS NULL THEN RETURN TRUE; END IF;
        FOR i IN 0 .. l_rules.get_size - 1 LOOP
            l_rule := TREAT(l_rules.get(i) AS JSON_OBJECT_T);
            l_value := as_number(value_of(l_rule.get_string('s')));
            IF l_rule.has('trunc') THEN l_value := TRUNC(l_value); END IF;
            IF l_value IS NULL OR l_value <= l_rule.get_number('v') THEN
                RETURN FALSE;
            END IF;
        END LOOP;
        RETURN TRUE;
    END matches_rdf_row;

    -- Consulta escalar (grupo maestro): primera fila (que cumpla sus Data Links). Sin Data
    -- Links ni :COLUMNAS de otro grupo se lee una sola vez; si no, cada vez, porque depende
    -- de la fila padre.
    PROCEDURE load_scalar_query(p_name IN VARCHAR2) IS
        l_cursor INTEGER;
        l_desc   DBMS_SQL.DESC_TAB3;
        l_count  INTEGER;
        l_row    t_value_map;
        l_found  BOOLEAN := FALSE;
        l_key    VARCHAR2(261);
        l_linked BOOLEAN := g_link_sig.EXISTS(p_name);
        l_all    t_rows;
        l_filters JSON_ARRAY_T;
        l_parent VARCHAR2(128);
        l_sig    VARCHAR2(4000);
        l_seen   PLS_INTEGER := 0;
        l_saved_row t_value_map;
    BEGIN
        IF l_linked THEN
            g_scalar_sig.DELETE(p_name);             -- la fila heredada reemplaza a la escalar
            IF NOT g_qcached.EXISTS(p_name) THEN
                progress('lee padre ' || p_name);
            END IF;
            -- Fila padre de la fila de detalle actual: se vuelve a leer solo si cambian sus claves.
            IF g_link_read.EXISTS(p_name) AND g_link_read(p_name) = g_link_sig(p_name) THEN
                RETURN;
            END IF;
            g_link_read(p_name) := g_link_sig(p_name);
        ELSIF g_loaded.EXISTS(p_name) THEN
            RETURN;
        ELSIF query_list(p_name, 'filters') IS NULL AND query_list(p_name, 'refs') IS NULL THEN
            g_loaded(p_name) := TRUE;
        ELSIF query_list(p_name, 'refs') IS NULL THEN
            -- Con Data Links: la fila depende solo de los valores actuales del padre. Si no
            -- cambiaron, la fila leída sigue siendo la misma (evita releer por DB link).
            l_filters := query_list(p_name, 'filters');
            FOR i IN 0 .. l_filters.get_size - 1 LOOP
                l_parent := UPPER(TREAT(l_filters.get(i) AS JSON_OBJECT_T).get_string('p'));
                l_sig := l_sig || l_parent || '=' || NVL(as_text(value_of(l_parent)), CHR(1)) || CHR(2);
            END LOOP;
            IF g_scalar_sig.EXISTS(p_name) AND g_scalar_sig(p_name) = l_sig THEN
                RETURN;
            END IF;
            g_scalar_sig(p_name) := l_sig;
        END IF;
        IF l_linked AND query_list(p_name, 'refs') IS NULL THEN
            -- La fila padre cambia con cada grupo del detalle: la consulta se lee una sola vez
            -- (puede ir por DB link) y cada fila padre se busca en memoria.
            IF NOT g_qcached.EXISTS(p_name) THEN
                l_cursor := open_query(p_name);
                define_columns(p_name, l_cursor, l_desc, l_count);
                WHILE DBMS_SQL.FETCH_ROWS(l_cursor) > 0 LOOP
                    l_row.DELETE;
                    read_row(l_cursor, l_desc, l_count, NULL, l_row);
                    l_all(l_all.COUNT + 1) := l_row;
                END LOOP;
                DBMS_SQL.CLOSE_CURSOR(l_cursor);
                IF l_all.COUNT = 0 THEN                -- sin filas: se conservan los nombres de columna
                    l_row.DELETE;
                    FOR i IN 1 .. l_count LOOP
                        l_row(UPPER(l_desc(i).col_name)) := text_value(NULL);
                    END LOOP;
                    l_all(0) := l_row;
                END IF;
                g_qrows(p_name) := l_all;
                g_qcached(p_name) := TRUE;
            END IF;
            l_row.DELETE;
            FOR i IN 1 .. g_qrows(p_name).COUNT LOOP
                EXIT WHEN NOT g_qrows(p_name).EXISTS(i);
                IF matches_link(p_name, g_qrows(p_name)(i)) THEN
                    l_row := g_qrows(p_name)(i);
                    l_found := TRUE;
                    g_link_pos(p_name) := i;
                    EXIT;
                END IF;
            END LOOP;
            IF NOT l_found THEN
                l_key := CASE WHEN g_qrows(p_name).EXISTS(1) THEN g_qrows(p_name)(1).FIRST
                              WHEN g_qrows(p_name).EXISTS(0) THEN g_qrows(p_name)(0).FIRST END;
                WHILE l_key IS NOT NULL LOOP
                    l_row(l_key) := text_value(NULL);
                    l_key := CASE WHEN g_qrows(p_name).EXISTS(1) THEN g_qrows(p_name)(1).NEXT(l_key)
                                  ELSE g_qrows(p_name)(0).NEXT(l_key) END;
                END LOOP;
            END IF;
        ELSE
            l_cursor := open_query(p_name);
            define_columns(p_name, l_cursor, l_desc, l_count);
            WHILE NOT l_found AND DBMS_SQL.FETCH_ROWS(l_cursor) > 0 LOOP
                l_row.DELETE;
                read_row(l_cursor, l_desc, l_count, NULL, l_row);
                l_seen := l_seen + 1;
                l_found := CASE WHEN l_linked THEN matches_link(p_name, l_row) ELSE matches(p_name, l_row) END;
            END LOOP;
            IF l_found AND l_linked THEN
                g_link_pos(p_name) := l_seen;
            END IF;
            DBMS_SQL.CLOSE_CURSOR(l_cursor);
            IF NOT l_found THEN
                l_row.DELETE;
                FOR i IN 1 .. l_count LOOP
                    l_row(UPPER(l_desc(i).col_name)) := text_value(NULL);
                END LOOP;
            END IF;
        END IF;
        IF l_found THEN
            g_empty.DELETE(p_name);
            -- Las fórmulas de esta fila deben leer sus columnas, no las de la última
            -- tabla de detalle. El contexto del llamador se restaura incluso si fallan.
            l_saved_row := g_row;
            g_row := l_row;
            BEGIN
                on_row(p_name, l_row);
            EXCEPTION WHEN OTHERS THEN
                g_row := l_saved_row;
                RAISE;
            END;
            g_row := l_saved_row;
        ELSE
            g_empty(p_name) := TRUE;
            remember(p_name, l_row);
        END IF;
        l_key := l_row.FIRST;
        WHILE l_key IS NOT NULL LOOP
            g_scalars(p_name || '.' || l_key) := l_row(l_key);
            l_key := l_row.NEXT(l_key);
        END LOOP;
    EXCEPTION
        WHEN OTHERS THEN
            IF DBMS_SQL.IS_OPEN(l_cursor) THEN DBMS_SQL.CLOSE_CURSOR(l_cursor); END IF;
            RAISE;
    END load_scalar_query;

    -- Fila actual de una consulta escalar, tal como la dejó load_scalar_query.
    FUNCTION query_row(p_name IN VARCHAR2) RETURN t_value_map IS
        l_prefix VARCHAR2(261) := p_name || '.';
        l_key    VARCHAR2(261) := g_scalars.FIRST;
        l_row    t_value_map;
    BEGIN
        WHILE l_key IS NOT NULL LOOP
            IF SUBSTR(l_key, 1, LENGTH(l_prefix)) = l_prefix THEN
                l_row(SUBSTR(l_key, LENGTH(l_prefix) + 1)) := g_scalars(l_key);
            END IF;
            l_key := g_scalars.NEXT(l_key);
        END LOOP;
        RETURN l_row;
    END query_row;

    -- Cambió la fila padre: sus fórmulas y los marcadores que ellas asignan se recalculan.
    PROCEDURE forget_query(p_name IN VARCHAR2) IS
        l_formulas JSON_ARRAY_T := query_list(p_name, 'formulas');
        l_names    JSON_KEY_LIST;
        l_by       JSON_ARRAY_T;
        l_formula  VARCHAR2(128);
    BEGIN
        IF l_formulas IS NOT NULL THEN
            FOR i IN 0 .. l_formulas.get_size - 1 LOOP
                g_fresh.DELETE(l_formulas.get_string(i));
            END LOOP;
        END IF;
        IF g_holders IS NULL OR g_formulas IS NULL THEN
            RETURN;
        END IF;
        l_names := g_holders.get_keys;
        FOR i IN 1 .. l_names.COUNT LOOP
            l_by := g_holders.get_object(l_names(i)).get_array('by');
            FOR j IN 0 .. l_by.get_size - 1 LOOP
                l_formula := l_by.get_string(j);
                IF has_key(g_formulas, l_formula)
                   AND g_formulas.get_object(l_formula).get_string('q') = p_name THEN
                    g_ctx.DELETE(l_names(i));
                    EXIT;
                END IF;
            END LOOP;
        END LOOP;
    END forget_query;

    -- Una tabla de detalle recorre su consulta completa (aplana la jerarquía de Reports).
    -- Cada Data Link de igualdad dice a qué fila padre pertenece la fila de detalle: esa
    -- fila se vuelve la actual de su consulta (FIELD, fórmulas y totales del grupo padre)
    -- y, si no existe, la fila de detalle tampoco se imprime, como en Reports.
    FUNCTION inherit_links(
        p_query IN VARCHAR2, p_row IN t_value_map, p_depth IN PLS_INTEGER DEFAULT 0
    ) RETURN BOOLEAN IS
        l_filters JSON_ARRAY_T := query_list(p_query, 'filters');
        l_filter  JSON_OBJECT_T;
        l_col     VARCHAR2(128);
        l_child   t_value;
        l_sig     t_text_map;
        l_vals    t_value_map;
        l_query   VARCHAR2(128);
        l_key     VARCHAR2(261);
        l_next    VARCHAR2(261);
        l_prefix  VARCHAR2(261);
    BEGIN
        IF l_filters IS NULL OR p_depth > 30 THEN
            RETURN TRUE;
        END IF;
        FOR i IN 0 .. l_filters.get_size - 1 LOOP
            l_filter := TREAT(l_filters.get(i) AS JSON_OBJECT_T);
            l_col := UPPER(l_filter.get_string('p'));
            CONTINUE WHEN l_filter.get_string('op') <> 'eq' OR NOT g_owner.EXISTS(l_col);
            l_child := CASE WHEN p_row.EXISTS(UPPER(l_filter.get_string('c')))
                            THEN p_row(UPPER(l_filter.get_string('c'))) ELSE text_value(NULL) END;
            l_vals(g_owner(l_col) || CHR(2) || l_col) := l_child;
            l_sig(g_owner(l_col)) := CASE WHEN l_sig.EXISTS(g_owner(l_col)) THEN l_sig(g_owner(l_col)) END
                                     || l_col || '=' || NVL(as_text(l_child), CHR(1)) || CHR(2);
        END LOOP;
        l_query := l_sig.FIRST;
        WHILE l_query IS NOT NULL LOOP
            IF NOT g_link_sig.EXISTS(l_query) OR g_link_sig(l_query) <> l_sig(l_query) THEN
                l_prefix := l_query || CHR(2);
                l_key := g_link_keys.FIRST;
                WHILE l_key IS NOT NULL LOOP
                    l_next := g_link_keys.NEXT(l_key);
                    IF SUBSTR(l_key, 1, LENGTH(l_prefix)) = l_prefix THEN
                        g_link_keys.DELETE(l_key);
                    END IF;
                    l_key := l_next;
                END LOOP;
                l_key := l_vals.FIRST;
                WHILE l_key IS NOT NULL LOOP
                    IF SUBSTR(l_key, 1, LENGTH(l_prefix)) = l_prefix THEN
                        g_link_keys(l_key) := l_vals(l_key);
                        g_ctx(SUBSTR(l_key, LENGTH(l_prefix) + 1)) := l_vals(l_key);
                    END IF;
                    l_key := l_vals.NEXT(l_key);
                END LOOP;
                g_link_sig(l_query) := l_sig(l_query);
                forget_query(l_query);
            END IF;
            load_scalar_query(l_query);
            IF g_empty.EXISTS(l_query) THEN
                RETURN FALSE;                         -- fila de detalle sin fila padre
            END IF;
            IF NOT inherit_links(l_query, query_row(l_query), p_depth + 1) THEN
                RETURN FALSE;
            END IF;
            l_query := l_sig.NEXT(l_query);
        END LOOP;
        -- Las condiciones distintas de igualdad se comparan con la fila padre ya heredada.
        FOR i IN 0 .. l_filters.get_size - 1 LOOP
            l_filter := TREAT(l_filters.get(i) AS JSON_OBJECT_T);
            l_col := UPPER(l_filter.get_string('p'));
            CONTINUE WHEN l_filter.get_string('op') = 'eq' OR NOT g_owner.EXISTS(l_col);
            CONTINUE WHEN NOT l_sig.EXISTS(g_owner(l_col));
            l_child := CASE WHEN p_row.EXISTS(UPPER(l_filter.get_string('c')))
                            THEN p_row(UPPER(l_filter.get_string('c'))) ELSE text_value(NULL) END;
            IF NOT compare(l_child, value_of(l_col), l_filter.get_string('op')) THEN
                RETURN FALSE;
            END IF;
        END LOOP;
        RETURN TRUE;
    END inherit_links;

    -- Termina la herencia: los FIELD fuera de la tabla vuelven a leer la primera fila.
    PROCEDURE end_links IS
        l_query VARCHAR2(128) := g_link_sig.FIRST;
    BEGIN
        WHILE l_query IS NOT NULL LOOP
            g_loaded.DELETE(l_query);
            g_scalar_sig.DELETE(l_query);
            l_query := g_link_sig.NEXT(l_query);
        END LOOP;
        g_link_sig.DELETE;
        g_link_read.DELETE;
        g_link_keys.DELETE;
        g_link_pos.DELETE;
    END end_links;

    -- Ámbito de un total de Reports: una fila de su consulta cuenta si, subiendo por los Data
    -- Links, coincide con la fila actual del grupo donde el total vuelve a cero (p_reset; NULL
    -- es REPORT). Los niveles intermedios no se comparan con su fila actual, pero su fila padre
    -- debe existir: en Reports una fila hija sin padre no se imprime ni se suma.
    -- p_compare TRUE: compara con la fila actual del grupo p_reset. FALSE: no compara y
    -- devuelve en p_key los valores que la fila tiene para ese grupo (total agrupado).
    FUNCTION scope_walk(
        p_query IN VARCHAR2, p_row IN t_value_map, p_reset IN VARCHAR2,
        p_compare IN BOOLEAN, p_key OUT VARCHAR2
    ) RETURN BOOLEAN IS
        l_query   VARCHAR2(128) := p_query;
        l_row     t_value_map := p_row;
        l_next    t_value_map;
        l_filters JSON_ARRAY_T;
        l_filter  JSON_OBJECT_T;
        l_col     VARCHAR2(128);
        l_parent  VARCHAR2(128);
        l_child   t_value;
        l_cols    VARCHAR2(4000);
        l_key     VARCHAR2(4000);
        l_set     VARCHAR2(4300);
        l_cursor  INTEGER;
        l_desc    DBMS_SQL.DESC_TAB3;
        l_count   INTEGER;
        l_prow    t_value_map;
        l_pkey    VARCHAR2(4000);
        l_name    VARCHAR2(128);
        l_pos     PLS_INTEGER;
        l_ignore  VARCHAR2(4000);
    BEGIN
        p_key := NULL;
        FOR l_level IN 1 .. 30 LOOP
            EXIT WHEN l_query = p_reset;
            l_filters := query_list(l_query, 'filters');
            EXIT WHEN l_filters IS NULL;
            l_next.DELETE;
            l_parent := NULL;
            l_cols := NULL;
            l_key := NULL;
            FOR i IN 0 .. l_filters.get_size - 1 LOOP
                l_filter := TREAT(l_filters.get(i) AS JSON_OBJECT_T);
                l_col := UPPER(l_filter.get_string('p'));
                CONTINUE WHEN NOT g_owner.EXISTS(l_col);
                l_child := CASE WHEN l_row.EXISTS(UPPER(l_filter.get_string('c')))
                                THEN l_row(UPPER(l_filter.get_string('c'))) ELSE text_value(NULL) END;
                IF p_reset IS NOT NULL AND g_owner(l_col) = p_reset THEN
                    IF NOT p_compare THEN
                        p_key := p_key || NVL(as_text(l_child), CHR(1)) || CHR(2);
                    ELSIF NOT compare(l_child, value_of(l_col), l_filter.get_string('op')) THEN
                        RETURN FALSE;
                    END IF;
                    l_parent := p_reset;
                ELSIF l_filter.get_string('op') = 'eq' THEN
                    l_next(l_col) := l_child;
                    l_parent := NVL(l_parent, g_owner(l_col));
                    l_cols := l_cols || l_col || ',';
                    l_key := l_key || NVL(as_text(l_child), CHR(1)) || CHR(2);
                END IF;
            END LOOP;
            EXIT WHEN l_parent IS NULL OR l_parent = p_reset;
            -- Claves de las filas padre que pertenecen al reporte: se leen una sola vez.
            l_set := l_parent || CHR(3) || l_cols;
            IF NOT g_keysets.EXISTS(l_set) THEN
                g_keysets(l_set) := TRUE;
                l_cursor := open_query(l_parent);
                define_columns(l_parent, l_cursor, l_desc, l_count);
                WHILE DBMS_SQL.FETCH_ROWS(l_cursor) > 0 LOOP
                    l_prow.DELETE;
                    read_row(l_cursor, l_desc, l_count, NULL, l_prow);
                    IF scope_walk(l_parent, l_prow, NULL, TRUE, l_ignore) THEN
                        l_pkey := NULL;
                        l_pos := 1;
                        WHILE l_pos <= LENGTH(l_cols) LOOP
                            l_name := SUBSTR(l_cols, l_pos, INSTR(l_cols, ',', l_pos) - l_pos);
                            l_pkey := l_pkey || NVL(CASE WHEN l_prow.EXISTS(l_name) THEN as_text(l_prow(l_name)) END,
                                                    CHR(1)) || CHR(2);
                            l_pos := INSTR(l_cols, ',', l_pos) + 1;
                        END LOOP;
                        g_keysets(l_set || CHR(3) || l_pkey) := TRUE;
                    END IF;
                END LOOP;
                DBMS_SQL.CLOSE_CURSOR(l_cursor);
            END IF;
            IF NOT g_keysets.EXISTS(l_set || CHR(3) || l_key) THEN
                RETURN FALSE;                         -- fila sin fila padre
            END IF;
            IF p_reset IS NULL THEN
                RETURN TRUE;                          -- la fila padre ya se validó hasta la raíz
            END IF;
            l_query := l_parent;
            l_row := l_next;
        END LOOP;
        RETURN TRUE;
    EXCEPTION
        WHEN OTHERS THEN
            IF DBMS_SQL.IS_OPEN(l_cursor) THEN DBMS_SQL.CLOSE_CURSOR(l_cursor); END IF;
            RAISE;
    END scope_walk;

    FUNCTION in_scope(p_query IN VARCHAR2, p_row IN t_value_map, p_reset IN VARCHAR2) RETURN BOOLEAN IS
        l_ignore VARCHAR2(4000);
    BEGIN
        RETURN scope_walk(p_query, p_row, p_reset, TRUE, l_ignore);
    END in_scope;

    -- Columnas del grupo p_reset con las que se agrupa un total ('#': condición distinta de =,
    -- se calcula fila padre por fila padre; ',': sin columnas, un solo grupo).
    FUNCTION scope_cols(p_query IN VARCHAR2, p_reset IN VARCHAR2) RETURN VARCHAR2 IS
        l_query   VARCHAR2(128) := p_query;
        l_filters JSON_ARRAY_T;
        l_filter  JSON_OBJECT_T;
        l_col     VARCHAR2(128);
        l_parent  VARCHAR2(128);
        l_cols    VARCHAR2(4000);
    BEGIN
        FOR l_level IN 1 .. 30 LOOP
            EXIT WHEN l_query = p_reset;
            l_filters := query_list(l_query, 'filters');
            EXIT WHEN l_filters IS NULL;
            l_parent := NULL;
            FOR i IN 0 .. l_filters.get_size - 1 LOOP
                l_filter := TREAT(l_filters.get(i) AS JSON_OBJECT_T);
                l_col := UPPER(l_filter.get_string('p'));
                CONTINUE WHEN NOT g_owner.EXISTS(l_col);
                IF p_reset IS NOT NULL AND g_owner(l_col) = p_reset THEN
                    IF l_filter.get_string('op') <> 'eq' THEN
                        RETURN '#';
                    END IF;
                    l_cols := l_cols || l_col || ',';
                    l_parent := p_reset;
                ELSIF l_filter.get_string('op') = 'eq' THEN
                    l_parent := NVL(l_parent, g_owner(l_col));
                END IF;
            END LOOP;
            EXIT WHEN l_parent IS NULL OR l_parent = p_reset;
            l_query := l_parent;
        END LOOP;
        RETURN NVL(l_cols, ',');
    END scope_cols;

    -- Valores actuales de las columnas de un grupo (misma forma que la clave de scope_walk).
    FUNCTION current_key(p_cols IN VARCHAR2) RETURN VARCHAR2 IS
        l_key  VARCHAR2(4000);
        l_pos  PLS_INTEGER := 1;
        l_name VARCHAR2(128);
    BEGIN
        WHILE l_pos <= LENGTH(p_cols) LOOP
            l_name := SUBSTR(p_cols, l_pos, INSTR(p_cols, ',', l_pos) - l_pos);
            IF l_name IS NOT NULL THEN
                l_key := l_key || NVL(as_text(value_of(l_name)), CHR(1)) || CHR(2);
            END IF;
            l_pos := INSTR(p_cols, ',', l_pos) + 1;
        END LOOP;
        RETURN l_key;
    END current_key;

    -- Cierra los cursores de fórmulas del reporte (al empezar y al terminar cada render).
    PROCEDURE close_formula_cursors IS
        l_name   VARCHAR2(128) := g_fcursors.FIRST;
        l_cursor INTEGER;
    BEGIN
        WHILE l_name IS NOT NULL LOOP
            l_cursor := g_fcursors(l_name);
            IF DBMS_SQL.IS_OPEN(l_cursor) THEN
                DBMS_SQL.CLOSE_CURSOR(l_cursor);
            END IF;
            l_name := g_fcursors.NEXT(l_name);
        END LOOP;
        g_fcursors.DELETE;
    END close_formula_cursors;

    -- Fórmula convertida: función pública del package del reporte.
    FUNCTION eval_formula(p_name IN VARCHAR2) RETURN t_value IS
        l_formula JSON_OBJECT_T := g_formulas.get_object(p_name);
        l_call    VARCHAR2(400);
        l         t_value;
        l_n       NUMBER;
        l_d       DATE;
        l_t       VARCHAR2(4000);
        l_keys    JSON_ARRAY_T;
        l_col     VARCHAR2(128);
        l_scope   t_value_map;
        l_cursor  INTEGER;
        l_done    INTEGER;
    BEGIN
        l.kind := NVL(l_formula.get_string('t'), 'T');
        IF l_formula.get_string('q') IS NOT NULL AND g_empty.EXISTS(l_formula.get_string('q')) THEN
            RETURN l;                            -- una fórmula de fila no existe sin su fila
        END IF;
        IF g_busy.EXISTS(p_name) THEN
            RETURN l;                            -- referencia circular: NULL, como un valor aún no calculado
        END IF;
        l_call := 'BEGIN :r := ' || g_package || '.'
                  || DBMS_ASSERT.SIMPLE_SQL_NAME(l_formula.get_string('f')) || '; END;';
        g_busy(p_name) := TRUE;
        g_formula_calls := g_formula_calls + 1;
        progress('formula ' || p_name || ' eval ' || g_formula_calls);
        BEGIN
            IF g_fcursors.EXISTS(p_name) THEN
                l_cursor := g_fcursors(p_name);
            ELSE
                l_cursor := DBMS_SQL.OPEN_CURSOR;
                BEGIN
                    DBMS_SQL.PARSE(l_cursor, l_call, DBMS_SQL.NATIVE);
                EXCEPTION
                    WHEN OTHERS THEN
                        DBMS_SQL.CLOSE_CURSOR(l_cursor);
                        RAISE;
                END;
                g_fcursors(p_name) := l_cursor;
            END IF;
            IF l.kind = 'N' THEN
                DBMS_SQL.BIND_VARIABLE(l_cursor, ':r', l_n);
            ELSIF l.kind = 'D' THEN
                DBMS_SQL.BIND_VARIABLE(l_cursor, ':r', l_d);
            ELSE
                DBMS_SQL.BIND_VARIABLE(l_cursor, ':r', l_t, 4000);
            END IF;
            l_done := DBMS_SQL.EXECUTE(l_cursor);
            IF l.kind = 'N' THEN
                DBMS_SQL.VARIABLE_VALUE(l_cursor, ':r', l_n);
            ELSIF l.kind = 'D' THEN
                DBMS_SQL.VARIABLE_VALUE(l_cursor, ':r', l_d);
            ELSE
                DBMS_SQL.VARIABLE_VALUE(l_cursor, ':r', l_t);
            END IF;
        EXCEPTION
            WHEN OTHERS THEN
                g_busy.DELETE(p_name);
                IF l_formula.get_string('q') IS NOT NULL AND g_empty.EXISTS(l_formula.get_string('q')) THEN
                    -- Como Reports: un grupo sin filas no se imprime ni calcula sus fórmulas
                    -- (con todas sus columnas en NULL, una fórmula como TO_DATE(...) fallaría).
                    g_ctx(p_name) := l;
                    g_fresh(p_name) := TRUE;
                    RETURN l;
                END IF;
                IF SQLCODE = -20736 THEN
                    RAISE;
                END IF;
                RAISE_APPLICATION_ERROR(-20736, 'RPT_LAYOUT: error en la fórmula ' || p_name || ': '
                    || SUBSTR(SQLERRM, 1, 1800));
        END;
        g_busy.DELETE(p_name);
        l.n := l_n; l.d := l_d; l.t := l_t;
        g_ctx(p_name) := l;
        g_fresh(p_name) := TRUE;
        l_keys := l_formula.get_array('g');
        IF l_keys IS NOT NULL THEN
            FOR i IN 0 .. l_keys.get_size - 1 LOOP
                l_col := l_keys.get_string(i);
                IF g_row.EXISTS(l_col) THEN l_scope(l_col) := g_row(l_col); END IF;
            END LOOP;
            g_formula_rows(p_name) := l_scope;
        END IF;
        RETURN l;
    END eval_formula;

    -- Acumula un valor según la función del total de Reports.
    PROCEDURE accumulate(
        p_fn IN VARCHAR2, p_value IN t_value,
        p_total IN OUT NUMBER, p_rows IN OUT PLS_INTEGER, p_result IN OUT t_value
    ) IS
    BEGIN
        IF p_fn = 'last' OR (p_fn = 'first' AND p_rows = 0) THEN
            p_result := p_value;
        ELSIF p_fn IN ('minimum', 'maximum') AND as_text(p_value) IS NOT NULL THEN
            IF as_text(p_result) IS NULL
               OR compare(p_value, p_result, CASE p_fn WHEN 'minimum' THEN 'lt' ELSE 'gt' END) THEN
                p_result := p_value;
            END IF;
        ELSIF as_text(p_value) IS NOT NULL THEN
            p_total := p_total + CASE WHEN p_fn = 'count' THEN 1 ELSE NVL(as_number(p_value), 0) END;
        END IF;
        IF as_text(p_value) IS NOT NULL OR p_fn IN ('first', 'last') THEN
            p_rows := p_rows + 1;
        END IF;
    END accumulate;

    FUNCTION accumulated(p_fn IN VARCHAR2, p_total IN NUMBER, p_rows IN PLS_INTEGER, p_result IN t_value)
        RETURN t_value
    IS
        l t_value := p_result;
    BEGIN
        IF p_fn IN ('sum', 'count', 'average') THEN
            l := NULL;
            l.kind := 'N';
            l.n := CASE WHEN p_fn <> 'average' THEN p_total WHEN p_rows > 0 THEN p_total / p_rows END;
        END IF;
        l.kind := NVL(l.kind, 'N');
        RETURN l;
    END accumulated;

    -- Totales con ámbito de una consulta: una sola lectura que acumula cada total por la
    -- fila del grupo donde vuelve a cero, en vez de releer la consulta por cada grupo.
    PROCEDURE build_scoped(p_query IN VARCHAR2) IS
        l_names  JSON_KEY_LIST;
        l_def    JSON_OBJECT_T;
        l_list   t_keys;
        l_reset  t_keys;
        l_source t_keys;
        l_fn     t_keys;
        l_cols   VARCHAR2(4000);
        l_rkeys  t_text_map;
        l_rkey   VARCHAR2(4000);
        l_akey   VARCHAR2(4300);
        l_state  t_acc_state;
        l_value  t_value;
        l_row    t_value_map := g_row;
        l_ctx    t_value_map := g_ctx;
        l_fresh  t_flag_map  := g_fresh;
        l_formula_rows t_formula_rows := g_formula_rows;
        l_cursor INTEGER;
        l_desc   DBMS_SQL.DESC_TAB3;
        l_count  INTEGER;
        l_ok     BOOLEAN;
        c_orphan CONSTANT VARCHAR2(1) := CHR(0);
        l_none   t_value;
    BEGIN
        g_sumbuilt(p_query) := TRUE;
        IF g_summaries IS NULL THEN
            RETURN;
        END IF;
        l_names := g_summaries.get_keys;
        FOR i IN 1 .. l_names.COUNT LOOP
            l_def := g_summaries.get_object(l_names(i));
            CONTINUE WHEN l_def.get_string('q') <> p_query OR NOT l_def.has('rq');
            l_cols := scope_cols(p_query, l_def.get_string('rq'));
            CONTINUE WHEN l_cols = '#';
            g_sumcols(l_names(i)) := l_cols;
            l_list(l_list.COUNT + 1) := l_names(i);
            l_reset(l_list.COUNT) := l_def.get_string('rq');
            l_source(l_list.COUNT) := l_def.get_string('s');
            l_fn(l_list.COUNT) := l_def.get_string('f');
        END LOOP;
        IF l_list.COUNT = 0 THEN
            RETURN;
        END IF;
        progress('totales ' || p_query);
        l_cursor := open_query(p_query);
        define_columns(p_query, l_cursor, l_desc, l_count);
        WHILE DBMS_SQL.FETCH_ROWS(l_cursor) > 0 LOOP
            g_row.DELETE;
            read_row(l_cursor, l_desc, l_count, NULL, g_row);
            remember(p_query, g_row);
            CONTINUE WHEN NOT matches_rdf_row(p_query);
            l_rkeys.DELETE;
            FOR i IN 1 .. l_list.COUNT LOOP
                l_rkey := NVL(l_reset(i), CHR(1));
                IF NOT l_rkeys.EXISTS(l_rkey) THEN
                    l_ok := scope_walk(p_query, g_row, l_reset(i), FALSE, l_akey);
                    l_rkeys(l_rkey) := CASE WHEN l_ok THEN NVL(l_akey, CHR(2)) ELSE c_orphan END;
                END IF;
                CONTINUE WHEN l_rkeys(l_rkey) = c_orphan;
                l_akey := l_list(i) || CHR(3) || l_rkeys(l_rkey);
                IF g_sumaccs.EXISTS(l_akey) THEN
                    l_state := g_sumaccs(l_akey);
                ELSE
                    l_state.total := 0; l_state.rows := 0; l_state.result := l_none;
                END IF;
                l_value := value_of(l_source(i));
                accumulate(l_fn(i), l_value, l_state.total, l_state.rows, l_state.result);
                g_sumaccs(l_akey) := l_state;
            END LOOP;
        END LOOP;
        DBMS_SQL.CLOSE_CURSOR(l_cursor);
        g_row := l_row; g_ctx := l_ctx; g_fresh := l_fresh; g_formula_rows := l_formula_rows;
    EXCEPTION
        WHEN OTHERS THEN
            IF DBMS_SQL.IS_OPEN(l_cursor) THEN DBMS_SQL.CLOSE_CURSOR(l_cursor); END IF;
            g_row := l_row; g_ctx := l_ctx; g_fresh := l_fresh; g_formula_rows := l_formula_rows;
            RAISE;
    END build_scoped;

    -- Total de Reports (CS_): recorre su consulta (respetando los Data Links).
    FUNCTION summary(p_name IN VARCHAR2) RETURN t_value IS
        l_def    JSON_OBJECT_T := g_summaries.get_object(p_name);
        l_query  VARCHAR2(128) := l_def.get_string('q');
        l_source VARCHAR2(128) := l_def.get_string('s');
        l_fn     VARCHAR2(30)  := l_def.get_string('f');
        l_scoped BOOLEAN := l_def.has('rq');           -- ámbito: grupo donde el total vuelve a cero
        l_reset  VARCHAR2(128) := CASE WHEN l_def.has('rq') THEN l_def.get_string('rq') END;
        l_cache  BOOLEAN := query_list(l_query, 'refs') IS NULL
                            AND (query_list(l_query, 'filters') IS NULL OR (l_scoped AND l_reset IS NULL));
        l_ckey   VARCHAR2(4300);
        l_row    t_value_map := g_row;
        l_ctx    t_value_map := g_ctx;
        l_fresh  t_flag_map  := g_fresh;
        l_formula_rows t_formula_rows := g_formula_rows;
        l_cursor INTEGER;
        l_desc   DBMS_SQL.DESC_TAB3;
        l_count  INTEGER;
        l_value  t_value;
        l_result t_value;
        l_total  NUMBER := 0;
        l_rows   PLS_INTEGER := 0;
        l_empty  t_value;
    BEGIN
        IF l_scoped AND query_list(l_query, 'refs') IS NULL THEN
            IF NOT g_sumbuilt.EXISTS(l_query) THEN
                build_scoped(l_query);
            END IF;
            IF g_sumcols.EXISTS(p_name) THEN
                l_ckey := p_name || CHR(3) || NVL(current_key(g_sumcols(p_name)), CHR(2));
                IF g_sumaccs.EXISTS(l_ckey) THEN
                    RETURN accumulated(l_fn, g_sumaccs(l_ckey).total, g_sumaccs(l_ckey).rows,
                                       g_sumaccs(l_ckey).result);
                END IF;
                RETURN accumulated(l_fn, 0, 0, l_empty);   -- grupo sin filas
            END IF;
            l_ckey := NULL;
        END IF;
        IF l_cache THEN
            l_ckey := p_name;
        ELSIF l_scoped AND query_list(l_query, 'refs') IS NULL AND g_link_sig.EXISTS(l_reset) THEN
            -- Total de un grupo padre heredado: el mismo para todas sus filas de detalle.
            l_ckey := p_name || CHR(3) || l_reset || CHR(3) || g_link_sig(l_reset);
        END IF;
        IF l_ckey IS NOT NULL AND g_sumcache.EXISTS(l_ckey) THEN
            RETURN g_sumcache(l_ckey);
        END IF;
        l_cursor := open_query(l_query);
        define_columns(l_query, l_cursor, l_desc, l_count);
        WHILE DBMS_SQL.FETCH_ROWS(l_cursor) > 0 LOOP
            g_row.DELETE;
            read_row(l_cursor, l_desc, l_count, NULL, g_row);
            IF CASE WHEN l_scoped THEN in_scope(l_query, g_row, l_reset) ELSE matches(l_query, g_row) END THEN
                remember(l_query, g_row);
                IF matches_rdf_row(l_query) THEN
                    l_value := value_of(l_source);
                    accumulate(l_fn, l_value, l_total, l_rows, l_result);
                END IF;
            END IF;
        END LOOP;
        DBMS_SQL.CLOSE_CURSOR(l_cursor);
        g_row := l_row; g_ctx := l_ctx; g_fresh := l_fresh; g_formula_rows := l_formula_rows;
        l_result := accumulated(l_fn, l_total, l_rows, l_result);
        IF l_ckey IS NOT NULL THEN
            g_sumcache(l_ckey) := l_result;
        END IF;
        RETURN l_result;
    EXCEPTION
        WHEN OTHERS THEN
            IF DBMS_SQL.IS_OPEN(l_cursor) THEN DBMS_SQL.CLOSE_CURSOR(l_cursor); END IF;
            g_row := l_row; g_ctx := l_ctx; g_fresh := l_fresh; g_formula_rows := l_formula_rows;
            RAISE;
    END summary;

    -- Valor de un nombre del reporte: fila actual, fórmula, total, marcador de posición,
    -- parámetro o constante, o columna de otra consulta (se lee su primera fila).
    FUNCTION value_of(p_name IN VARCHAR2) RETURN t_value IS
        l_name   VARCHAR2(261) := UPPER(p_name);
        l        t_value;
        l_by     JSON_ARRAY_T;
        l_ignore t_value;
    BEGIN
        IF g_row.EXISTS(l_name) THEN
            RETURN g_row(l_name);
        END IF;
        IF has_key(g_formulas, l_name) THEN
            IF g_fresh.EXISTS(l_name) AND g_ctx.EXISTS(l_name) THEN
                RETURN g_ctx(l_name);
            END IF;
            RETURN eval_formula(l_name);
        END IF;
        IF has_key(g_summaries, l_name) THEN
            RETURN summary(l_name);
        END IF;
        IF has_key(g_holders, l_name) THEN
            -- Las fórmulas que lo asignan y aún no se calcularon para la fila actual se ejecutan
            -- ahora (TOT_MES := ... en SRW.DO_SQL); si no lo asignan, conserva su valor anterior.
            l_by := g_holders.get_object(l_name).get_array('by');
            FOR i IN 0 .. l_by.get_size - 1 LOOP
                IF NOT g_fresh.EXISTS(l_by.get_string(i)) THEN
                    l_ignore := value_of(l_by.get_string(i));
                END IF;
            END LOOP;
            IF g_ctx.EXISTS(l_name) THEN
                RETURN g_ctx(l_name);
            END IF;
            l.kind := NVL(g_holders.get_object(l_name).get_string('t'), 'T');
            RETURN l;
        END IF;
        IF g_scalars.EXISTS(l_name) THEN
            RETURN g_scalars(l_name);
        END IF;
        IF NOT g_ctx.EXISTS(l_name) AND g_owner.EXISTS(l_name) THEN
            load_scalar_query(g_owner(l_name));
        END IF;
        IF g_ctx.EXISTS(l_name) THEN
            RETURN g_ctx(l_name);
        END IF;
        RAISE_APPLICATION_ERROR(-20732, 'RPT_LAYOUT: no hay valor para ' || l_name
            || '; revise que la consulta devuelva esa columna.');
    END value_of;

    FUNCTION num(p_name IN VARCHAR2) RETURN NUMBER IS
    BEGIN
        RETURN as_number(value_of(p_name));
    END num;

    FUNCTION txt(p_name IN VARCHAR2) RETURN VARCHAR2 IS
    BEGIN
        RETURN as_text(value_of(p_name));
    END txt;

    FUNCTION dat(p_name IN VARCHAR2) RETURN DATE IS
    BEGIN
        RETURN as_date(value_of(p_name));
    END dat;

    PROCEDURE set_num(p_name IN VARCHAR2, p_value IN NUMBER) IS
        l t_value;
    BEGIN
        l.kind := 'N'; l.n := p_value;
        g_ctx(UPPER(p_name)) := l;
    END set_num;

    PROCEDURE set_txt(p_name IN VARCHAR2, p_value IN VARCHAR2) IS
    BEGIN
        g_ctx(UPPER(p_name)) := text_value(p_value);
    END set_txt;

    PROCEDURE set_dat(p_name IN VARCHAR2, p_value IN DATE) IS
        l t_value;
    BEGIN
        l.kind := 'D'; l.d := p_value;
        g_ctx(UPPER(p_name)) := l;
    END set_dat;

    -- Fórmula, total o marcador de posición: value_of lo calcula y carga solo lo que use.
    FUNCTION is_computed(p_name IN VARCHAR2) RETURN BOOLEAN IS
    BEGIN
        RETURN has_key(g_formulas, p_name) OR has_key(g_summaries, p_name) OR has_key(g_holders, p_name);
    END is_computed;

    -- Una fórmula de fila requiere cargar primero su consulta al usarse con FIELD/LABEL_IF.
    -- Las fórmulas globales y los totales conservan su evaluación independiente.
    FUNCTION is_row_formula(p_query IN VARCHAR2, p_name IN VARCHAR2) RETURN BOOLEAN IS
    BEGIN
        IF has_key(g_formulas, p_name) THEN
            IF g_formulas.get_object(p_name).get_string('q') = p_query THEN
                RETURN TRUE;
            END IF;
        END IF;
        RETURN FALSE;
    END is_row_formula;

    -- Sustituye las marcas {{...}} de un texto.
    FUNCTION resolve(p_text IN VARCHAR2) RETURN VARCHAR2 IS
        l_result VARCHAR2(32767);
        l_pos    PLS_INTEGER := 1;
        l_open   PLS_INTEGER;
        l_close  PLS_INTEGER;
        l_token  VARCHAR2(400);
        l_mask   VARCHAR2(200);
        l_bar    PLS_INTEGER;
        l_name   VARCHAR2(261);
        l_dot    PLS_INTEGER;
        l_count  NUMBER;
        l_calc   t_value;
    BEGIN
        IF p_text IS NULL OR INSTR(p_text, '{{') = 0 THEN
            RETURN p_text;
        END IF;
        LOOP
            l_open := INSTR(p_text, '{{', l_pos);
            EXIT WHEN l_open = 0;
            l_close := INSTR(p_text, '}}', l_open);
            EXIT WHEN l_close = 0;
            l_result := l_result || SUBSTR(p_text, l_pos, l_open - l_pos);
            l_token := SUBSTR(p_text, l_open + 2, l_close - l_open - 2);
            l_bar := INSTR(l_token, '|');
            l_mask := NULL;
            IF l_bar > 0 THEN
                l_mask  := SUBSTR(l_token, l_bar + 1);
                l_token := SUBSTR(l_token, 1, l_bar - 1);
            END IF;
            l_token := UPPER(TRIM(l_token));
            IF l_token = 'PAGE' THEN
                l_result := l_result || g_page;
            ELSIF l_token = 'PAGES' THEN
                l_result := l_result || g_pages;
            ELSIF l_token = 'GENERATED_AT' THEN
                l_result := l_result || TO_CHAR(g_now, NVL(l_mask, 'DD/MM/YYYY HH24:MI'));
            ELSIF l_token IN ('REPORT_TITLE', 'APP_USER') THEN
                l_result := l_result || g_values.get_string(l_token);
            ELSIF l_token LIKE 'FIELD:%' THEN
                l_name := SUBSTR(l_token, 7);
                l_dot := INSTR(l_name, '.');
                IF l_dot > 0 AND (NOT is_computed(SUBSTR(l_name, l_dot + 1))
                    OR is_row_formula(SUBSTR(l_name, 1, l_dot - 1), SUBSTR(l_name, l_dot + 1))) THEN
                    load_scalar_query(SUBSTR(l_name, 1, l_dot - 1));
                END IF;
                -- Sin la columna en la consulta: fórmula, total o marcador de posición de Reports.
                l_result := l_result || fmt(null_default(SUBSTR(l_name, l_dot + 1),
                                                CASE WHEN g_scalars.EXISTS(l_name) THEN g_scalars(l_name)
                                                     ELSE value_of(SUBSTR(l_name, l_dot + 1)) END), l_mask);
            ELSIF SUBSTR(l_token, 1, 9) = 'LABEL_IF:' THEN
                l_name := SUBSTR(l_token, 10);
                l_dot := INSTR(l_name, '.');
                IF l_dot > 0 AND (NOT is_computed(SUBSTR(l_name, l_dot + 1))
                    OR is_row_formula(SUBSTR(l_name, 1, l_dot - 1), SUBSTR(l_name, l_dot + 1))) THEN
                    load_scalar_query(SUBSTR(l_name, 1, l_dot - 1));
                END IF;
                -- Con el «Valor si es nulo» de Reports, como FIELD: el rótulo sale si el campo imprime algo.
                IF TRIM(fmt(null_default(SUBSTR(l_name, l_dot + 1),
                                         CASE WHEN g_scalars.EXISTS(l_name) THEN g_scalars(l_name)
                                              ELSE value_of(SUBSTR(l_name, l_dot + 1)) END), NULL)) IS NOT NULL THEN
                    l_result := l_result || l_mask;
                END IF;
            ELSIF l_token LIKE 'COLUMN:%' THEN
                l_name := SUBSTR(l_token, 8);
                l_result := l_result || fmt(null_default(SUBSTR(l_name, INSTR(l_name, '.') + 1),
                                                value_of(SUBSTR(l_name, INSTR(l_name, '.') + 1))), l_mask);
            ELSIF l_token LIKE 'SUM:%' THEN
                l_name := SUBSTR(SUBSTR(l_token, 5), INSTR(SUBSTR(l_token, 5), '.') + 1);
                l_result := l_result || fmt(null_default(l_name, CASE WHEN g_sums.EXISTS(l_name) THEN g_sums(l_name)
                                                                      ELSE value_of(l_name) END), l_mask);
            ELSIF l_token LIKE 'AVG:%' OR l_token LIKE 'COUNT:%' THEN
                -- Promedio y conteo de los valores no nulos de la columna, con el mismo ámbito
                -- que {{SUM:}}: la tabla, el grupo que se abre o el grupo que se cierra.
                l_name := SUBSTR(l_token, INSTR(l_token, ':') + 1);
                l_name := SUBSTR(l_name, INSTR(l_name, '.') + 1);
                l_count := CASE WHEN g_sums.EXISTS(l_name || c_cnt) THEN g_sums(l_name || c_cnt).n ELSE 0 END;
                l_calc.kind := 'N';
                IF l_token LIKE 'COUNT:%' THEN
                    l_calc.n := NVL(l_count, 0);
                    l_result := l_result || fmt(l_calc, l_mask);
                ELSE
                    l_calc.n := CASE WHEN l_count > 0 AND g_sums.EXISTS(l_name) THEN g_sums(l_name).n / l_count END;
                    l_result := l_result || fmt(null_default(l_name, l_calc), l_mask);
                END IF;
            ELSE
                RAISE_APPLICATION_ERROR(-20733, 'RPT_LAYOUT: marca desconocida {{' || l_token || '}}.');
            END IF;
            l_pos := l_close + 2;
        END LOOP;
        RETURN l_result || SUBSTR(p_text, l_pos);
    END resolve;

    -- {{SHOW_IF_NONZERO:Q.A, Q.B}} en un párrafo fuera de las tablas de datos: el párrafo se imprime si
    -- alguna columna tiene valor (con su «Valor si es nulo») distinto de 0. Cada columna se lee
    -- como {{FIELD:}}: primera fila de su consulta, o la fórmula o el total de Reports.
    FUNCTION para_shown(p_list IN VARCHAR2) RETURN BOOLEAN IS
        l_pos   PLS_INTEGER := 1;
        l_next  PLS_INTEGER;
        l_name  VARCHAR2(261);
        l_dot   PLS_INTEGER;
        l_value t_value;
    BEGIN
        IF p_list IS NULL THEN
            RETURN TRUE;
        END IF;
        LOOP
            l_next := INSTR(p_list, ',', l_pos);
            l_name := UPPER(TRIM(CASE WHEN l_next = 0 THEN SUBSTR(p_list, l_pos)
                                      ELSE SUBSTR(p_list, l_pos, l_next - l_pos) END));
            l_dot := INSTR(l_name, '.');
            IF l_dot > 0 AND (NOT is_computed(SUBSTR(l_name, l_dot + 1))
                OR is_row_formula(SUBSTR(l_name, 1, l_dot - 1), SUBSTR(l_name, l_dot + 1))) THEN
                load_scalar_query(SUBSTR(l_name, 1, l_dot - 1));
            END IF;
            l_value := null_default(SUBSTR(l_name, l_dot + 1),
                                    CASE WHEN g_scalars.EXISTS(l_name) THEN g_scalars(l_name)
                                         ELSE value_of(SUBSTR(l_name, l_dot + 1)) END);
            IF (l_value.n IS NOT NULL AND l_value.n <> 0) OR l_value.d IS NOT NULL
               OR (l_value.n IS NULL AND l_value.d IS NULL AND TRIM(l_value.t) IS NOT NULL
                   AND NVL(l_value.kind, 'T') <> 'N') THEN
                RETURN TRUE;
            END IF;
            EXIT WHEN l_next = 0;
            l_pos := l_next + 1;
        END LOOP;
        RETURN FALSE;
    END para_shown;

    -- ------------------------ Carga del diseño JSON ------------------------
    -- El layout JSON se convierte una vez por render en los registros g_runs .. g_blists.
    -- Cada campo se lee con el mismo método JSON que antes se usaba al medir o dibujar
    -- (get_number, get_string o has): los valores, NULL incluido, son los mismos y el PDF
    -- sale igual. Desde aquí, medir y dibujar no vuelve a llamar a JSON_OBJECT_T/JSON_ARRAY_T.
    FUNCTION to_keys(p_cols IN JSON_ARRAY_T) RETURN r_keys IS
        l r_keys;
    BEGIN
        l.ok := p_cols IS NOT NULL;
        IF l.ok THEN
            FOR i IN 0 .. p_cols.get_size - 1 LOOP
                l.k(i) := p_cols.get_string(i);
            END LOOP;
        END IF;
        RETURN l;
    END to_keys;

    FUNCTION to_nums(p_list IN JSON_ARRAY_T) RETURN t_nums IS
        l t_nums;
    BEGIN
        IF p_list IS NOT NULL THEN
            FOR i IN 0 .. p_list.get_size - 1 LOOP
                l(i) := p_list.get_number(i);
            END LOOP;
        END IF;
        RETURN l;
    END to_nums;

    -- Como get_number(i) de un arreglo JSON: fuera del arreglo es NULL.
    FUNCTION num_at(p_list IN t_nums, p_index IN PLS_INTEGER) RETURN NUMBER IS
    BEGIN
        IF p_list.EXISTS(p_index) THEN
            RETURN p_list(p_index);
        END IF;
        RETURN NULL;
    END num_at;

    FUNCTION side(p_borders IN JSON_OBJECT_T, p_key IN VARCHAR2) RETURN JSON_ARRAY_T IS
    BEGIN
        IF p_borders IS NULL OR NOT p_borders.has(p_key) OR p_borders.get(p_key).is_null THEN
            RETURN NULL;
        END IF;
        RETURN p_borders.get_array(p_key);
    END side;

    -- Un lado del borde de una celda, con las mismas condiciones con que se dibuja.
    FUNCTION load_side(p_borders IN JSON_OBJECT_T, p_key IN VARCHAR2) RETURN r_side IS
        l_spec JSON_ARRAY_T := side(p_borders, p_key);
        l      r_side;
    BEGIN
        l.ok := l_spec IS NOT NULL AND l_spec.get_size IN (2, 3);
        IF l.ok THEN
            l.w  := l_spec.get_number(0);
            l.c  := l_spec.get_string(1);
            l.st := CASE WHEN l_spec.get_size = 3 THEN l_spec.get_string(2) ELSE 'single' END;
        END IF;
        RETURN l;
    END load_side;

    -- Párrafo: sus líneas quedan seguidas en g_lines y los textos de cada línea en g_runs.
    FUNCTION load_para(p_para IN JSON_OBJECT_T) RETURN PLS_INTEGER IS
        l_lines JSON_ARRAY_T := p_para.get_array('ln');
        l_images JSON_ARRAY_T := p_para.get_array('im');
        l_line  JSON_ARRAY_T;
        l_item  JSON_OBJECT_T;
        l       r_para;
        l_ln    r_line;
        l_run   r_run;
        l_picture r_picture;
        l_id    PLS_INTEGER;
    BEGIN
        l.al := p_para.get_string('al');
        l.bf := p_para.get_number('bf');
        l.af := p_para.get_number('af');
        l.es := p_para.get_number('es');
        -- Sangría de Word (mm): sin la clave, 0.
        l.li := CASE WHEN p_para.has('li') THEN p_para.get_number('li') ELSE 0 END;
        l.ri := CASE WHEN p_para.has('ri') THEN p_para.get_number('ri') ELSE 0 END;
        l.fi := CASE WHEN p_para.has('fi') THEN p_para.get_number('fi') ELSE 0 END;
        IF p_para.has('si') THEN
            l_line := p_para.get_array('si');
            FOR i IN 0 .. l_line.get_size - 1 LOOP
                l.si := l.si || CASE WHEN i > 0 THEN ',' END || l_line.get_string(i);
            END LOOP;
        END IF;
        l.ini := g_lines.COUNT;
        l.cnt := CASE WHEN l_lines IS NULL THEN 0 ELSE l_lines.get_size END;
        FOR i IN 0 .. l.cnt - 1 LOOP
            l_line := TREAT(l_lines.get(i) AS JSON_ARRAY_T);
            l_ln.ini := g_runs.COUNT;
            l_ln.cnt := l_line.get_size;
            FOR j IN 0 .. l_ln.cnt - 1 LOOP
                l_item := TREAT(l_line.get(j) AS JSON_OBJECT_T);
                l_run.t := l_item.get_string('t');
                l_run.f := l_item.get_number('f');
                l_run.s := l_item.get_number('s');
                l_run.c := l_item.get_string('c');
                l_run.u := l_item.has('u');
                l_run.x := l_item.has('x');
                l_run.img := CASE WHEN l_item.has('img') THEN l_item.get_string('img') END;
                l_run.iw := CASE WHEN l_run.img IS NOT NULL THEN l_item.get_number('w') END;
                l_run.ih := CASE WHEN l_run.img IS NOT NULL THEN l_item.get_number('h') END;
                g_runs(g_runs.COUNT) := l_run;
            END LOOP;
            g_lines(g_lines.COUNT) := l_ln;
        END LOOP;
        l.im_ini := g_pictures.COUNT;
        l.im_cnt := CASE WHEN l_images IS NULL THEN 0 ELSE l_images.get_size END;
        FOR i IN 0 .. l.im_cnt - 1 LOOP
            l_item := TREAT(l_images.get(i) AS JSON_OBJECT_T);
            l_picture.img := l_item.get_string('img');
            l_picture.w := l_item.get_number('w');
            l_picture.h := l_item.get_number('h');
            l_picture.z := l_item.get_string('z');
            l_picture.hr := l_item.get_string('hr');
            l_picture.vr := l_item.get_string('vr');
            l_picture.hx := CASE WHEN l_item.has('hx') THEN l_item.get_number('hx') END;
            l_picture.vy := CASE WHEN l_item.has('vy') THEN l_item.get_number('vy') END;
            l_picture.ha := CASE WHEN l_item.has('ha') THEN l_item.get_string('ha') END;
            l_picture.va := CASE WHEN l_item.has('va') THEN l_item.get_string('va') END;
            g_pictures(g_pictures.COUNT) := l_picture;
        END LOOP;
        l_id := g_paras.COUNT;
        g_paras(l_id) := l;
        RETURN l_id;
    END load_para;

    -- Celda: sus párrafos quedan seguidos en g_paras.
    FUNCTION load_cell(p_cell IN JSON_OBJECT_T) RETURN r_cell IS
        l        r_cell;
        l_paras  JSON_ARRAY_T := p_cell.get_array('ps');
        l_border JSON_OBJECT_T;
        l_ignore PLS_INTEGER;
    BEGIN
        l.c    := p_cell.get_number('c');
        l.sp   := p_cell.get_number('sp');
        l.fl   := p_cell.has('fl') AND NOT p_cell.get('fl').is_null;
        IF l.fl THEN
            l.flc := p_cell.get_string('fl');
        END IF;
        l.va   := p_cell.get_string('va');
        l.clip := p_cell.has('clip');
        l.rs   := p_cell.has('rs');
        IF l.rs THEN
            l.rsn := p_cell.get_number('rs');
        END IF;
        l.b    := p_cell.has('b');
        IF l.b THEN
            l_border := p_cell.get_object('b');
            l.bt := load_side(l_border, 't');
            l.bb := load_side(l_border, 'b');
            l.bl := load_side(l_border, 'l');
            l.br := load_side(l_border, 'r');
        END IF;
        l.ini := g_paras.COUNT;
        l.cnt := CASE WHEN l_paras IS NULL THEN 0 ELSE l_paras.get_size END;
        FOR k IN 0 .. l.cnt - 1 LOOP
            l_ignore := load_para(TREAT(l_paras.get(k) AS JSON_OBJECT_T));
        END LOOP;
        RETURN l;
    END load_cell;

    -- Fila: sus celdas quedan seguidas en g_cells.
    FUNCTION load_row(p_row IN JSON_OBJECT_T) RETURN PLS_INTEGER IS
        l       r_trow;
        l_cells JSON_ARRAY_T := p_row.get_array('cs');
        l_cell  r_cell;
        l_id    PLS_INTEGER;
    BEGIN
        l.h  := p_row.get_number('h');
        l.hr := p_row.get_string('hr');
        l.kr := p_row.has('kr');
        IF l.kr THEN
            l.krn := p_row.get_number('kr');
        END IF;
        l.hg := p_row.has('g');
        l.g  := to_keys(CASE WHEN l.hg THEN p_row.get_array('g') END);
        l.gh := p_row.has('gh');
        l.gr := p_row.has('gr');
        l.ho := p_row.has('ho');
        l.hrep := p_row.has('hrep');
        l.hx := p_row.has('hx');
        l.se := p_row.has('se');
        IF l.se THEN
            l.sen := p_row.get_string('se');
        END IF;
        l.ini := g_cells.COUNT;
        l.cnt := CASE WHEN l_cells IS NULL THEN 0 ELSE l_cells.get_size END;
        FOR i IN 0 .. l.cnt - 1 LOOP
            l_cell := load_cell(TREAT(l_cells.get(i) AS JSON_OBJECT_T));
            g_cells(g_cells.COUNT) := l_cell;
        END LOOP;
        l_id := g_trows.COUNT;
        g_trows(l_id) := l;
        RETURN l_id;
    END load_row;

    FUNCTION load_rows(p_rows IN JSON_ARRAY_T) RETURN t_list IS
        l t_list;
    BEGIN
        IF p_rows IS NOT NULL THEN
            FOR i IN 0 .. p_rows.get_size - 1 LOOP
                l(i) := load_row(TREAT(p_rows.get(i) AS JSON_OBJECT_T));
            END LOOP;
        END IF;
        RETURN l;
    END load_rows;

    FUNCTION load_table(p_table IN JSON_OBJECT_T) RETURN PLS_INTEGER;
    FUNCTION load_blocks(p_blocks IN JSON_ARRAY_T) RETURN PLS_INTEGER;

    -- Cierre de grupo ('gf' o cada uno de 'gfs').
    FUNCTION load_footer(p_def IN JSON_OBJECT_T, p_nested IN BOOLEAN := FALSE) RETURN PLS_INTEGER IS
        l    r_footer;
        l_id PLS_INTEGER;
    BEGIN
        l.g  := to_keys(p_def.get_array('g'));
        l.nb := CASE WHEN p_nested THEN NOT p_def.has('br') ELSE p_def.has('nb') END;
        l.hx := p_def.has('hx');
        l.rs := load_rows(p_def.get_array('rs'));
        l.bl := p_def.has('bl');
        IF l.bl THEN
            l.bln := load_blocks(p_def.get_array('bl'));
        END IF;
        IF p_def.has('tb') THEN
            l.tb := load_table(p_def.get_object('tb'));
        END IF;
        IF p_def.has('before_bottom') THEN
            l.bb := load_table(p_def.get_object('before_bottom'));
        END IF;
        l_id := g_footers.COUNT;
        g_footers(l_id) := l;
        RETURN l_id;
    END load_footer;

    -- Tabla de maquetación ('G'), tabla de datos ('D') o bloque de filas de un cierre.
    FUNCTION load_table(p_table IN JSON_OBJECT_T) RETURN PLS_INTEGER IS
        l      r_table;
        l_obj  JSON_OBJECT_T;
        l_list JSON_ARRAY_T;
        l_id   PLS_INTEGER;
    BEGIN
        IF p_table IS NULL THEN
            RETURN NULL;
        END IF;
        l.x  := p_table.get_number('x');
        l.w  := to_nums(p_table.get_array('w'));
        l.pd := to_nums(p_table.get_array('pd'));
        l.q  := p_table.get_string('q');
        l.rs := load_rows(p_table.get_array('rs'));
        l.hd := load_rows(p_table.get_array('hd'));
        l.ft := load_rows(p_table.get_array('ft'));
        l_obj := p_table.get_object('bd');
        IF l_obj IS NOT NULL THEN
            l.bd := load_row(l_obj);
        END IF;
        l_list := p_table.get_array('sm');
        IF l_list IS NOT NULL THEN
            FOR i IN 0 .. l_list.get_size - 1 LOOP
                l.sm(i) := l_list.get_string(i);
            END LOOP;
        END IF;
        l.he := p_table.has('he');
        l.hs := p_table.has('hs');
        l.vb := p_table.has('vb');
        l.vg := p_table.has('vg');
        l.vh := p_table.has('vh');
        l.vis := CASE WHEN p_table.has('vis') THEN p_table.get_array('vis') END;
        l.gt  := CASE WHEN p_table.has('gt') THEN p_table.get_array('gt') END;
        IF p_table.has('gf') THEN
            l_obj := p_table.get_object('gf');
            IF l_obj IS NOT NULL THEN
                l.gf := load_footer(l_obj);
            END IF;
        END IF;
        l.hgfs := p_table.has('gfs');
        l_list := CASE WHEN l.hgfs THEN p_table.get_array('gfs') END;
        IF l_list IS NOT NULL THEN
            FOR i IN 0 .. l_list.get_size - 1 LOOP
                l.gfs(i) := load_footer(TREAT(l_list.get(i) AS JSON_OBJECT_T), p_nested => TRUE);
            END LOOP;
        END IF;
        l_id := g_tables.COUNT;
        g_tables(l_id) := l;
        RETURN l_id;
    END load_table;

    FUNCTION load_block(p_block IN JSON_OBJECT_T) RETURN PLS_INTEGER IS
        l      r_block;
        l_side JSON_OBJECT_T;
        l_id   PLS_INTEGER;
    BEGIN
        l.k    := p_block.get_string('k');
        l.skip := p_block.has('bottom_only') OR p_block.has('group_only');
        l.kg   := p_block.has('kg');
        IF l.kg THEN
            l.kgn := p_block.get_number('kg');
        END IF;
        l.side := p_block.has('side');
        IF l.side THEN
            l_side := p_block.get_object('side');
            l.s_start  := l_side.has('start');
            l.s_end    := l_side.has('end');
            l.s_lane   := l_side.get_number('lane');
            l.s_id     := l_side.get_string('id');
            l.s_after  := l_side.get_string('after');
            l.s_x      := l_side.get_number('x');
            l.s_width  := l_side.get_number('width');
            l.s_before := l_side.get_number('before');
            l.s_tail   := l_side.get_number('tail');
        END IF;
        IF l.k = 'P' THEN
            l.para := load_para(p_block);
        ELSIF l.k IN ('G', 'D') THEN
            l.tbl := load_table(p_block);
        END IF;
        l_id := g_blocks.COUNT;
        g_blocks(l_id) := l;
        RETURN l_id;
    END load_block;

    -- Lista de bloques (encabezado, cuerpo, pie, bloque inferior o 'bl' de un cierre).
    FUNCTION load_blocks(p_blocks IN JSON_ARRAY_T) RETURN PLS_INTEGER IS
        l    t_list;
        l_id PLS_INTEGER;
    BEGIN
        IF p_blocks IS NOT NULL THEN
            FOR i IN 0 .. p_blocks.get_size - 1 LOOP
                l(i) := load_block(TREAT(p_blocks.get(i) AS JSON_OBJECT_T));
            END LOOP;
        END IF;
        l_id := g_blists.COUNT;
        g_blists(l_id) := l;
        RETURN l_id;
    END load_blocks;

    PROCEDURE clear_layout IS
    BEGIN
        g_runs.DELETE;
        g_pictures.DELETE;
        g_lines.DELETE;
        g_paras.DELETE;
        g_cells.DELETE;
        g_trows.DELETE;
        g_footers.DELETE;
        g_tables.DELETE;
        g_blocks.DELETE;
        g_blists.DELETE;
        g_plays.DELETE;
        g_play_lines.DELETE;
        g_play_frags.DELETE;
        g_record := FALSE;
        g_replay := FALSE;
    END clear_layout;

    -- ------------------------ Medidas y dibujo ------------------------
    -- Número de imagen en RPT_PDF del archivo estático p_name (ya resuelto), o 0 si la aplicación
    -- no lo tiene: entonces se dibuja su lugar con el nombre (missing_image), sin detener el reporte.
    FUNCTION static_image(p_name IN VARCHAR2) RETURN PLS_INTEGER IS
        l_name VARCHAR2(4000) := p_name;
        l_app_id NUMBER;
        l_data BLOB;
    BEGIN
        IF l_name IS NULL OR LENGTH(l_name) > 255 THEN
            RAISE_APPLICATION_ERROR(-20740, 'RPT_LAYOUT: nombre de imagen estática vacío o demasiado largo.');
        END IF;
        IF g_image_ids.EXISTS(l_name) THEN
            RETURN g_image_ids(l_name);
        END IF;
        l_app_id := TO_NUMBER(v('APP_ID'));
        IF l_app_id IS NULL THEN
            RAISE_APPLICATION_ERROR(-20740, 'RPT_LAYOUT: las imágenes static: requieren una aplicación APEX activa.');
        END IF;
        BEGIN
            SELECT file_content INTO l_data
              FROM apex_application_static_files
             WHERE application_id = l_app_id AND file_name = l_name;
        EXCEPTION
            WHEN NO_DATA_FOUND THEN
                g_image_ids(l_name) := 0;
                RETURN 0;
        END;
        g_image_ids(l_name) := rpt_pdf.add_image(l_data);
        RETURN g_image_ids(l_name);
    END static_image;

    PROCEDURE draw_image(p_name IN VARCHAR2, p_x IN NUMBER, p_y IN NUMBER, p_w IN NUMBER, p_h IN NUMBER,
                         p_mode IN VARCHAR2 DEFAULT 'N') IS
        l_name VARCHAR2(4000) := TRIM(resolve(p_name));
        l_id   PLS_INTEGER := static_image(l_name);
    BEGIN
        IF l_id > 0 THEN
            rpt_pdf.image(l_id, p_x, p_y, p_w, p_h, p_mode);
        ELSE
            rpt_pdf.missing_image(p_x, p_y, p_w, p_h, l_name);
        END IF;
    END draw_image;

    FUNCTION placed(p_base IN NUMBER, p_span IN NUMBER, p_size IN NUMBER,
                    p_offset IN NUMBER, p_align IN VARCHAR2) RETURN NUMBER IS
    BEGIN
        IF p_offset IS NOT NULL THEN RETURN p_base + p_offset; END IF;
        RETURN p_base + CASE p_align WHEN 'C' THEN (p_span - p_size) / 2
                                   WHEN 'R' THEN p_span - p_size
                                   WHEN 'B' THEN p_span - p_size ELSE 0 END;
    END placed;

    PROCEDURE floating_images(p_para IN PLS_INTEGER, p_x IN NUMBER, p_y IN NUMBER,
                              p_w IN NUMBER, p_h IN NUMBER) IS
        l_pic r_picture;
        l_x_base NUMBER;
        l_x_span NUMBER;
        l_y_base NUMBER;
        l_y_span NUMBER;
    BEGIN
        FOR i IN 0 .. g_paras(p_para).im_cnt - 1 LOOP
            l_pic := g_pictures(g_paras(p_para).im_ini + i);
            CASE l_pic.hr
                WHEN 'C' THEN l_x_base := p_x; l_x_span := p_w;
                WHEN 'M' THEN l_x_base := g_left; l_x_span := g_width;
                ELSE l_x_base := 0; l_x_span := g_page_w;
            END CASE;
            CASE l_pic.vr
                WHEN 'P' THEN l_y_base := p_y; l_y_span := p_h;
                WHEN 'M' THEN l_y_base := g_margin_top;
                              l_y_span := g_page_h - g_margin_top - g_margin_bottom;
                ELSE l_y_base := 0; l_y_span := g_page_h;
            END CASE;
            draw_image(l_pic.img,
                placed(l_x_base, l_x_span, l_pic.w, l_pic.hx, l_pic.ha),
                placed(l_y_base, l_y_span, l_pic.h, l_pic.vy, l_pic.va),
                l_pic.w, l_pic.h, CASE l_pic.z WHEN 'B' THEN 'B' ELSE 'M' END);
        END LOOP;
    END floating_images;

    FUNCTION line_height(p_line IN PLS_INTEGER, p_empty_size IN NUMBER) RETURN NUMBER IS
        l_max NUMBER := 0;
        l_image NUMBER := 0;
    BEGIN
        FOR i IN 0 .. g_lines(p_line).cnt - 1 LOOP
            l_max := GREATEST(l_max, NVL(g_runs(g_lines(p_line).ini + i).s, 0));
            l_image := GREATEST(l_image, NVL(g_runs(g_lines(p_line).ini + i).ih, 0));
        END LOOP;
        IF l_max = 0 THEN
            l_max := NVL(p_empty_size, 8);
        END IF;
        RETURN GREATEST(l_max * 1.2 * c_pt_to_mm, l_image);
    END line_height;

    -- Párrafo: ajusta el texto ya resuelto al ancho disponible antes de medirlo o dibujarlo.
    FUNCTION paragraph(
        p_para IN PLS_INTEGER, p_x IN NUMBER, p_y IN NUMBER, p_w IN NUMBER, p_draw IN BOOLEAN,
        p_clip IN BOOLEAN DEFAULT FALSE
    ) RETURN NUMBER IS
        l_first_line  PLS_INTEGER := g_paras(p_para).ini;
        l_line_count  PLS_INTEGER := g_paras(p_para).cnt;
        l_line        PLS_INTEGER;                 -- línea actual (g_lines)
        l_run         PLS_INTEGER;                 -- texto actual (g_runs)
        l_fragments   t_frags;
        l_count       PLS_INTEGER := 0;
        l_y           NUMBER := p_y + NVL(g_paras(p_para).bf, 0);
        l_h           NUMBER;
        l_x           NUMBER;
        l_w           NUMBER := 0;
        -- Sangría de Word (mm): antes del texto, después del texto y de la primera línea.
        l_li          NUMBER := g_paras(p_para).li;
        l_ri          NUMBER := g_paras(p_para).ri;
        l_fi          NUMBER := g_paras(p_para).fi;
        l_first       BOOLEAN := TRUE;
        l_limit       NUMBER := GREATEST(NVL(p_w, 0) - l_li - l_ri - l_fi, 0.1);
        l_text        VARCHAR2(32767);
        l_piece       VARCHAR2(32767);
        l_pending     VARCHAR2(32767);
        l_pending_run PLS_INTEGER;
        l_pos         PLS_INTEGER;
        l_end         PLS_INTEGER;
        l_space       BOOLEAN;
        l_gap_w       NUMBER;
        l_piece_w     NUMBER;
        l_full        BOOLEAN;
        l_visible     BOOLEAN := FALSE;
        l_markers     BOOLEAN := FALSE;
        -- Textos ya resueltos al revisar si el párrafo es visible: no se resuelven otra vez.
        TYPE t_texts IS TABLE OF VARCHAR2(32767) INDEX BY PLS_INTEGER;
        l_resolved    t_texts;
        -- Medición que se guarda para dibujar después sin repetirla (ver g_plays).
        l_rec         BOOLEAN := g_record AND NOT p_draw;
        l_rec_c1      PLS_INTEGER := g_play_lines.COUNT + 1;
        l_tail        PLS_INTEGER;               -- última fuente medida sin dibujar después
        l_play        r_play;

        FUNCTION width_of(p_run IN PLS_INTEGER, p_text IN VARCHAR2) RETURN NUMBER IS
        BEGIN
            l_tail := p_run;
            rpt_pdf.set_font(g_runs(p_run).f, g_runs(p_run).s);
            RETURN rpt_pdf.text_width_mm(p_text);
        END width_of;

        PROCEDURE add_piece(p_text IN VARCHAR2, p_run_index IN PLS_INTEGER, p_width IN NUMBER) IS
        BEGIN
            IF p_text IS NULL THEN RETURN; END IF;
            IF l_count > 0 AND l_fragments(l_count).run_index = p_run_index THEN
                l_fragments(l_count).txt := l_fragments(l_count).txt || p_text;
                l_fragments(l_count).width_mm := l_fragments(l_count).width_mm + p_width;
            ELSE
                l_count := l_count + 1;
                l_fragments(l_count).txt := p_text;
                l_fragments(l_count).run_index := p_run_index;
                l_fragments(l_count).width_mm := p_width;
            END IF;
            l_w := l_w + p_width;
        END add_piece;

        PROCEDURE add_image_piece(p_run_index IN PLS_INTEGER, p_width IN NUMBER) IS
        BEGIN
            l_count := l_count + 1;
            l_fragments(l_count).txt := NULL;
            l_fragments(l_count).run_index := p_run_index;
            l_fragments(l_count).width_mm := p_width;
            l_w := l_w + p_width;
        END add_image_piece;

        PROCEDURE finish_line IS
            l_part PLS_INTEGER;
            l_part_w NUMBER;
            l_n PLS_INTEGER;
        BEGIN
            IF l_rec THEN
                l_n := g_play_lines.COUNT + 1;
                g_play_lines(l_n).line := l_line;
                g_play_lines(l_n).h := l_h;
                g_play_lines(l_n).w := l_w;
                g_play_lines(l_n).f1 := g_play_frags.COUNT + 1;
                FOR j IN 1 .. l_count LOOP
                    g_play_frags(g_play_frags.COUNT + 1) := l_fragments(j);
                END LOOP;
                g_play_lines(l_n).fn := g_play_frags.COUNT;
            END IF;
            IF l_count > 0 THEN
                l_tail := NULL;                      -- al dibujar, la fuente queda la del texto
            END IF;
            IF p_draw AND l_count > 0 THEN
                l_x := CASE g_paras(p_para).al
                    WHEN 'R' THEN p_x + p_w - l_ri - l_w
                    WHEN 'C' THEN p_x + l_li + CASE WHEN l_first THEN l_fi ELSE 0 END + (l_limit - l_w) / 2
                    ELSE p_x + l_li + CASE WHEN l_first THEN l_fi ELSE 0 END
                END;
                FOR j IN 1 .. l_count LOOP
                    l_part := g_lines(l_line).ini + l_fragments(j).run_index;
                    l_part_w := l_fragments(j).width_mm;
                    IF g_runs(l_part).img IS NOT NULL THEN
                        draw_image(g_runs(l_part).img, l_x,
                            l_y + GREATEST(l_h - g_runs(l_part).ih, 0),
                            g_runs(l_part).iw, g_runs(l_part).ih);
                    ELSE
                        rpt_pdf.set_font(g_runs(l_part).f, g_runs(l_part).s);
                        rpt_pdf.set_text_color(NVL(g_runs(l_part).c, '000000'));
                        rpt_pdf.text(l_x, l_y + l_h * 0.78, l_fragments(j).txt);
                        IF l_part_w > 0 AND g_runs(l_part).u THEN
                            rpt_pdf.line(l_x, l_y + l_h * 0.78 + g_runs(l_part).s * 0.12 * c_pt_to_mm,
                                         l_x + l_part_w, l_y + l_h * 0.78 + g_runs(l_part).s * 0.12 * c_pt_to_mm,
                                         g_runs(l_part).s / 16, NVL(g_runs(l_part).c, '000000'));
                        END IF;
                        IF l_part_w > 0 AND g_runs(l_part).x THEN
                            rpt_pdf.line(l_x, l_y + l_h * 0.78 - g_runs(l_part).s * 0.3 * c_pt_to_mm,
                                         l_x + l_part_w, l_y + l_h * 0.78 - g_runs(l_part).s * 0.3 * c_pt_to_mm,
                                         g_runs(l_part).s / 16, NVL(g_runs(l_part).c, '000000'));
                        END IF;
                    END IF;
                    l_x := l_x + l_part_w;
                END LOOP;
            END IF;
            l_y := l_y + l_h;
            l_fragments.DELETE;
            l_count := 0;
            l_w := 0;
            IF l_first THEN                            -- la sangría de primera línea ya se usó
                l_first := FALSE;
                l_limit := GREATEST(NVL(p_w, 0) - l_li - l_ri, 0.1);
            END IF;
        END finish_line;

        PROCEDURE keep_play(p_empty IN BOOLEAN) IS
        BEGIN
            IF l_rec THEN
                l_play.w := p_w;
                l_play.clip := NVL(p_clip, FALSE);
                l_play.empty := p_empty;
                l_play.c1 := l_rec_c1;
                l_play.cn := g_play_lines.COUNT;
                l_play.tail := l_tail;
                g_plays(p_para) := l_play;
            END IF;
        END keep_play;
    BEGIN
        -- La misma fila se acaba de medir con este ancho: se dibujan las líneas guardadas, en el
        -- mismo orden y con los mismos cálculos de posición (finish_line).
        IF p_draw AND g_replay AND g_plays.EXISTS(p_para) THEN
            l_play := g_plays(p_para);
            IF l_play.w = p_w AND l_play.clip = NVL(p_clip, FALSE) THEN
                IF l_play.empty THEN
                    RETURN 0;
                END IF;
                FOR c IN l_play.c1 .. l_play.cn LOOP
                    l_line := g_play_lines(c).line;
                    l_h := g_play_lines(c).h;
                    FOR f IN g_play_lines(c).f1 .. g_play_lines(c).fn LOOP
                        l_count := l_count + 1;
                        l_fragments(l_count) := g_play_frags(f);
                    END LOOP;
                    l_w := g_play_lines(c).w;
                    finish_line;
                END LOOP;
                IF l_play.tail IS NOT NULL THEN
                    rpt_pdf.set_font(g_runs(l_play.tail).f, g_runs(l_play.tail).s);
                END IF;
                floating_images(p_para, p_x, p_y, p_w, l_y - p_y);
                RETURN l_y + NVL(g_paras(p_para).af, 0) - p_y;
            END IF;
        END IF;
        -- {{SHOW_IF_NONZERO}} del párrafo: si ninguna columna tiene valor distinto de 0, no ocupa alto.
        IF g_paras(p_para).si IS NOT NULL AND NOT para_shown(g_paras(p_para).si) THEN
            keep_play(TRUE);
            RETURN 0;
        END IF;
        -- Un párrafo de solo marcadores que quedan vacíos no ocupa alto (un campo sin dato no
        -- deja un hueco). Un párrafo en blanco del Word, en cambio, es un espacio a propósito
        -- (por ejemplo entre dos tablas) y conserva su alto.
        IF g_paras(p_para).im_cnt > 0 THEN l_visible := TRUE; END IF;
        FOR i IN 0 .. l_line_count - 1 LOOP
            l_line := l_first_line + i;
            FOR j IN 0 .. g_lines(l_line).cnt - 1 LOOP
                l_run := g_lines(l_line).ini + j;
                IF g_runs(l_run).img IS NOT NULL THEN
                    l_visible := TRUE;
                    EXIT;
                END IF;
                IF INSTR(g_runs(l_run).t, '{{') > 0 THEN
                    l_markers := TRUE;
                END IF;
                l_resolved(i * 10000 + j) := resolve(g_runs(l_run).t);
                IF TRIM(l_resolved(i * 10000 + j)) IS NOT NULL THEN
                    l_visible := TRUE;
                    EXIT;
                END IF;
            END LOOP;
            EXIT WHEN l_visible;
        END LOOP;
        IF NOT l_visible AND l_markers THEN
            keep_play(TRUE);
            RETURN 0;
        END IF;
        FOR i IN 0 .. l_line_count - 1 LOOP
            l_line := l_first_line + i;
            l_h := line_height(l_line, g_paras(p_para).es);
            l_pending := NULL;
            l_pending_run := NULL;
            l_full := FALSE;
            FOR j IN 0 .. g_lines(l_line).cnt - 1 LOOP
                l_run := g_lines(l_line).ini + j;
                IF g_runs(l_run).img IS NOT NULL THEN
                    IF l_w > 0 AND l_w + g_runs(l_run).iw > l_limit THEN
                        finish_line;
                    END IF;
                    add_image_piece(j, g_runs(l_run).iw);
                    CONTINUE;
                END IF;
                IF l_resolved.EXISTS(i * 10000 + j) THEN
                    l_text := l_resolved(i * 10000 + j);
                ELSE
                    l_text := resolve(g_runs(l_run).t);
                END IF;
                IF p_clip THEN
                    -- Rendimiento: casi siempre el texto entra completo; entonces se mide una
                    -- sola vez. Solo el que no entra se recorta letra por letra. El margen evita
                    -- que una diferencia de redondeo cambie qué letras entran.
                    IF l_text IS NOT NULL THEN
                        l_piece_w := width_of(l_run, l_text);
                        IF l_w + l_piece_w <= l_limit - c_clip_margin THEN
                            add_piece(l_text, j, l_piece_w);
                            CONTINUE;
                        END IF;
                    END IF;
                    IF l_text IS NOT NULL THEN
                        FOR k IN 1 .. LENGTH(l_text) LOOP
                            l_piece := SUBSTR(l_text, k, 1);
                            l_piece_w := width_of(l_run, l_piece);
                            IF l_w + l_piece_w > l_limit THEN
                                l_full := TRUE;
                                EXIT;
                            END IF;
                            add_piece(l_piece, j, l_piece_w);
                        END LOOP;
                    END IF;
                    IF l_full THEN EXIT; END IF;
                    CONTINUE;
                END IF;
                l_pos := 1;
                WHILE l_pos <= LENGTH(l_text) LOOP
                    l_space := SUBSTR(l_text, l_pos, 1) IN (' ', CHR(9));
                    l_end := l_pos + 1;
                    WHILE l_end <= LENGTH(l_text) LOOP
                        IF l_space THEN
                            EXIT WHEN SUBSTR(l_text, l_end, 1) NOT IN (' ', CHR(9));
                        ELSE
                            EXIT WHEN SUBSTR(l_text, l_end, 1) IN (' ', CHR(9));
                        END IF;
                        l_end := l_end + 1;
                    END LOOP;
                    l_piece := SUBSTR(l_text, l_pos, l_end - l_pos);
                    IF l_space THEN
                        l_pending := l_pending || REPLACE(l_piece, CHR(9), '    ');
                        l_pending_run := j;
                    ELSE
                        l_piece_w := width_of(l_run, l_piece);
                        l_gap_w := 0;
                        IF l_w > 0 AND l_pending IS NOT NULL THEN
                            l_gap_w := width_of(g_lines(l_line).ini + l_pending_run, l_pending);
                        END IF;
                        IF l_w > 0 AND l_w + l_gap_w + l_piece_w > l_limit THEN
                            finish_line;
                            l_gap_w := 0;
                        END IF;
                        IF l_gap_w > 0 THEN
                            add_piece(l_pending, l_pending_run, l_gap_w);
                        END IF;
                        IF l_piece_w <= l_limit THEN
                            add_piece(l_piece, j, l_piece_w);
                        ELSE
                            -- Una palabra sin espacios también debe permanecer dentro de la celda.
                            FOR k IN 1 .. LENGTH(l_piece) LOOP
                                l_piece_w := width_of(l_run, SUBSTR(l_piece, k, 1));
                                IF l_w > 0 AND l_w + l_piece_w > l_limit THEN
                                    finish_line;
                                END IF;
                                add_piece(SUBSTR(l_piece, k, 1), j, l_piece_w);
                            END LOOP;
                        END IF;
                        l_pending := NULL;
                        l_pending_run := NULL;
                    END IF;
                    l_pos := l_end;
                END LOOP;
            END LOOP;
            finish_line;
        END LOOP;
        keep_play(FALSE);
        IF p_draw THEN floating_images(p_para, p_x, p_y, p_w, l_y - p_y); END IF;
        RETURN l_y + NVL(g_paras(p_para).af, 0) - p_y;
    END paragraph;

    -- Alto de los párrafos de una celda.
    FUNCTION paragraphs_height(p_cell IN PLS_INTEGER, p_w IN NUMBER, p_clip IN BOOLEAN DEFAULT FALSE) RETURN NUMBER IS
        l_total NUMBER := 0;
    BEGIN
        FOR k IN 0 .. g_cells(p_cell).cnt - 1 LOOP
            l_total := l_total + paragraph(g_cells(p_cell).ini + k, 0, 0, p_w, FALSE, p_clip);
        END LOOP;
        RETURN l_total;
    END paragraphs_height;

    FUNCTION cell_x(p_table IN PLS_INTEGER, p_col IN PLS_INTEGER) RETURN NUMBER IS
        l_x NUMBER := g_left + NVL(g_tables(p_table).x, 0);
    BEGIN
        FOR i IN 0 .. p_col - 1 LOOP
            l_x := l_x + CASE WHEN g_tables(p_table).w.EXISTS(i) THEN g_tables(p_table).w(i) END;
        END LOOP;
        RETURN l_x;
    END cell_x;

    FUNCTION cell_w(p_table IN PLS_INTEGER, p_col IN PLS_INTEGER, p_span IN PLS_INTEGER) RETURN NUMBER IS
        l_w NUMBER := 0;
    BEGIN
        FOR i IN p_col .. p_col + p_span - 1 LOOP
            l_w := l_w + CASE WHEN g_tables(p_table).w.EXISTS(i) THEN g_tables(p_table).w(i) END;
        END LOOP;
        RETURN l_w;
    END cell_w;

    PROCEDURE border(p_side IN r_side, p_x1 IN NUMBER, p_y1 IN NUMBER, p_x2 IN NUMBER, p_y2 IN NUMBER) IS
    BEGIN
        IF p_side.ok THEN
            rpt_pdf.line(p_x1, p_y1, p_x2, p_y2, p_side.w, p_side.c, p_side.st);
        END IF;
    END border;

    -- Fila de una tabla (maquetación o datos): devuelve la altura; dibuja si p_draw.
    -- p_mode: c_row_all todas sus celdas; c_row_plain sin las celdas con combinación vertical
    -- (se dibujan aparte); c_row_cell solo la celda p_cell, con alto automático.
    FUNCTION table_row(p_table IN PLS_INTEGER, p_row IN PLS_INTEGER, p_y IN NUMBER, p_draw IN BOOLEAN,
                       p_fixed_height IN NUMBER DEFAULT NULL, p_measured IN BOOLEAN DEFAULT FALSE,
                       p_mode IN PLS_INTEGER DEFAULT c_row_all, p_cell IN PLS_INTEGER DEFAULT NULL)
        RETURN NUMBER
    IS
        l_cells   t_list;                       -- celdas de la fila (g_cells), en orden
        l_n       PLS_INTEGER := 0;
        l_cell    PLS_INTEGER;
        l_pad0    NUMBER := num_at(g_tables(p_table).pd, 0);
        l_pad1    NUMBER := num_at(g_tables(p_table).pd, 1);
        l_pad2    NUMBER := num_at(g_tables(p_table).pd, 2);
        l_pad3    NUMBER := num_at(g_tables(p_table).pd, 3);
        l_h       NUMBER := 0;
        l_content NUMBER;
        l_w       NUMBER;
        l_y       NUMBER;
        l_rule    VARCHAR2(10);
        l_heights t_heights;                    -- alto del contenido de cada celda
        l_xs      t_heights;                    -- posición y ancho de cada celda
        l_ws      t_heights;
    BEGIN
        IF p_mode = c_row_cell THEN
            l_cells(0) := p_cell;
            l_n := 1;
            l_rule := 'auto';
        ELSE
            FOR i IN 0 .. g_trows(p_row).cnt - 1 LOOP
                IF p_mode = c_row_all OR NOT g_cells(g_trows(p_row).ini + i).rs THEN
                    l_cells(l_n) := g_trows(p_row).ini + i;
                    l_n := l_n + 1;
                END IF;
            END LOOP;
            l_rule := NVL(g_trows(p_row).hr, 'auto');
        END IF;
        IF p_measured AND p_draw THEN
            -- La misma fila se acaba de medir (data_row) y nada se dibujó entre medio.
            l_heights := g_measured_cells;
            l_h := g_measured_h;
        ELSE
            g_plays.DELETE;                         -- solo vale la medición de esta fila
            g_play_lines.DELETE;
            g_play_frags.DELETE;
            g_record := TRUE;
            FOR i IN 0 .. l_n - 1 LOOP
                l_cell := l_cells(i);
                l_w := cell_w(p_table, g_cells(l_cell).c, NVL(g_cells(l_cell).sp, 1)) - l_pad0 - l_pad2;
                l_heights(i) := paragraphs_height(l_cell, l_w, g_cells(l_cell).clip);
                l_h := GREATEST(l_h, l_heights(i) + l_pad1 + l_pad3);
            END LOOP;
            g_record := FALSE;
            -- Incluso una altura exacta de Word debe crecer si el valor real ocupa más líneas:
            -- el PDF no recorta texto y, de lo contrario, invadiría la fila siguiente.
            IF l_rule IN ('exact', 'atLeast') THEN
                l_h := GREATEST(l_h, g_trows(p_row).h);
            END IF;
            g_measured_cells := l_heights;
            g_measured_h := l_h;
        END IF;
        IF p_fixed_height IS NOT NULL THEN l_h := p_fixed_height; END IF;
        IF NOT p_draw THEN
            RETURN l_h;
        END IF;

        FOR i IN 0 .. l_n - 1 LOOP              -- la posición no cambia entre pasadas
            l_cell := l_cells(i);
            l_xs(i) := cell_x(p_table, g_cells(l_cell).c);
            l_ws(i) := cell_w(p_table, g_cells(l_cell).c, NVL(g_cells(l_cell).sp, 1));
        END LOOP;
        g_replay := TRUE;                       -- los párrafos se dibujan como se midieron
        FOR pass IN 1 .. 3 LOOP                 -- 1 rellenos, 2 textos, 3 bordes
            FOR i IN 0 .. l_n - 1 LOOP
                l_cell := l_cells(i);
                IF pass = 1 AND g_cells(l_cell).fl THEN
                    rpt_pdf.rect(l_xs(i), p_y, l_ws(i), l_h, g_cells(l_cell).flc, NULL);
                ELSIF pass = 2 THEN
                    l_content := l_heights(i);          -- medido arriba con el mismo ancho
                    l_y := p_y + l_pad1;
                    IF g_cells(l_cell).va = 'C' THEN
                        l_y := p_y + (l_h - l_content) / 2;
                    ELSIF g_cells(l_cell).va = 'B' THEN
                        l_y := p_y + l_h - l_pad3 - l_content;
                    END IF;
                    FOR k IN 0 .. g_cells(l_cell).cnt - 1 LOOP
                        l_y := l_y + paragraph(g_cells(l_cell).ini + k,
                            l_xs(i) + l_pad0, l_y, l_ws(i) - l_pad0 - l_pad2, TRUE, g_cells(l_cell).clip);
                    END LOOP;
                ELSIF pass = 3 AND g_cells(l_cell).b THEN
                    border(g_cells(l_cell).bt, l_xs(i), p_y, l_xs(i) + l_ws(i), p_y);
                    border(g_cells(l_cell).bb, l_xs(i), p_y + l_h, l_xs(i) + l_ws(i), p_y + l_h);
                    border(g_cells(l_cell).bl, l_xs(i), p_y, l_xs(i), p_y + l_h);
                    border(g_cells(l_cell).br, l_xs(i) + l_ws(i), p_y, l_xs(i) + l_ws(i), p_y + l_h);
                END IF;
            END LOOP;
        END LOOP;
        g_replay := FALSE;
        RETURN l_h;
    EXCEPTION
        WHEN OTHERS THEN
            g_record := FALSE;
            g_replay := FALSE;
            RAISE;
    END table_row;

    -- ------------------------ Flujo, grupos y paginación ------------------------
    -- Una columna puede paginar sobre hojas que otra columna ya creó.
    -- Nunca anexar una hoja nueva si la siguiente ya existe.
    PROCEDURE next_flow_page IS
        l_next  PLS_INTEGER := rpt_pdf.current_page + 1;
        l_table PLS_INTEGER := g_repeat_table;
        l_rows  t_list := g_repeat_rows;
    BEGIN
        IF l_next <= rpt_pdf.page_count THEN
            rpt_pdf.set_page(l_next);
        ELSE
            rpt_pdf.new_page;
        END IF;
        g_y := g_top;
        IF l_rows.COUNT > 0 THEN
            -- Cierre de grupo partido: la hoja nueva repite los títulos GROUP_REPEAT del grupo.
            -- Se desactiva mientras tanto para no repetirlos otra vez si ellos mismos saltan.
            g_repeat_table := NULL;
            g_repeat_rows.DELETE;
            draw_rows(l_table, l_rows);
            g_repeat_table := l_table;
            g_repeat_rows := l_rows;
        END IF;
    END next_flow_page;

    PROCEDURE ensure(p_height IN NUMBER) IS
    BEGIN
        IF g_y + p_height > g_limit AND g_y > g_top + 0.01 THEN
            next_flow_page;
        END IF;
    END ensure;

    PROCEDURE measure_rows(p_table IN PLS_INTEGER, p_rows IN t_list,
                           p_heights OUT t_heights, p_total OUT NUMBER) IS
        l_cell    PLS_INTEGER;
        l_span    PLS_INTEGER;
        l_needed  NUMBER;
        l_have    NUMBER;
        l_extra   NUMBER;
    BEGIN
        p_heights.DELETE;
        p_total := 0;
        FOR i IN 0 .. p_rows.COUNT - 1 LOOP
            p_heights(i) := GREATEST(table_row(p_table, p_rows(i), 0, FALSE, p_mode => c_row_plain), 0.5);
        END LOOP;
        FOR i IN 0 .. p_rows.COUNT - 1 LOOP
            FOR j IN 0 .. g_trows(p_rows(i)).cnt - 1 LOOP
                l_cell := g_trows(p_rows(i)).ini + j;
                IF g_cells(l_cell).rs THEN
                    l_span := g_cells(l_cell).rsn;
                    IF l_span < 2 OR i + l_span > p_rows.COUNT THEN
                        RAISE_APPLICATION_ERROR(-20735, 'RPT_LAYOUT: combinación vertical fuera de la tabla.');
                    END IF;
                    l_needed := table_row(p_table, NULL, 0, FALSE, p_mode => c_row_cell, p_cell => l_cell);
                    l_have := 0;
                    FOR k IN i .. i + l_span - 1 LOOP l_have := l_have + p_heights(k); END LOOP;
                    IF l_needed > l_have THEN
                        l_extra := (l_needed - l_have) / l_span;
                        FOR k IN i .. i + l_span - 1 LOOP p_heights(k) := p_heights(k) + l_extra; END LOOP;
                    END IF;
                END IF;
            END LOOP;
        END LOOP;
        FOR i IN 0 .. p_rows.COUNT - 1 LOOP p_total := p_total + p_heights(i); END LOOP;
    END measure_rows;

    PROCEDURE draw_rows(p_table IN PLS_INTEGER, p_rows IN t_list, p_flow IN BOOLEAN DEFAULT TRUE) IS
        l_heights t_heights;
        l_total   NUMBER;
        l_cluster NUMBER;
        l_span_h  NUMBER;
        l_first   PLS_INTEGER := 0;
        l_last    PLS_INTEGER;
        l_scan    PLS_INTEGER;
        l_row     PLS_INTEGER;
        l_cell    PLS_INTEGER;
        l_unused  NUMBER;
        l_keep_h  NUMBER;
    BEGIN
        IF p_rows.COUNT = 0 THEN RETURN; END IF;
        measure_rows(p_table, p_rows, l_heights, l_total);
        WHILE l_first < p_rows.COUNT LOOP
            -- {{KEEP}} ... {{KEEP_END}} entre filas: 'kr' = filas que van juntas. Si no caben
            -- en lo que queda de la hoja pero sí en una hoja vacía, salta de página antes.
            l_row := p_rows(l_first);
            IF p_flow AND g_trows(l_row).kr THEN
                l_keep_h := 0;
                FOR i IN l_first .. LEAST(l_first + g_trows(l_row).krn - 1, p_rows.COUNT - 1) LOOP
                    l_keep_h := l_keep_h + l_heights(i);
                END LOOP;
                IF l_keep_h <= g_limit - g_top THEN
                    ensure(l_keep_h);
                END IF;
            END IF;
            l_last := l_first;
            l_scan := l_first;
            WHILE l_scan <= l_last LOOP
                l_row := p_rows(l_scan);
                FOR j IN 0 .. g_trows(l_row).cnt - 1 LOOP
                    l_cell := g_trows(l_row).ini + j;
                    IF g_cells(l_cell).rs THEN
                        l_last := GREATEST(l_last, l_scan + g_cells(l_cell).rsn - 1);
                    END IF;
                END LOOP;
                l_scan := l_scan + 1;
            END LOOP;
            l_cluster := 0;
            FOR i IN l_first .. l_last LOOP l_cluster := l_cluster + l_heights(i); END LOOP;
            IF p_flow THEN
                IF l_last > l_first AND l_cluster > g_limit - g_top THEN
                    RAISE_APPLICATION_ERROR(-20736, 'RPT_LAYOUT: combinación vertical más alta que una página.');
                END IF;
                ensure(l_cluster);
            END IF;
            FOR i IN l_first .. l_last LOOP
                l_row := p_rows(i);
                l_unused := table_row(p_table, l_row, g_y, TRUE, l_heights(i), p_mode => c_row_plain);
                FOR j IN 0 .. g_trows(l_row).cnt - 1 LOOP
                    l_cell := g_trows(l_row).ini + j;
                    IF g_cells(l_cell).rs THEN
                        l_span_h := 0;
                        FOR k IN i .. i + g_cells(l_cell).rsn - 1 LOOP
                            l_span_h := l_span_h + l_heights(k);
                        END LOOP;
                        l_unused := table_row(p_table, NULL, g_y, TRUE, l_span_h, p_mode => c_row_cell, p_cell => l_cell);
                    END IF;
                END LOOP;
                g_y := g_y + l_heights(i);
            END LOOP;
            l_first := l_last + 1;
        END LOOP;
    END draw_rows;

    FUNCTION rows_height(p_table IN PLS_INTEGER, p_rows IN t_list) RETURN NUMBER IS
        l_heights t_heights;
        l_total   NUMBER;
    BEGIN
        measure_rows(p_table, p_rows, l_heights, l_total);
        RETURN l_total;
    END rows_height;

    FUNCTION row_slice(p_rows IN t_list, p_first IN PLS_INTEGER, p_last IN PLS_INTEGER) RETURN t_list IS
        l_result t_list;
    BEGIN
        FOR i IN p_first .. p_last LOOP
            l_result(l_result.COUNT) := p_rows(i);
        END LOOP;
        RETURN l_result;
    END row_slice;

    -- Clave de un grupo de ruptura: valores de sus columnas en la fila.
    FUNCTION group_key(p_row IN t_value_map, p_cols IN r_keys) RETURN VARCHAR2 IS
        l_key VARCHAR2(4000);
    BEGIN
        IF NOT NVL(p_cols.ok, FALSE) THEN
            RETURN NULL;
        END IF;
        FOR i IN 0 .. p_cols.k.COUNT - 1 LOOP
            l_key := SUBSTR(l_key || CASE WHEN p_row.EXISTS(p_cols.k(i))
                                          THEN as_text(p_row(p_cols.k(i))) END || CHR(1), 1, 3800);
        END LOOP;
        RETURN l_key;
    END group_key;

    -- Columnas de grupo que siguen en JSON (reglas 'gt' de la tabla).
    FUNCTION group_key(p_row IN t_value_map, p_cols IN JSON_ARRAY_T) RETURN VARCHAR2 IS
    BEGIN
        RETURN group_key(p_row, to_keys(p_cols));
    END group_key;

    -- Filas por columna (r_store). p_r es la posición en que se guardó la fila.
    PROCEDURE store_row(p_store IN OUT NOCOPY r_store, p_r IN PLS_INTEGER, p_row IN t_value_map) IS
        l_name VARCHAR2(261) := p_row.FIRST;
        l_c    PLS_INTEGER;
        l_v    t_value;
        l_nn   t_num_col;
        l_dd   t_date_col;
        l_tt   t_text_col;
        l_xx   t_kind_col;
    BEGIN
        WHILE l_name IS NOT NULL LOOP
            l_v := p_row(l_name);
            IF p_store.pos.EXISTS(l_name) THEN
                l_c := p_store.pos(l_name);
            ELSE
                l_c := p_store.names.COUNT + 1;
                p_store.pos(l_name) := l_c;
                p_store.names(l_c) := l_name;
                p_store.kinds(l_c) := NVL(l_v.kind, '-');
                p_store.n(l_c) := l_nn;
                p_store.d(l_c) := l_dd;
                p_store.t(l_c) := l_tt;
                p_store.x(l_c) := l_xx;
            END IF;
            IF l_v.n IS NOT NULL THEN p_store.n(l_c)(p_r) := l_v.n; END IF;
            IF l_v.d IS NOT NULL THEN p_store.d(l_c)(p_r) := l_v.d; END IF;
            IF l_v.t IS NOT NULL THEN p_store.t(l_c)(p_r) := l_v.t; END IF;
            IF NVL(l_v.kind, '-') <> p_store.kinds(l_c)
               OR (l_v.n IS NULL AND l_v.d IS NULL AND l_v.t IS NULL) THEN
                p_store.x(l_c)(p_r) := NVL(l_v.kind, '-');
            END IF;
            l_name := p_row.NEXT(l_name);
        END LOOP;
    END store_row;

    -- Valor de la columna p_c en la fila p_r; FALSE si esa fila no tiene la columna.
    FUNCTION store_cell(
        p_store IN r_store, p_r IN PLS_INTEGER, p_c IN PLS_INTEGER, p_value OUT t_value
    ) RETURN BOOLEAN IS
        l_n BOOLEAN := p_store.n(p_c).EXISTS(p_r);
        l_d BOOLEAN := p_store.d(p_c).EXISTS(p_r);
        l_t BOOLEAN := p_store.t(p_c).EXISTS(p_r);
    BEGIN
        p_value := NULL;
        IF p_store.x(p_c).EXISTS(p_r) THEN
            p_value.kind := NULLIF(p_store.x(p_c)(p_r), '-');
        ELSIF l_n OR l_d OR l_t THEN
            p_value.kind := NULLIF(p_store.kinds(p_c), '-');
        ELSE
            RETURN FALSE;
        END IF;
        IF l_n THEN p_value.n := p_store.n(p_c)(p_r); END IF;
        IF l_d THEN p_value.d := p_store.d(p_c)(p_r); END IF;
        IF l_t THEN p_value.t := p_store.t(p_c)(p_r); END IF;
        RETURN TRUE;
    END store_cell;

    -- La fila p_r completa, igual a la que se guardó.
    FUNCTION row_at(p_store IN r_store, p_r IN PLS_INTEGER) RETURN t_value_map IS
        l_row t_value_map;
        l_v   t_value;
    BEGIN
        FOR c IN 1 .. p_store.names.COUNT LOOP
            IF store_cell(p_store, p_r, c, l_v) THEN
                l_row(p_store.names(c)) := l_v;
            END IF;
        END LOOP;
        RETURN l_row;
    END row_at;

    FUNCTION row_has(p_store IN r_store, p_r IN PLS_INTEGER, p_name IN VARCHAR2) RETURN BOOLEAN IS
        l_v t_value;
    BEGIN
        RETURN p_store.pos.EXISTS(p_name) AND store_cell(p_store, p_r, p_store.pos(p_name), l_v);
    END row_has;

    -- group_key de la fila p_r sin volver a armarla: lee solo las columnas del grupo.
    FUNCTION group_key(p_store IN r_store, p_r IN PLS_INTEGER, p_cols IN r_keys) RETURN VARCHAR2 IS
        l_key VARCHAR2(4000);
        l_v   t_value;
        l_has BOOLEAN;
    BEGIN
        IF NOT NVL(p_cols.ok, FALSE) THEN
            RETURN NULL;
        END IF;
        FOR i IN 0 .. p_cols.k.COUNT - 1 LOOP
            l_has := p_store.pos.EXISTS(p_cols.k(i));
            IF l_has THEN
                l_has := store_cell(p_store, p_r, p_store.pos(p_cols.k(i)), l_v);
            END IF;
            l_key := SUBSTR(l_key || CASE WHEN l_has THEN as_text(l_v) END || CHR(1), 1, 3800);
        END LOOP;
        RETURN l_key;
    END group_key;

    FUNCTION group_key(p_store IN r_store, p_r IN PLS_INTEGER, p_cols IN JSON_ARRAY_T) RETURN VARCHAR2 IS
    BEGIN
        RETURN group_key(p_store, p_r, to_keys(p_cols));
    END group_key;

    -- Cada lista exige al menos una columna distinta de cero; todas las listas
    -- deben cumplirse. La fila oculta conserva su aporte a los totales.
    PROCEDURE cache_query_rows(p_name IN VARCHAR2) IS
        l_cursor INTEGER;
        l_desc   DBMS_SQL.DESC_TAB3;
        l_count  INTEGER;
        l_row    t_value_map;
        l_all    t_rows;
    BEGIN
        IF g_qcached.EXISTS(p_name) THEN
            RETURN;
        END IF;
        l_cursor := open_query(p_name);
        define_columns(p_name, l_cursor, l_desc, l_count);
        WHILE DBMS_SQL.FETCH_ROWS(l_cursor) > 0 LOOP
            l_row.DELETE;
            read_row(l_cursor, l_desc, l_count, NULL, l_row);
            l_all(l_all.COUNT + 1) := l_row;
        END LOOP;
        DBMS_SQL.CLOSE_CURSOR(l_cursor);
        IF l_all.COUNT = 0 THEN                    -- sin filas: se conservan los nombres de columna
            l_row.DELETE;
            FOR i IN 1 .. l_count LOOP
                l_row(UPPER(l_desc(i).col_name)) := text_value(NULL);
            END LOOP;
            l_all(0) := l_row;
        END IF;
        g_qrows(p_name) := l_all;
        g_qcached(p_name) := TRUE;
    EXCEPTION
        WHEN OTHERS THEN
            IF DBMS_SQL.IS_OPEN(l_cursor) THEN DBMS_SQL.CLOSE_CURSOR(l_cursor); END IF;
            RAISE;
    END cache_query_rows;

    FUNCTION visible_row(p_rules IN JSON_ARRAY_T, p_row IN t_value_map) RETURN BOOLEAN IS
        l_group JSON_ARRAY_T;
        l_name  VARCHAR2(128);
        l_any   BOOLEAN;
    BEGIN
        IF p_rules IS NULL THEN RETURN TRUE; END IF;
        FOR i IN 0 .. p_rules.get_size - 1 LOOP
            l_group := TREAT(p_rules.get(i) AS JSON_ARRAY_T);
            l_any := FALSE;
            FOR j IN 0 .. l_group.get_size - 1 LOOP
                l_name := UPPER(l_group.get_string(j));
                IF p_row.EXISTS(l_name) THEN
                    l_any := NVL(as_number(p_row(l_name)), 0) <> 0;
                ELSIF has_key(g_summaries, l_name) OR has_key(g_holders, l_name) OR has_key(g_formulas, l_name) THEN
                    -- Disparador de Reports sobre un total de otra consulta (CS_SUMA1 de Q1 en
                    -- el marco de Q0): no es columna de la fila, se calcula para la fila actual.
                    l_any := NVL(as_number(value_of(l_name)), 0) <> 0;
                END IF;
                EXIT WHEN l_any;
            END LOOP;
            IF NOT l_any THEN RETURN FALSE; END IF;
        END LOOP;
        RETURN TRUE;
    END visible_row;

    -- Títulos {{GROUP_REPEAT}} ('gr') de los grupos que contienen al que cierra (sus claves son
    -- un prefijo de las del cierre): lo único que se repite arriba de una hoja con solo el cierre.
    FUNCTION close_titles(p_rows IN t_list, p_keys IN r_keys) RETURN t_list IS
        l_result t_list;
        l_row    PLS_INTEGER;
        l_inside BOOLEAN;
    BEGIN
        IF NOT NVL(p_keys.ok, FALSE) THEN
            RETURN l_result;
        END IF;
        FOR i IN 0 .. p_rows.COUNT - 1 LOOP
            l_row := p_rows(i);
            CONTINUE WHEN NOT g_trows(l_row).gr OR NOT g_trows(l_row).hg;
            l_inside := g_trows(l_row).g.k.COUNT <= p_keys.k.COUNT;
            IF l_inside THEN
                FOR k IN 0 .. g_trows(l_row).g.k.COUNT - 1 LOOP
                    IF UPPER(g_trows(l_row).g.k(k)) <> UPPER(p_keys.k(k)) THEN
                        l_inside := FALSE;
                        EXIT;
                    END IF;
                END LOOP;
            END IF;
            IF l_inside THEN
                l_result(l_result.COUNT) := l_row;
            END IF;
        END LOOP;
        RETURN l_result;
    END close_titles;

    -- Fila que se repite: si no cabe, salta de página y repite los encabezados.
    PROCEDURE data_row(p_table IN PLS_INTEGER, p_row IN PLS_INTEGER, p_header IN t_list,
                       p_follow_height IN NUMBER DEFAULT 0) IS
        l_h NUMBER := table_row(p_table, p_row, g_y, FALSE);
        l_measured BOOLEAN := TRUE;
    BEGIN
        l_h := l_h + p_follow_height;              -- grupo, títulos y primer detalle viajan juntos
        IF g_y + l_h > g_limit AND g_y > g_top + 0.01 THEN
            next_flow_page;
            g_y := g_top;
            draw_rows(p_table, p_header);
            l_measured := FALSE;                   -- otra hoja ({{PAGE}}) y otras filas medidas
        END IF;
        g_y := g_y + table_row(p_table, p_row, g_y, TRUE, p_measured => l_measured);
    END data_row;

    -- Tabla de datos: encabezados, filas de grupo, una fila por registro de la consulta, totales.
    -- Las filas se leen primero en memoria cuando hacen falta antes de dibujar: totales arriba de
    -- las filas ("hs"), filas de grupo con subtotal ("g") u ocultar la tabla si no hay filas ("he").
    PROCEDURE data_table(p_table IN PLS_INTEGER) IS
        l_all    t_list := g_tables(p_table).hd;
        l_header t_list;                              -- encabezados (se repiten en cada página)
        l_groups t_list;                              -- filas de grupo, en orden
        l_page_header t_list;                         -- encabezados y títulos del grupo al paginar
        l_body   PLS_INTEGER := g_tables(p_table).bd;
        l_footer t_list := g_tables(p_table).ft;
        l_gfooter PLS_INTEGER := g_tables(p_table).gf;
        l_gfooters t_list := g_tables(p_table).gfs;
        l_gfooter_def PLS_INTEGER;
        l_gbottom PLS_INTEGER;
        l_before_bottom PLS_INTEGER;
        l_sums   t_keys := g_tables(p_table).sm;
        l_query  VARCHAR2(128) := g_tables(p_table).q;
        l_hide   BOOLEAN := g_tables(p_table).he;
        l_vg     BOOLEAN := g_tables(p_table).vg;
        l_buffer BOOLEAN;
        l_cursor INTEGER;
        l_desc   DBMS_SQL.DESC_TAB3;
        l_count  INTEGER;
        l_key    VARCHAR2(261);
        l_zero   t_value;
        l_store  r_store;                            -- filas guardadas, por columna
        l_perm   t_list;                             -- orden de las filas: posición en l_store
        l_visible t_row_flags;
        l_vcounts t_num_map;
        l_rules  JSON_ARRAY_T := g_tables(p_table).vis;
        l_gt_rules JSON_ARRAY_T := g_tables(p_table).gt;
        l_gt_values t_num_map;
        l_gt_rule JSON_OBJECT_T;
        l_gt_key VARCHAR2(4000);
        l_gt_source VARCHAR2(128);
        l_any_visible BOOLEAN := FALSE;
        l_show   BOOLEAN;
        l_n      PLS_INTEGER := 0;
        l_totals t_value_map;
        l_gsums  t_num_map;
        l_prev   t_keys;
        l_gkey   VARCHAR2(4000);
        l_accs   t_accs;
        l_saved_accs t_accs;
        l_names  JSON_KEY_LIST;
        l_holder JSON_KEY_LIST;                      -- marcadores de posición del reporte
        l_def    JSON_OBJECT_T;
        l_new    BOOLEAN;
        l_row    PLS_INTEGER;
        l_follow NUMBER;
        l_j      PLS_INTEGER;
        l_last   PLS_INTEGER;
        l_scan   PLS_INTEGER;
        l_cell   PLS_INTEGER;
        l_cluster t_list;
        l_cluster_end t_list;                         -- última fila de cada combinación vertical
        l_first_group PLS_INTEGER;
        l_group_start PLS_INTEGER;
        l_first_keys r_keys;
        l_footer_h NUMBER;
        l_linked BOOLEAN;
        l_fetched PLS_INTEGER := 0;
        -- Claves de grupo y de cierre de la fila que se está sumando (una vez por fila).
        l_row_gkeys t_keys;
        l_row_fkeys t_keys;
        -- Orden de Reports: los marcos anidados recorren las filas de cada consulta padre en el
        -- orden de su SQL y, dentro de cada una, las del detalle. La tabla lee el detalle de una
        -- vez, así que se ordena por la posición de sus filas padre (de la raíz hacia abajo).
        l_chain   t_keys;
        l_sortkey t_keys;
        l_ph_row  PLS_INTEGER;                         -- fila de grupo con {{SHOW_EMPTY}}
        l_ph_q    VARCHAR2(128);
        l_ph_have t_big_flags;
        l_ph_vals t_value_map;
        l_ph_link JSON_ARRAY_T;
        l_ph_f    JSON_OBJECT_T;
        l_ph_key  VARCHAR2(4300);
        l_order   t_pos_map;
        l_sflags  t_row_flags;
        l_continued t_list;
        l_okey    VARCHAR2(128);
        l_cq      VARCHAR2(128);
        l_cp      VARCHAR2(128);
        l_cfilters JSON_ARRAY_T;
        l_cfilter JSON_OBJECT_T;
        -- Al abrir un subgrupo en otra hoja, siguen vigentes los encabezados de sus
        -- padres. No incluir el grupo que va a abrirse: se dibuja después una sola vez.
        -- Posición en l_store de la fila r, una vez ordenadas como Reports.
        FUNCTION row_pos(r IN PLS_INTEGER) RETURN PLS_INTEGER IS
        BEGIN
            RETURN CASE WHEN l_perm.COUNT > 0 THEN l_perm(r) ELSE r END;
        END row_pos;

        FUNCTION continued_header(p_before IN PLS_INTEGER) RETURN t_list IS
            l_result t_list;
            l_title  PLS_INTEGER;
        BEGIN
            FOR i IN 0 .. l_header.COUNT - 1 LOOP
                l_title := l_header(i);
                IF NOT g_trows(l_title).ho THEN l_result(l_result.COUNT) := l_title; END IF;
            END LOOP;
            FOR i IN 0 .. p_before - 1 LOOP
                l_title := l_groups(i);
                IF g_trows(l_title).gh AND
                   (NOT (l_vg OR g_trows(l_title).hx) OR
                    l_vcounts.EXISTS(i || CHR(2) || group_key(g_row, g_trows(l_title).g))) THEN
                    l_result(l_result.COUNT) := l_title;
                END IF;
            END LOOP;
            RETURN l_result;
        END continued_header;

        -- Datos de la fila recién leída (en g_row): fórmulas, acumulados y totales.
        -- Suma p_amount al total de la tabla y a los subtotales de cada grupo y cierre.
        PROCEDURE add_total(p_key IN VARCHAR2, p_amount IN NUMBER) IS
            l_akey VARCHAR2(4000);
        BEGIN
            g_sums(p_key).n := NVL(g_sums(p_key).n, 0) + p_amount;
            IF NOT l_buffer THEN RETURN; END IF;
            FOR j IN 0 .. l_groups.COUNT - 1 LOOP
                l_akey := j || CHR(2) || p_key || CHR(2) || l_row_gkeys(j);
                l_gsums(l_akey) := CASE WHEN l_gsums.EXISTS(l_akey) THEN l_gsums(l_akey) ELSE 0 END + p_amount;
            END LOOP;
            FOR f IN 0 .. l_gfooters.COUNT - 1 LOOP
                l_akey := 'F' || f || CHR(2) || p_key || CHR(2) || l_row_fkeys(f);
                l_gsums(l_akey) := CASE WHEN l_gsums.EXISTS(l_akey) THEN l_gsums(l_akey) ELSE 0 END + p_amount;
            END LOOP;
        END add_total;

        -- Publica los acumulados de ESTA fila antes de calcular las fórmulas que los leen.
        PROCEDURE advance_running IS
        BEGIN
            FOR i IN 1 .. l_accs.COUNT LOOP
                l_gkey := group_key(g_row, l_accs(i).keys);
                IF l_accs(i).each OR l_accs(i).rows IS NULL OR NVL(l_gkey, CHR(0)) <> NVL(l_accs(i).prev, CHR(0)) THEN
                    l_accs(i).total := 0; l_accs(i).rows := 0; l_accs(i).result := NULL;
                END IF;
                l_accs(i).prev := l_gkey;
                accumulate(l_accs(i).fn, value_of(l_accs(i).source), l_accs(i).total, l_accs(i).rows, l_accs(i).result);
                g_row(l_accs(i).name) := accumulated(l_accs(i).fn, l_accs(i).total, l_accs(i).rows, l_accs(i).result);
            END LOOP;
        END advance_running;

        PROCEDURE take_row IS
        BEGIN
            IF l_holder IS NOT NULL THEN             -- marcadores de posición asignados en esta fila
                FOR i IN 1 .. l_holder.COUNT LOOP
                    IF g_ctx.EXISTS(l_holder(i)) AND NOT g_row.EXISTS(l_holder(i)) THEN
                        g_row(l_holder(i)) := g_ctx(l_holder(i));
                    END IF;
                END LOOP;
            END IF;
            IF l_buffer AND l_sums.COUNT > 0 THEN     -- claves de esta fila para los subtotales
                FOR j IN 0 .. l_groups.COUNT - 1 LOOP
                    l_row_gkeys(j) := group_key(g_row, g_trows(l_groups(j)).g);
                END LOOP;
                FOR f IN 0 .. l_gfooters.COUNT - 1 LOOP
                    l_row_fkeys(f) := group_key(g_row, g_footers(l_gfooters(f)).g);
                END LOOP;
            END IF;
            FOR i IN 0 .. l_sums.COUNT - 1 LOOP
                l_key := UPPER(l_sums(i));
                IF g_sums.EXISTS(l_key) AND g_row.EXISTS(l_key) THEN
                    add_total(l_key, CASE WHEN g_row(l_key).kind = 'N' THEN NVL(g_row(l_key).n, 0) ELSE 0 END);
                    add_total(l_key || c_cnt, CASE WHEN value_is_null(g_row(l_key)) THEN 0 ELSE 1 END);
                END IF;
            END LOOP;
        END take_row;
    BEGIN
        IF l_gfooter IS NOT NULL THEN
            -- Como el arreglo 'gfs' del JSON, que se recibía por referencia: el cierre 'gf' se
            -- agrega al final de la lista de la tabla.
            IF g_tables(p_table).hgfs THEN
                g_tables(p_table).gfs(g_tables(p_table).gfs.COUNT) := l_gfooter;
                l_gfooters := g_tables(p_table).gfs;
            ELSE
                l_gfooters(l_gfooters.COUNT) := l_gfooter;
            END IF;
            l_gbottom := g_footers(l_gfooter).tb;
            l_before_bottom := g_footers(l_gfooter).bb;
        END IF;
        IF g_holders IS NOT NULL THEN
            l_holder := g_holders.get_keys;
        END IF;
        -- Filas de ancho completo inmediatamente anteriores al primer grupo:
        -- acompañan ese encabezado en cada ruptura, sin depender de sus caracteres.
        FOR i IN 0 .. l_all.COUNT - 1 LOOP
            IF g_trows(l_all(i)).hg THEN
                l_first_group := i;
                l_group_start := i;
                l_first_keys := g_trows(l_all(i)).g;
                EXIT;
            END IF;
        END LOOP;
        IF l_first_group IS NOT NULL AND l_first_group > 0 THEN
            FOR i IN REVERSE 0 .. l_first_group - 1 LOOP
                l_row := l_all(i);
                EXIT WHEN g_trows(l_row).ho OR g_trows(l_row).hrep OR g_trows(l_row).cnt != 1;
                l_cell := g_trows(l_row).ini;
                EXIT WHEN NVL(g_cells(l_cell).c, -1) != 0
                       OR NVL(g_cells(l_cell).sp, 1) != g_tables(p_table).w.COUNT;
                l_group_start := i;
            END LOOP;
        END IF;
        FOR i IN 0 .. l_all.COUNT - 1 LOOP
            l_row := l_all(i);
            IF l_first_group IS NOT NULL AND i >= l_group_start AND i < l_first_group THEN
                -- Pasan a ser títulos del primer grupo (y quedan así, como en el JSON).
                g_trows(l_row).hg := TRUE;
                g_trows(l_row).g := l_first_keys;
                g_trows(l_row).gh := TRUE;
            END IF;
            IF g_trows(l_row).hg THEN
                l_groups(l_groups.COUNT) := l_row;
                IF g_trows(l_row).gh THEN l_page_header(l_page_header.COUNT) := l_row; END IF;
            ELSE
                l_header(l_header.COUNT) := l_row;
                IF NOT g_trows(l_row).ho THEN
                    l_page_header(l_page_header.COUNT) := l_row;
                END IF;
            END IF;
        END LOOP;
        l_buffer := l_hide OR g_tables(p_table).hs OR g_tables(p_table).vb OR l_groups.COUNT > 0
                    OR l_rules IS NOT NULL
                    OR l_gt_rules IS NOT NULL
                    OR l_gfooters.COUNT > 0;
        g_sums.DELETE;
        l_zero.kind := 'N'; l_zero.n := 0;
        FOR i IN 0 .. l_sums.COUNT - 1 LOOP
            IF NOT has_key(g_summaries, UPPER(l_sums(i))) THEN   -- los CS_ se calculan aparte
                g_sums(UPPER(l_sums(i))) := l_zero;
                g_sums(UPPER(l_sums(i)) || c_cnt) := l_zero;
            END IF;
        END LOOP;
        IF g_summaries IS NOT NULL THEN               -- acumulados fila a fila de esta consulta
            l_names := g_summaries.get_keys;
            FOR i IN 1 .. l_names.COUNT LOOP
                l_def := g_summaries.get_object(l_names(i));
                IF l_def.get_string('q') = l_query AND l_def.has('run') THEN
                    l_accs(l_accs.COUNT + 1).name := l_names(i);
                    l_accs(l_accs.COUNT).source := l_def.get_string('s');
                    l_accs(l_accs.COUNT).fn := l_def.get_string('f');
                    l_accs(l_accs.COUNT).keys := to_keys(CASE WHEN l_def.has('rk') THEN l_def.get_array('rk') END);
                    l_accs(l_accs.COUNT).each := l_def.has('each');
                END IF;
            END LOOP;
        END IF;
        l_cq := l_query;
        FOR l_level IN 1 .. 30 LOOP
            l_cfilters := query_list(l_cq, 'filters');
            EXIT WHEN l_cfilters IS NULL;
            l_cp := NULL;
            FOR i IN 0 .. l_cfilters.get_size - 1 LOOP
                l_cfilter := TREAT(l_cfilters.get(i) AS JSON_OBJECT_T);
                IF l_cfilter.get_string('op') = 'eq' AND g_owner.EXISTS(UPPER(l_cfilter.get_string('p'))) THEN
                    l_cp := g_owner(UPPER(l_cfilter.get_string('p')));
                    EXIT;
                END IF;
            END LOOP;
            EXIT WHEN l_cp IS NULL;
            l_chain(l_chain.COUNT + 1) := l_cp;      -- del padre directo hacia la raíz
            l_cq := l_cp;
        END LOOP;
        IF l_chain.COUNT > 0 AND l_accs.COUNT = 0 THEN
            l_buffer := TRUE;                         -- para poder ordenar como Reports
        END IF;

        l_cursor := open_query(l_query);
        define_columns(l_query, l_cursor, l_desc, l_count);

        IF NOT l_buffer THEN                          -- directo: se dibuja mientras se lee
            g_row.DELETE;
            FOR i IN 1 .. l_count LOOP                -- fila vacía para medir antes de leer
                g_row(UPPER(l_desc(i).col_name)) := text_value(NULL);
            END LOOP;
            ensure(rows_height(p_table, l_header) + table_row(p_table, l_body, 0, FALSE));
            draw_rows(p_table, l_header);
        END IF;
        WHILE DBMS_SQL.FETCH_ROWS(l_cursor) > 0 LOOP
            g_row.DELETE;
            read_row(l_cursor, l_desc, l_count, NULL, g_row);
            l_fetched := l_fetched + 1;
            IF MOD(l_fetched, 50) = 1 THEN
                progress('lee ' || l_query || ' fila ' || l_fetched);
            END IF;
            CONTINUE WHEN NOT inherit_links(l_query, g_row);
            g_empty.DELETE(l_query);
            remember(l_query, g_row);
            l_saved_accs := l_accs;
            advance_running;
            on_row(l_query, g_row, p_remember => FALSE);
            IF NOT matches_rdf_row(l_query) THEN
                l_accs := l_saved_accs;        -- una fila rechazada no contribuye al acumulado
                CONTINUE;
            END IF;
            take_row;
            IF l_gt_rules IS NOT NULL THEN
                FOR i IN 0 .. l_gt_rules.get_size - 1 LOOP
                    l_gt_rule := TREAT(l_gt_rules.get(i) AS JSON_OBJECT_T);
                    IF l_gt_rule.has('ss') THEN
                        -- {{SHOW_IF_NONZERO:...}} en una fila de grupo: una suma por columna.
                        FOR k IN 0 .. l_gt_rule.get_array('ss').get_size - 1 LOOP
                            l_gt_source := UPPER(l_gt_rule.get_array('ss').get_string(k));
                            l_gt_key := i || CHR(2) || k || CHR(2) || group_key(g_row, l_gt_rule.get_array('g'));
                            l_gt_values(l_gt_key) := CASE WHEN l_gt_values.EXISTS(l_gt_key)
                                                          THEN l_gt_values(l_gt_key) ELSE 0 END
                                                     + CASE WHEN g_row.EXISTS(l_gt_source)
                                                            THEN NVL(as_number(g_row(l_gt_source)), 0) ELSE 0 END;
                        END LOOP;
                        CONTINUE;
                    END IF;
                    l_gt_source := UPPER(l_gt_rule.get_string('s'));
                    l_gt_key := i || CHR(2) || group_key(g_row, l_gt_rule.get_array('g'));
                    l_gt_values(l_gt_key) := CASE WHEN l_gt_values.EXISTS(l_gt_key)
                                                  THEN l_gt_values(l_gt_key) ELSE 0 END
                                             + CASE WHEN g_row.EXISTS(l_gt_source)
                                                    THEN NVL(as_number(g_row(l_gt_source)), 0) ELSE 0 END;
                END LOOP;
            END IF;
            l_show := visible_row(l_rules, g_row);
            IF l_buffer THEN
                l_n := l_n + 1;
                store_row(l_store, l_n, g_row);
                l_visible(l_n) := l_show;
                IF l_chain.COUNT > 0 AND l_accs.COUNT = 0 THEN
                    l_okey := NULL;
                    FOR c IN REVERSE 1 .. l_chain.COUNT LOOP
                        l_okey := l_okey || LPAD(CASE WHEN g_link_pos.EXISTS(l_chain(c))
                                                      THEN g_link_pos(l_chain(c)) ELSE 0 END, 9, '0');
                    END LOOP;
                    l_sortkey(l_n) := l_okey || LPAD(l_n, 9, '0');
                END IF;
            ELSE
                IF l_show THEN data_row(p_table, l_body, l_header); END IF;
            END IF;
        END LOOP;
        DBMS_SQL.CLOSE_CURSOR(l_cursor);

        -- {{SHOW_EMPTY}}: cada fila de la consulta padre sin filas en el detalle se agrega como
        -- fila fantasma (solo sus columnas de enlace), en la posición de su padre.
        IF l_buffer AND g_tables(p_table).vb AND l_chain.COUNT > 0 AND l_accs.COUNT = 0 THEN
            l_ph_link := query_list(l_query, 'filters');
            FOR j IN 0 .. l_groups.COUNT - 1 LOOP
                l_ph_row := l_groups(j);
                CONTINUE WHEN NOT g_trows(l_ph_row).se OR l_ph_link IS NULL;
                l_ph_q := g_trows(l_ph_row).sen;
                CONTINUE WHEN query_list(l_ph_q, 'refs') IS NOT NULL;   -- depende de otra fila: no se lee sola
                cache_query_rows(l_ph_q);
                l_ph_have.DELETE;
                FOR r IN 1 .. l_n LOOP
                    l_ph_have(NVL(group_key(l_store, r, g_trows(l_ph_row).g), CHR(0))) := TRUE;
                END LOOP;
                FOR i IN 1 .. g_qrows(l_ph_q).COUNT LOOP
                    EXIT WHEN NOT g_qrows(l_ph_q).EXISTS(i);
                    l_ph_vals.DELETE;
                    FOR k IN 0 .. l_ph_link.get_size - 1 LOOP
                        l_ph_f := TREAT(l_ph_link.get(k) AS JSON_OBJECT_T);
                        IF l_ph_f.get_string('op') = 'eq'
                           AND g_qrows(l_ph_q)(i).EXISTS(UPPER(l_ph_f.get_string('p'))) THEN
                            l_ph_vals(UPPER(l_ph_f.get_string('c'))) := g_qrows(l_ph_q)(i)(UPPER(l_ph_f.get_string('p')));
                        END IF;
                    END LOOP;
                    l_ph_key := NVL(group_key(l_ph_vals, g_trows(l_ph_row).g), CHR(0));
                    CONTINUE WHEN l_ph_have.EXISTS(l_ph_key);
                    l_ph_have(l_ph_key) := TRUE;
                    g_row := l_ph_vals;
                    CONTINUE WHEN NOT inherit_links(l_query, g_row);   -- su propio padre debe existir
                    g_row(c_ph) := text_value('S');
                    l_n := l_n + 1;
                    store_row(l_store, l_n, g_row);
                    l_visible(l_n) := FALSE;               -- no se dibuja como detalle
                    l_okey := NULL;
                    FOR c IN REVERSE 1 .. l_chain.COUNT LOOP
                        l_okey := l_okey || LPAD(CASE WHEN g_link_pos.EXISTS(l_chain(c))
                                                      THEN g_link_pos(l_chain(c)) ELSE 0 END, 9, '0');
                    END LOOP;
                    l_sortkey(l_n) := l_okey || LPAD(l_n, 9, '0');
                END LOOP;
            END LOOP;
        END IF;

        IF l_buffer AND l_sortkey.COUNT = l_n AND l_n > 1 THEN
            -- Claves de dígitos de igual largo: el orden no depende de NLS_SORT.
            FOR r IN 1 .. l_n LOOP
                l_order(l_sortkey(r)) := r;
            END LOOP;
            l_okey := l_order.FIRST;
            WHILE l_okey IS NOT NULL LOOP
                l_perm(l_perm.COUNT + 1) := l_order(l_okey);
                l_sflags(l_perm.COUNT) := l_visible(l_order(l_okey));
                l_okey := l_order.NEXT(l_okey);
            END LOOP;
            l_visible := l_sflags;
            l_sflags.DELETE;
        END IF;

        IF l_buffer THEN
            FOR r IN 1 .. l_n LOOP
                IF l_gt_rules IS NOT NULL THEN
                    FOR i IN 0 .. l_gt_rules.get_size - 1 LOOP
                        l_gt_rule := TREAT(l_gt_rules.get(i) AS JSON_OBJECT_T);
                        IF l_gt_rule.has('ss') THEN
                            l_show := FALSE;
                            FOR k IN 0 .. l_gt_rule.get_array('ss').get_size - 1 LOOP
                                l_gt_key := i || CHR(2) || k || CHR(2) || group_key(l_store, row_pos(r), l_gt_rule.get_array('g'));
                                IF l_gt_values.EXISTS(l_gt_key) AND l_gt_values(l_gt_key) <> 0 THEN
                                    l_show := TRUE;
                                    EXIT;
                                END IF;
                            END LOOP;
                            IF NOT l_show THEN
                                l_visible(r) := FALSE;
                                EXIT;
                            END IF;
                            CONTINUE;
                        END IF;
                        l_gt_key := i || CHR(2) || group_key(l_store, row_pos(r), l_gt_rule.get_array('g'));
                        -- Disparador de formato del marco del grupo: se imprime si su total cumple OP v.
                        IF NOT l_gt_values.EXISTS(l_gt_key) OR NOT CASE NVL(l_gt_rule.get_string('op'), '>')
                               WHEN '>'  THEN l_gt_values(l_gt_key) >  l_gt_rule.get_number('v')
                               WHEN '>=' THEN l_gt_values(l_gt_key) >= l_gt_rule.get_number('v')
                               WHEN '<'  THEN l_gt_values(l_gt_key) <  l_gt_rule.get_number('v')
                               WHEN '<=' THEN l_gt_values(l_gt_key) <= l_gt_rule.get_number('v')
                               WHEN '='  THEN l_gt_values(l_gt_key) =  l_gt_rule.get_number('v')
                               WHEN '<>' THEN l_gt_values(l_gt_key) <> l_gt_rule.get_number('v')
                               ELSE TRUE END THEN
                            l_visible(r) := FALSE;
                            EXIT;
                        END IF;
                    END LOOP;
                END IF;
                IF l_visible(r) OR row_has(l_store, row_pos(r), c_ph) THEN
                    l_any_visible := TRUE;
                    IF g_tables(p_table).vg OR g_tables(p_table).vh THEN
                        FOR j IN 0 .. l_groups.COUNT - 1 LOOP
                            l_gkey := j || CHR(2) || group_key(l_store, row_pos(r), g_trows(l_groups(j)).g);
                            l_vcounts(l_gkey) := CASE WHEN l_vcounts.EXISTS(l_gkey)
                                                      THEN l_vcounts(l_gkey) ELSE 0 END + 1;
                        END LOOP;
                        FOR f IN 0 .. l_gfooters.COUNT - 1 LOOP   -- cierres: tampoco se imprimen si su grupo quedó vacío
                            l_gkey := 'F' || f || CHR(2)
                                      || group_key(l_store, row_pos(r), g_footers(l_gfooters(f)).g);
                            l_vcounts(l_gkey) := CASE WHEN l_vcounts.EXISTS(l_gkey)
                                                      THEN l_vcounts(l_gkey) ELSE 0 END + 1;
                        END LOOP;
                    END IF;
                END IF;
            END LOOP;
            IF NOT l_any_visible AND l_hide THEN
                end_links;
                RETURN;                               -- sin filas: la sección no se imprime
            END IF;
            l_totals := g_sums;
            IF l_n > 0 THEN
                g_row := row_at(l_store, row_pos(1));
            END IF;
            IF l_n > 0 THEN
                l_linked := inherit_links(l_query, g_row);   -- su fila padre (ya validada al leerla)
            END IF;
            ensure(rows_height(p_table, l_header) + rows_height(p_table, l_groups) + table_row(p_table, l_body, 0, FALSE));
            draw_rows(p_table, l_header);
            FOR r IN 1 .. l_n LOOP
                g_row := row_at(l_store, row_pos(r));
                IF MOD(r, 50) = 1 THEN
                    progress('dibuja ' || l_query || ' fila ' || r || '/' || l_n || ' pag ' || rpt_pdf.page_count);
                END IF;
                l_linked := inherit_links(l_query, g_row);
                -- Basta un cierre con salto entre estas filas. Los títulos del grupo
                -- padre siguen vigentes si solo cambia un subgrupo.
                IF r > 1 THEN
                    l_group_start := NULL;
                    FOR f IN 0 .. l_gfooters.COUNT - 1 LOOP
                        l_gfooter_def := l_gfooters(f);
                        IF NOT g_footers(l_gfooter_def).nb AND
                           group_key(l_store, row_pos(r - 1), g_footers(l_gfooter_def).g) <>
                           group_key(g_row, g_footers(l_gfooter_def).g)
                           AND (NOT (l_vg OR g_footers(l_gfooter_def).hx)
                                OR l_vcounts.EXISTS('F' || f || CHR(2)
                                                   || group_key(g_row, g_footers(l_gfooter_def).g))) THEN
                            l_group_start := l_groups.COUNT;
                            EXIT;
                        END IF;
                    END LOOP;
                    IF l_group_start IS NOT NULL THEN
                        FOR j IN 0 .. l_groups.COUNT - 1 LOOP
                            IF group_key(l_store, row_pos(r - 1), g_trows(l_groups(j)).g) <>
                               group_key(g_row, g_trows(l_groups(j)).g) THEN
                                l_group_start := j;
                                EXIT;
                            END IF;
                        END LOOP;
                        l_continued := continued_header(l_group_start);
                        next_flow_page;
                        g_y := g_top;
                        draw_rows(p_table, l_continued);
                    END IF;
                END IF;
                IF r = 1 THEN
                    -- Una celda vertical une títulos consecutivos del mismo grupo. Las filas de
                    -- grupo no cambian: el final de cada combinación se calcula una vez.
                    l_j := 0;
                    WHILE l_j < l_groups.COUNT LOOP
                        l_last := l_j;
                        l_scan := l_j;
                        WHILE l_scan <= l_last LOOP
                            l_row := l_groups(l_scan);
                            FOR c IN 0 .. g_trows(l_row).cnt - 1 LOOP
                                l_cell := g_trows(l_row).ini + c;
                                IF g_cells(l_cell).rs THEN
                                    l_last := GREATEST(l_last, l_scan + g_cells(l_cell).rsn - 1);
                                    IF l_last >= l_groups.COUNT THEN
                                        RAISE_APPLICATION_ERROR(-20735, 'RPT_LAYOUT: combinación vertical fuera del grupo.');
                                    END IF;
                                END IF;
                            END LOOP;
                            l_scan := l_scan + 1;
                        END LOOP;
                        l_cluster_end(l_j) := l_last;
                        l_j := l_last + 1;
                    END LOOP;
                END IF;
                l_new := FALSE;
                l_j := 0;
                WHILE l_j < l_groups.COUNT LOOP
                    l_last := l_cluster_end(l_j);
                    l_row := l_groups(l_j);
                    l_gkey := group_key(g_row, g_trows(l_row).g);
                    IF l_new OR NOT l_prev.EXISTS(l_j) OR l_prev(l_j) <> l_gkey THEN
                        l_new := TRUE;                -- cambia este grupo y los de adentro
                        FOR k IN l_j .. l_last LOOP
                            l_prev(k) := group_key(g_row, g_trows(l_groups(k)).g);
                        END LOOP;
                        IF NOT (l_vg OR g_trows(l_row).hx) OR l_vcounts.EXISTS(l_j || CHR(2) || l_gkey) THEN
                            FOR i IN 0 .. 2 * l_sums.COUNT - 1 LOOP   -- subtotales (suma y conteo) del grupo
                                l_key := UPPER(l_sums(TRUNC(i / 2))) || CASE WHEN MOD(i, 2) = 1 THEN c_cnt END;
                                IF l_totals.EXISTS(l_key) THEN
                                    g_sums(l_key).n := CASE WHEN l_gsums.EXISTS(l_j || CHR(2) || l_key || CHR(2) || l_gkey)
                                                            THEN l_gsums(l_j || CHR(2) || l_key || CHR(2) || l_gkey) ELSE 0 END;
                                END IF;
                            END LOOP;
                            l_cluster := row_slice(l_groups, l_j, l_last);
                            l_follow := table_row(p_table, l_body, 0, FALSE);
                            l_follow := l_follow + rows_height(
                                p_table, row_slice(l_groups, l_last + 1, l_groups.COUNT - 1));
                            IF g_y + rows_height(p_table, l_cluster) + l_follow > g_limit AND g_y > g_top + 0.01 THEN
                                l_continued := continued_header(l_j);
                                next_flow_page;
                                g_y := g_top;
                                draw_rows(p_table, l_continued);
                            END IF;
                            draw_rows(p_table, l_cluster);
                            g_sums := l_totals;
                        END IF;
                    END IF;
                    l_j := l_last + 1;
                END LOOP;
                IF l_visible(r) THEN data_row(p_table, l_body, l_page_header); END IF;
                IF l_gfooters.COUNT > 0 THEN
                    -- Los cierres se declaran de adentro hacia afuera. En una misma
                    -- fila pueden cerrarse primero la cuenta completa y luego su prefijo.
                    FOR f IN 0 .. l_gfooters.COUNT - 1 LOOP
                        l_gfooter_def := l_gfooters(f);
                        IF (r = l_n OR
                            group_key(g_row, g_footers(l_gfooter_def).g) <>
                            group_key(l_store, row_pos(r + 1), g_footers(l_gfooter_def).g))
                           AND (NOT (l_vg OR g_footers(l_gfooter_def).hx)
                                OR l_vcounts.EXISTS('F' || f || CHR(2) || group_key(g_row, g_footers(l_gfooter_def).g))) THEN
                            l_gkey := group_key(g_row, g_footers(l_gfooter_def).g);
                            FOR i IN 0 .. 2 * l_sums.COUNT - 1 LOOP   -- suma y conteo del grupo que cierra
                                l_key := UPPER(l_sums(TRUNC(i / 2))) || CASE WHEN MOD(i, 2) = 1 THEN c_cnt END;
                                IF l_totals.EXISTS(l_key) THEN
                                    g_sums(l_key).n := CASE WHEN l_gsums.EXISTS('F' || f || CHR(2) || l_key || CHR(2) || l_gkey)
                                                            THEN l_gsums('F' || f || CHR(2) || l_key || CHR(2) || l_gkey) ELSE 0 END;
                                END IF;
                            END LOOP;
                            -- Los totales cierran el detalle en su posición normal. GROUP_BOTTOM
                            -- solo desplaza las filas marcadas de la tabla siguiente.
                            -- Si el cierre salta de hoja, la nueva repite solo los títulos GROUP_REPEAT.
                            g_repeat_table := p_table;
                            g_repeat_rows := close_titles(l_page_header, g_footers(l_gfooter_def).g);
                            draw_rows(p_table, g_footers(l_gfooter_def).rs);
                            -- Párrafos y tablas que en el Word siguen a la tabla de datos: también
                            -- son del cierre del grupo y se dibujan con los datos de este grupo.
                            IF g_footers(l_gfooter_def).bl THEN
                                blocks(g_footers(l_gfooter_def).bln, TRUE);
                            END IF;
                            IF l_gfooter IS NOT NULL AND f = 0 THEN
                                IF l_before_bottom IS NOT NULL THEN
                                    draw_rows(l_before_bottom, g_tables(l_before_bottom).rs);
                                END IF;
                                IF l_gbottom IS NOT NULL THEN
                                    l_footer_h := rows_height(l_gbottom, g_tables(l_gbottom).rs);
                                    IF l_footer_h > g_limit - g_top THEN
                                        RAISE_APPLICATION_ERROR(-20736, 'RPT_LAYOUT: el bloque GROUP_BOTTOM no cabe en una pagina.');
                                    END IF;
                                    IF g_y + l_footer_h > g_limit THEN
                                        next_flow_page;
                                        g_y := g_top;
                                    END IF;
                                    g_y := g_limit - l_footer_h;
                                    draw_rows(l_gbottom, g_tables(l_gbottom).rs, FALSE);
                                END IF;
                            END IF;
                            g_repeat_table := NULL;
                            g_repeat_rows.DELETE;
                            g_sums := l_totals;
                        END IF;
                    END LOOP;
                END IF;
            END LOOP;
        END IF;
        draw_rows(p_table, l_footer);
        end_links;
    EXCEPTION
        WHEN OTHERS THEN
            IF DBMS_SQL.IS_OPEN(l_cursor) THEN DBMS_SQL.CLOSE_CURSOR(l_cursor); END IF;
            end_links;
            RAISE;
    END data_table;

    -- Alto de los bloques p_first .. p_last que se dibujan en el cuerpo (párrafos y tablas estáticas).
    FUNCTION range_height(p_list IN PLS_INTEGER, p_first IN PLS_INTEGER, p_last IN PLS_INTEGER) RETURN NUMBER IS
        l_block PLS_INTEGER;
        l_total NUMBER := 0;
    BEGIN
        FOR i IN p_first .. LEAST(p_last, g_blists(p_list).COUNT - 1) LOOP
            l_block := g_blists(p_list)(i);
            IF g_blocks(l_block).skip THEN CONTINUE; END IF;
            IF g_blocks(l_block).k = 'P' THEN
                l_total := l_total + paragraph(g_blocks(l_block).para, 0, 0, g_width, FALSE);
            ELSIF g_blocks(l_block).k = 'G' THEN
                l_total := l_total + rows_height(g_blocks(l_block).tbl, g_tables(g_blocks(l_block).tbl).rs);
            END IF;
        END LOOP;
        RETURN l_total;
    END range_height;

    PROCEDURE blocks(p_list IN PLS_INTEGER, p_flow IN BOOLEAN) IS
        l_block r_block;
        l_h     NUMBER;
        TYPE t_position IS RECORD (page_no PLS_INTEGER, y NUMBER);
        TYPE t_positions IS TABLE OF t_position INDEX BY VARCHAR2(30);
        TYPE t_lanes IS TABLE OF t_position INDEX BY PLS_INTEGER;
        l_tables t_positions;
        l_lanes t_lanes;
        l_origin t_position;
        l_start t_position;
        l_finish t_position;
        l_furthest t_position;
        l_lane PLS_INTEGER;
        l_id VARCHAR2(30);
        l_after VARCHAR2(30);
        l_left NUMBER;
        l_width NUMBER;
        l_active BOOLEAN := FALSE;

        FUNCTION later(p_left t_position, p_right t_position) RETURN t_position IS
        BEGIN
            IF p_left.page_no > p_right.page_no OR
               (p_left.page_no = p_right.page_no AND p_left.y >= p_right.y) THEN
                RETURN p_left;
            END IF;
            RETURN p_right;
        END later;
    BEGIN
        FOR i IN 0 .. g_blists(p_list).COUNT - 1 LOOP
            l_block := g_blocks(g_blists(p_list)(i));
            IF l_block.skip THEN CONTINUE; END IF;
            IF l_block.side THEN
                IF NOT p_flow OR l_block.k NOT IN ('G', 'D') THEN
                    RAISE_APPLICATION_ERROR(-20737, 'RPT_LAYOUT: columnas laterales solo en tablas del cuerpo.');
                END IF;
                IF l_block.s_start THEN
                    IF l_active THEN
                        RAISE_APPLICATION_ERROR(-20737, 'RPT_LAYOUT: grupos laterales anidados.');
                    END IF;
                    l_active := TRUE;
                    l_tables.DELETE;
                    l_lanes.DELETE;
                    l_left := g_left;
                    l_width := g_width;
                    l_origin.page_no := rpt_pdf.current_page;
                    l_origin.y := g_y;
                    l_furthest := l_origin;
                END IF;
                IF NOT l_active THEN
                    RAISE_APPLICATION_ERROR(-20737, 'RPT_LAYOUT: tabla lateral sin inicio de grupo.');
                END IF;
                l_lane := l_block.s_lane;
                l_id := l_block.s_id;
                l_after := l_block.s_after;
                l_start := l_origin;
                IF l_lanes.EXISTS(l_lane) THEN l_start := later(l_start, l_lanes(l_lane)); END IF;
                IF l_after IS NOT NULL THEN
                    IF NOT l_tables.EXISTS(l_after) THEN
                        RAISE_APPLICATION_ERROR(-20737, 'RPT_LAYOUT: dependencia AFTER inexistente.');
                    END IF;
                    l_start := later(l_start, l_tables(l_after));
                END IF;
                rpt_pdf.set_page(l_start.page_no);
                g_y := l_start.y;
                g_left := l_left + l_block.s_x;
                g_width := l_block.s_width;
                -- Espacio de Word de esta columna, después de resolver TABLE/AFTER.
                l_h := NVL(l_block.s_before, 0);
                ensure(l_h);
                g_y := g_y + l_h;
            ELSIF l_active THEN
                RAISE_APPLICATION_ERROR(-20737, 'RPT_LAYOUT: bloque normal dentro de un grupo lateral.');
            END IF;
            -- {{KEEP}} ... {{KEEP_END}}: si el bloque completo no cabe en lo que queda de la
            -- hoja pero sí en una hoja vacía, salta de página antes de dibujarlo.
            IF p_flow AND l_block.kg THEN
                l_h := range_height(p_list, i, i + l_block.kgn - 1);
                IF l_h <= g_limit - g_top THEN
                    ensure(l_h);
                END IF;
            END IF;
            CASE l_block.k
                WHEN 'P' THEN
                    l_h := paragraph(l_block.para, g_left, 0, g_width, FALSE);
                    IF p_flow THEN ensure(l_h); END IF;
                    g_y := g_y + paragraph(l_block.para, g_left, g_y, g_width, TRUE);
                WHEN 'G' THEN
                    draw_rows(l_block.tbl, g_tables(l_block.tbl).rs, p_flow);
                WHEN 'D' THEN
                    data_table(l_block.tbl);
            END CASE;
            IF l_block.side THEN
                l_h := NVL(l_block.s_tail, 0);
                ensure(l_h);
                g_y := g_y + l_h;
                l_finish.page_no := rpt_pdf.current_page;
                l_finish.y := g_y;
                l_tables(l_id) := l_finish;
                l_lanes(l_lane) := l_finish;
                l_furthest := later(l_furthest, l_finish);
                g_left := l_left;
                g_width := l_width;
                IF l_block.s_end THEN
                    rpt_pdf.set_page(l_furthest.page_no);
                    g_y := l_furthest.y;
                    l_active := FALSE;
                END IF;
            END IF;
        END LOOP;
        IF l_active THEN
            RAISE_APPLICATION_ERROR(-20737, 'RPT_LAYOUT: grupo lateral sin cierre.');
        END IF;
    END blocks;

    FUNCTION blocks_height(p_list IN PLS_INTEGER) RETURN NUMBER IS
        l_block PLS_INTEGER;
        l_total NUMBER := 0;
    BEGIN
        FOR i IN 0 .. g_blists(p_list).COUNT - 1 LOOP
            l_block := g_blists(p_list)(i);
            IF g_blocks(l_block).k = 'P' THEN
                l_total := l_total + paragraph(g_blocks(l_block).para, 0, 0, g_width, FALSE);
            ELSIF g_blocks(l_block).k = 'G' THEN
                l_total := l_total + rows_height(g_blocks(l_block).tbl, g_tables(g_blocks(l_block).tbl).rs);
            END IF;
        END LOOP;
        RETURN l_total;
    END blocks_height;

    -- ------------------------ Ejecución de RENDER ------------------------
    FUNCTION render(
        p_layout  IN CLOB,
        p_queries IN CLOB,
        p_values  IN CLOB,
        p_binds   IN t_binds,
        p_model   IN CLOB DEFAULT NULL
    ) RETURN BLOB IS
        l_layout JSON_OBJECT_T := JSON_OBJECT_T.parse(p_layout);
        l_model  JSON_OBJECT_T := CASE WHEN p_model IS NOT NULL THEN JSON_OBJECT_T.parse(p_model) END;
        l_names  JSON_ARRAY_T;
        l_page   JSON_OBJECT_T := l_layout.get_object('page');
        l_header JSON_ARRAY_T  := l_layout.get_array('header');
        l_footer JSON_ARRAY_T  := l_layout.get_array('footer');
        l_bottom JSON_ARRAY_T  := CASE WHEN l_layout.has('bottom') THEN l_layout.get_array('bottom') END;
        l_keys   JSON_KEY_LIST;
        l_header_h NUMBER;
        l_footer_h NUMBER;
        l_bottom_h NUMBER;
        l_height   NUMBER := l_page.get_number('h');
        -- Listas de bloques del diseño ya cargado (g_blists).
        l_header_list PLS_INTEGER;
        l_footer_list PLS_INTEGER;
        l_body_list   PLS_INTEGER;
        l_bottom_list PLS_INTEGER;
        l_pdf         BLOB;
    BEGIN
        g_queries := JSON_OBJECT_T.parse(p_queries);
        g_values  := JSON_OBJECT_T.parse(p_values);
        g_binds   := NVL(p_binds, t_binds());
        g_image_ids.DELETE;
        g_scalars.DELETE;
        g_loaded.DELETE;
        g_empty.DELETE;
        g_row.DELETE;
        g_ctx.DELETE;
        g_fresh.DELETE;
        g_repeat_table := NULL;           -- por si una ejecución anterior terminó con error
        g_repeat_rows.DELETE;
        g_formula_rows.DELETE;
        g_formula_calls := 0;
        close_formula_cursors;
        g_busy.DELETE;
        g_sumcache.DELETE;
        g_owner.DELETE;
        g_link_sig.DELETE;
        g_link_read.DELETE;
        g_link_keys.DELETE;
        g_keysets.DELETE;
        g_qrows.DELETE;
        g_qcached.DELETE;
        g_sumbuilt.DELETE;
        g_sumcols.DELETE;
        g_sumaccs.DELETE;
        g_scalar_sig.DELETE;
        g_link_pos.DELETE;
        g_package := NULL;
        g_formulas := NULL; g_holders := NULL; g_summaries := NULL; g_nulls := NULL;
        IF l_model IS NOT NULL THEN
            g_package   := DBMS_ASSERT.SIMPLE_SQL_NAME(l_model.get_string('package'));
            g_formulas  := l_model.get_object('formulas');
            g_holders   := l_model.get_object('placeholders');
            g_summaries := l_model.get_object('summaries');
            g_nulls     := CASE WHEN l_model.has('nulls') THEN l_model.get_object('nulls') END;
        END IF;
        -- El diseño se lee del JSON una sola vez; desde aquí se mide y dibuja con registros.
        clear_layout;
        l_header_list := load_blocks(l_header);
        l_footer_list := load_blocks(l_footer);
        l_body_list   := load_blocks(l_layout.get_array('body'));
        IF l_bottom IS NOT NULL THEN
            l_bottom_list := load_blocks(l_bottom);
        END IF;
        l_keys := g_queries.get_keys;               -- columna de Reports -> su consulta
        FOR i IN 1 .. l_keys.COUNT LOOP
            l_names := query_list(l_keys(i), 'columns');
            IF l_names IS NOT NULL THEN
                FOR j IN 0 .. l_names.get_size - 1 LOOP
                    IF NOT l_names.get(j).is_null AND NOT g_owner.EXISTS(l_names.get_string(j)) THEN
                        g_owner(l_names.get_string(j)) := l_keys(i);
                    END IF;
                END LOOP;
            END IF;
        END LOOP;
        g_now := SYSDATE;
        l_keys := g_values.get_keys;
        FOR i IN 1 .. l_keys.COUNT LOOP
            g_scalars(UPPER(l_keys(i))) := text_value(g_values.get_string(l_keys(i)));
        END LOOP;
        FOR i IN 1 .. g_binds.COUNT LOOP        -- los parámetros también se pueden imprimir
            DECLARE
                l t_value;
            BEGIN
                l.kind := g_binds(i).kind;
                l.t := g_binds(i).v_text;
                l.n := g_binds(i).v_number;
                l.d := g_binds(i).v_date;
                g_scalars(g_binds(i).name) := l;
            END;
        END LOOP;

        g_page_w := l_page.get_number('w');
        g_page_h := l_height;
        g_margin_top := l_page.get_number('mt');
        g_margin_bottom := l_page.get_number('mb');
        g_left  := l_page.get_number('ml');
        g_width := l_page.get_number('w') - g_left - l_page.get_number('mr');
        g_page := NULL; g_pages := NULL;          -- {{PAGE}} solo tiene sentido al dibujar encabezado y pie
        -- El ajuste automático mide texto también al calcular la altura de encabezado y pie.
        -- Las métricas de fuente de RPT_PDF deben estar listas antes de blocks_height.
        rpt_pdf.new_document(
            p_width_mm  => l_page.get_number('w'),
            p_height_mm => l_height
        );
        l_header_h := blocks_height(l_header_list);
        l_footer_h := blocks_height(l_footer_list);
        g_top   := GREATEST(l_page.get_number('mt'), l_page.get_number('hd') + l_header_h);
        g_limit := LEAST(l_height - l_page.get_number('mb'), l_height - l_page.get_number('fd') - l_footer_h);

        g_y := g_top;
        blocks(l_body_list, TRUE);
        IF l_bottom IS NOT NULL THEN
            l_bottom_h := blocks_height(l_bottom_list);
            IF l_bottom_h > g_limit - g_top THEN
                RAISE_APPLICATION_ERROR(-20736, 'RPT_LAYOUT: el bloque inferior no cabe en una página.');
            END IF;
            IF g_y + l_bottom_h > g_limit THEN
                next_flow_page;
                g_y := g_top;
            END IF;
            g_y := g_limit - l_bottom_h;
            blocks(l_bottom_list, FALSE);
        END IF;

        g_pages := rpt_pdf.page_count;
        FOR p IN 1 .. g_pages LOOP
            rpt_pdf.set_page(p);
            g_page := p;
            g_y := l_page.get_number('hd');
            blocks(l_header_list, FALSE);
            g_y := l_height - l_page.get_number('fd') - l_footer_h;
            blocks(l_footer_list, FALSE);
        END LOOP;
        close_formula_cursors;
        l_pdf := rpt_pdf.get_pdf;
        clear_layout;                             -- libera la memoria del diseño
        RETURN l_pdf;
    EXCEPTION
        WHEN OTHERS THEN
            close_formula_cursors;
            clear_layout;
            RAISE;
    END render;

END rpt_layout;
/
