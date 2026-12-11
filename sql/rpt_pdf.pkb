CREATE OR REPLACE PACKAGE BODY rpt_pdf AS
    -- El estado de páginas, fuentes, imágenes y buffers pertenece a este package.
    -- NEW_DOCUMENT libera los recursos del documento anterior antes de crear el siguiente.

    c_pt_per_mm CONSTANT NUMBER := 72 / 25.4;
    c_nls       CONSTANT VARCHAR2(40) := 'NLS_NUMERIC_CHARACTERS=''.,''';

    -- Anchos de Helvetica / Helvetica-Bold (WinAnsi 32..255, milésimas de em).
    -- La cursiva usa los mismos anchos que su variante recta.
    c_widths_regular CONSTANT VARCHAR2(1000) :=
        '278,278,355,556,556,889,667,191,333,333,389,584,278,333,278,278,556,556,556,556,556,556,556,556,556,' ||
        '556,278,278,584,584,584,556,1015,667,667,722,722,667,611,778,722,278,500,667,556,833,722,778,667,' ||
        '778,722,667,611,722,667,944,667,667,611,278,278,278,469,556,333,556,556,500,556,556,278,556,556,222,' ||
        '222,500,222,833,556,556,556,556,333,500,278,556,500,722,500,500,500,334,260,334,584,0,556,0,222,556,' ||
        '333,1000,556,556,333,1000,667,333,1000,0,611,0,0,222,222,333,333,350,556,1000,333,1000,500,333,944,' ||
        '0,500,667,278,333,556,556,556,556,260,556,333,737,370,556,584,333,737,552,400,549,333,333,333,576,' ||
        '537,333,333,333,365,556,834,834,834,611,667,667,667,667,667,667,1000,722,667,667,667,667,278,278,' ||
        '278,278,722,722,778,778,778,778,778,584,778,722,722,722,722,667,667,611,556,556,556,556,556,556,889,' ||
        '500,556,556,556,556,278,278,278,278,556,556,556,556,556,556,556,549,611,556,556,556,556,500,556,500';
    c_widths_bold CONSTANT VARCHAR2(1000) :=
        '278,333,474,556,556,889,722,238,333,333,389,584,278,333,278,278,556,556,556,556,556,556,556,556,556,' ||
        '556,333,333,584,584,584,611,975,722,722,722,722,667,611,778,722,278,556,722,611,833,722,778,667,778,' ||
        '722,667,611,722,667,944,667,667,611,333,278,333,584,556,333,556,611,556,611,556,333,611,611,278,278,' ||
        '556,278,889,611,611,611,611,389,556,333,611,556,778,556,556,500,389,280,389,584,0,556,0,278,556,500,' ||
        '1000,556,556,333,1000,667,333,1000,0,611,0,0,278,278,500,500,350,556,1000,333,1000,556,333,944,0,' ||
        '500,667,278,333,556,556,556,556,280,556,333,737,370,556,584,333,737,552,400,549,333,333,333,576,556,' ||
        '333,333,333,365,556,834,834,834,611,722,722,722,722,722,722,1000,722,667,667,667,667,278,278,278,' ||
        '278,722,722,778,778,778,778,778,584,778,722,722,722,722,667,667,611,556,556,556,556,556,556,889,556,' ||
        '556,556,556,556,278,278,278,278,611,611,611,611,611,611,611,549,611,611,611,611,611,556,611,556';

    TYPE t_widths IS TABLE OF PLS_INTEGER INDEX BY PLS_INTEGER;
    TYPE t_blobs  IS TABLE OF BLOB INDEX BY PLS_INTEGER;
    TYPE t_width_cache IS TABLE OF PLS_INTEGER INDEX BY VARCHAR2(400);
    TYPE t_rgb_cache   IS TABLE OF VARCHAR2(100) INDEX BY VARCHAR2(30);

    g_w_regular   t_widths;
    g_w_bold      t_widths;
    g_pages       t_blobs;
    g_page_count  PLS_INTEGER := 0;
    g_current     PLS_INTEGER := 0;
    g_width_pt    NUMBER;
    g_height_pt   NUMBER;
    g_font        PLS_INTEGER := c_regular;
    g_size        NUMBER := 8;
    g_text_rgb    VARCHAR2(6) := '000000';
    -- Rendimiento: las instrucciones de una página se juntan en memoria y se escriben al BLOB
    -- por bloques (un WRITEAPPEND por instrucción es lo más caro en reportes de miles de filas).
    c_buffer_max  CONSTANT PLS_INTEGER := 30000;   -- bytes; deja margen bajo el límite de 32767
    g_buffer      VARCHAR2(32767);
    g_buffer_page PLS_INTEGER := 0;
    -- Ancho (milésimas de em) de textos ya medidos: en un reporte se repiten mucho las mismas
    -- palabras y números. La clave es el texto en hexadecimal, así no depende de NLS_SORT.
    c_cache_max   CONSTANT PLS_INTEGER := 50000;
    g_width_cache t_width_cache;
    -- Compresión /FlateDecode de las páginas (clase Java RptZlib, rpt_zlib.sql). Nivel 6: el
    -- habitual de zlib; las páginas de un reporte quedan en una décima parte o menos.
    c_deflate_level CONSTANT PLS_INTEGER := 6;
    g_compress      BOOLEAN := TRUE;
    g_compress_err  VARCHAR2(4000);
    -- Colores ya convertidos a "r g b": un reporte usa pocos colores, pero cada texto, línea
    -- y rectángulo los vuelve a pedir (millones de veces en los reportes grandes).
    c_rgb_max     CONSTANT PLS_INTEGER := 1000;
    g_rgb_cache   t_rgb_cache;
    -- Imágenes JPEG/PNG del documento: cada una es un objeto del PDF, que las hojas reutilizan.
    TYPE r_image IS RECORD (
        data   BLOB,                 -- copia temporal del archivo (se libera con NEW_DOCUMENT)
        mask   BLOB,                 -- canal alfa del PNG, como SMask del PDF
        width  PLS_INTEGER,          -- píxeles
        height PLS_INTEGER,
        colors VARCHAR2(12),         -- DeviceGray, DeviceRGB o DeviceCMYK
        invert BOOLEAN,              -- CMYK de Adobe: tintas guardadas invertidas
        codec VARCHAR2(12)           -- DCTDecode (JPEG) o FlateDecode (PNG)
    );
    TYPE t_images IS TABLE OF r_image INDEX BY PLS_INTEGER;
    c_images_max  CONSTANT PLS_INTEGER := 500;   -- archivos distintos por documento
    g_images      t_images;
    -- Capa de fondo de cada hoja (imágenes "Detrás del texto"): se escribe antes que el resto de
    -- la hoja, así queda debajo aunque el encabezado se dibuje al final.
    g_under       t_blobs;

    -- ------------------------ Medidas, codificación y buffers ------------------------
    PROCEDURE load_widths(p_list IN VARCHAR2, p_target IN OUT NOCOPY t_widths) IS
        l_code PLS_INTEGER := 32;
        l_pos  PLS_INTEGER := 1;
        l_next PLS_INTEGER;
    BEGIN
        LOOP
            l_next := INSTR(p_list, ',', l_pos);
            p_target(l_code) := TO_NUMBER(SUBSTR(p_list, l_pos,
                CASE WHEN l_next = 0 THEN LENGTH(p_list) + 1 ELSE l_next END - l_pos));
            EXIT WHEN l_next = 0;
            l_pos  := l_next + 1;
            l_code := l_code + 1;
        END LOOP;
    END load_widths;

    FUNCTION num(p_value IN NUMBER) RETURN VARCHAR2 IS
    BEGIN
        RETURN TO_CHAR(ROUND(p_value, 3), 'FM9999990.999', c_nls);
    END num;

    FUNCTION pt(p_mm IN NUMBER) RETURN VARCHAR2 IS
    BEGIN
        RETURN num(p_mm * c_pt_per_mm);
    END pt;

    FUNCTION y_pt(p_mm IN NUMBER) RETURN VARCHAR2 IS
    BEGIN
        RETURN num(g_height_pt - p_mm * c_pt_per_mm);
    END y_pt;

    FUNCTION rgb_calc(p_hex IN VARCHAR2) RETURN VARCHAR2 IS
    BEGIN
        RETURN num(TO_NUMBER(SUBSTR(p_hex, 1, 2), 'XX') / 255) || ' ' ||
               num(TO_NUMBER(SUBSTR(p_hex, 3, 2), 'XX') / 255) || ' ' ||
               num(TO_NUMBER(SUBSTR(p_hex, 5, 2), 'XX') / 255);
    END rgb_calc;

    FUNCTION rgb(p_hex IN VARCHAR2) RETURN VARCHAR2 IS
        l_rgb VARCHAR2(100);
    BEGIN
        IF p_hex IS NULL OR LENGTH(p_hex) > 30 THEN
            RETURN rgb_calc(p_hex);
        END IF;
        IF g_rgb_cache.EXISTS(p_hex) THEN
            RETURN g_rgb_cache(p_hex);
        END IF;
        l_rgb := rgb_calc(p_hex);
        IF g_rgb_cache.COUNT < c_rgb_max THEN
            g_rgb_cache(p_hex) := l_rgb;
        END IF;
        RETURN l_rgb;
    END rgb;

    -- Clase Java RptZlib: se resuelve al llamarla, así el paquete compila aunque no esté.
    FUNCTION zlib_deflate(p_src IN BLOB, p_level IN NUMBER) RETURN BLOB
    AS LANGUAGE JAVA NAME 'RptZlib.deflate(oracle.sql.BLOB, int) return oracle.sql.BLOB';
    FUNCTION png_rgb(p_src IN BLOB) RETURN BLOB
    AS LANGUAGE JAVA NAME 'RptZlib.pngRgb(oracle.sql.BLOB) return oracle.sql.BLOB';
    FUNCTION png_alpha(p_src IN BLOB) RETURN BLOB
    AS LANGUAGE JAVA NAME 'RptZlib.pngAlpha(oracle.sql.BLOB) return oracle.sql.BLOB';

    FUNCTION to_ansi(p_text IN VARCHAR2) RETURN RAW IS
    BEGIN
        RETURN UTL_I18N.STRING_TO_RAW(p_text, 'WE8MSWIN1252');
    END to_ansi;

    PROCEDURE append(p_lob IN OUT NOCOPY BLOB, p_text IN VARCHAR2) IS
        l_raw RAW(32767) := to_ansi(p_text);
    BEGIN
        IF l_raw IS NOT NULL THEN
            DBMS_LOB.WRITEAPPEND(p_lob, UTL_RAW.LENGTH(l_raw), l_raw);
        END IF;
    END append;

    -- Pasa al BLOB de su página lo acumulado en el buffer.
    PROCEDURE flush_buffer IS
    BEGIN
        IF g_buffer IS NOT NULL AND g_buffer_page BETWEEN 1 AND g_page_count THEN
            append(g_pages(g_buffer_page), g_buffer);
        END IF;
        g_buffer := NULL;
    END flush_buffer;

    PROCEDURE out(p_text IN VARCHAR2) IS
    BEGIN
        IF g_current = 0 THEN
            RAISE_APPLICATION_ERROR(-20700, 'RPT_PDF: llame a NEW_DOCUMENT antes de dibujar.');
        END IF;
        IF g_buffer_page <> g_current THEN          -- el buffer es de una sola página
            flush_buffer;
            g_buffer_page := g_current;
        END IF;
        IF NVL(LENGTHB(g_buffer), 0) + NVL(LENGTHB(p_text), 0) + 1 > c_buffer_max THEN
            flush_buffer;
        END IF;
        IF NVL(LENGTHB(p_text), 0) + 1 > c_buffer_max THEN
            append(g_pages(g_current), p_text || CHR(10));   -- instrucción enorme: directo
        ELSE
            g_buffer := g_buffer || p_text || CHR(10);
        END IF;
    END out;

    FUNCTION escape_text(p_text IN VARCHAR2) RETURN VARCHAR2 IS
    BEGIN
        RETURN REPLACE(REPLACE(REPLACE(p_text, '\', '\\'), '(', '\('), ')', '\)');
    END escape_text;

    -- ------------------------ Estado del documento y páginas ------------------------
    PROCEDURE new_document(
        p_landscape IN BOOLEAN DEFAULT FALSE,
        p_width_mm  IN NUMBER DEFAULT NULL,
        p_height_mm IN NUMBER DEFAULT NULL
    ) IS
    BEGIN
        g_buffer := NULL;                            -- lo pendiente era del documento anterior
        g_buffer_page := 0;
        FOR i IN 1 .. g_page_count LOOP
            IF DBMS_LOB.ISTEMPORARY(g_pages(i)) = 1 THEN
                DBMS_LOB.FREETEMPORARY(g_pages(i));
            END IF;
        END LOOP;
        g_pages.DELETE;
        FOR i IN 1 .. g_images.COUNT LOOP
            IF DBMS_LOB.ISTEMPORARY(g_images(i).data) = 1 THEN
                DBMS_LOB.FREETEMPORARY(g_images(i).data);
            END IF;
            IF g_images(i).mask IS NOT NULL AND DBMS_LOB.ISTEMPORARY(g_images(i).mask) = 1 THEN
                DBMS_LOB.FREETEMPORARY(g_images(i).mask);
            END IF;
        END LOOP;
        g_images.DELETE;
        DECLARE
            l_page PLS_INTEGER := g_under.FIRST;
        BEGIN
            WHILE l_page IS NOT NULL LOOP
                IF DBMS_LOB.ISTEMPORARY(g_under(l_page)) = 1 THEN
                    DBMS_LOB.FREETEMPORARY(g_under(l_page));
                END IF;
                l_page := g_under.NEXT(l_page);
            END LOOP;
        END;
        g_under.DELETE;
        g_page_count := 0;
        g_current    := 0;
        g_width_pt   := 210 * c_pt_per_mm;
        g_height_pt  := 297 * c_pt_per_mm;
        IF p_width_mm IS NOT NULL OR p_height_mm IS NOT NULL THEN
            IF p_width_mm IS NULL OR p_height_mm IS NULL
               OR p_width_mm NOT BETWEEN 10 AND 1000
               OR p_height_mm NOT BETWEEN 10 AND 1000 THEN
                RAISE_APPLICATION_ERROR(-20708, 'RPT_PDF: tamaño de página inválido.');
            END IF;
            g_width_pt := p_width_mm * c_pt_per_mm;
            g_height_pt := p_height_mm * c_pt_per_mm;
        ELSIF p_landscape THEN
            g_width_pt  := 297 * c_pt_per_mm;
            g_height_pt := 210 * c_pt_per_mm;
        END IF;
        IF g_w_regular.COUNT = 0 THEN
            load_widths(c_widths_regular, g_w_regular);
            load_widths(c_widths_bold, g_w_bold);
        END IF;
        new_page;
    END new_document;

    PROCEDURE new_page IS
        l_page BLOB;
    BEGIN
        DBMS_LOB.CREATETEMPORARY(l_page, TRUE);
        g_page_count := g_page_count + 1;
        g_pages(g_page_count) := l_page;
        g_current := g_page_count;
    END new_page;

    FUNCTION page_count RETURN PLS_INTEGER IS BEGIN RETURN g_page_count; END;
    FUNCTION current_page RETURN PLS_INTEGER IS BEGIN RETURN g_current; END;
    FUNCTION page_width_mm RETURN NUMBER IS BEGIN RETURN g_width_pt / c_pt_per_mm; END;
    FUNCTION page_height_mm RETURN NUMBER IS BEGIN RETURN g_height_pt / c_pt_per_mm; END;

    PROCEDURE set_page(p_page IN PLS_INTEGER) IS
    BEGIN
        IF p_page NOT BETWEEN 1 AND g_page_count THEN
            RAISE_APPLICATION_ERROR(-20701, 'RPT_PDF: página inexistente ' || p_page || '.');
        END IF;
        g_current := p_page;
    END set_page;

    -- ------------------------ Composición de página ------------------------
    PROCEDURE set_font(p_style IN PLS_INTEGER, p_size_pt IN NUMBER) IS
    BEGIN
        g_font := p_style;
        g_size := p_size_pt;
    END set_font;

    PROCEDURE set_text_color(p_rgb IN VARCHAR2) IS
    BEGIN
        g_text_rgb := UPPER(p_rgb);
    END set_text_color;

    FUNCTION text_width_mm(p_text IN VARCHAR2) RETURN NUMBER IS
        l_raw   RAW(32767);
        l_hex   VARCHAR2(32767);
        l_total PLS_INTEGER := 0;
        l_code  PLS_INTEGER;
        l_bold  BOOLEAN := g_font IN (c_bold, c_bold_italic);
        l_key   VARCHAR2(400);
    BEGIN
        IF p_text IS NULL THEN
            RETURN 0;
        END IF;
        IF LENGTHB(p_text) <= 190 THEN
            l_key := CASE WHEN l_bold THEN 'B' ELSE 'R' END || RAWTOHEX(UTL_RAW.CAST_TO_RAW(p_text));
            IF g_width_cache.EXISTS(l_key) THEN
                RETURN g_width_cache(l_key) * g_size / 1000 / c_pt_per_mm;
            END IF;
        END IF;
        l_raw := to_ansi(p_text);
        l_hex := RAWTOHEX(l_raw);
        FOR i IN 1 .. UTL_RAW.LENGTH(l_raw) LOOP
            l_code := TO_NUMBER(SUBSTR(l_hex, 2 * i - 1, 2), 'XX');
            IF l_code >= 32 THEN
                l_total := l_total + CASE WHEN l_bold THEN g_w_bold(l_code) ELSE g_w_regular(l_code) END;
            END IF;
        END LOOP;
        IF l_key IS NOT NULL THEN
            IF g_width_cache.COUNT >= c_cache_max THEN
                g_width_cache.DELETE;
            END IF;
            g_width_cache(l_key) := l_total;
        END IF;
        RETURN l_total * g_size / 1000 / c_pt_per_mm;
    END text_width_mm;

    PROCEDURE text(
        p_x     IN NUMBER,
        p_y     IN NUMBER,
        p_text  IN VARCHAR2,
        p_align IN VARCHAR2 DEFAULT 'L',
        p_width IN NUMBER   DEFAULT 0
    ) IS
        l_x NUMBER := p_x;
    BEGIN
        IF p_text IS NULL THEN
            RETURN;
        END IF;
        IF p_align = 'R' THEN
            l_x := p_x + p_width - text_width_mm(p_text);
        ELSIF p_align = 'C' THEN
            l_x := p_x + (p_width - text_width_mm(p_text)) / 2;
        END IF;
        out('BT /F' || g_font || ' ' || num(g_size) || ' Tf ' || rgb(g_text_rgb) || ' rg '
            || pt(l_x) || ' ' || y_pt(p_y) || ' Td (' || escape_text(p_text) || ') Tj ET');
    END text;

    PROCEDURE line(
        p_x1 IN NUMBER, p_y1 IN NUMBER, p_x2 IN NUMBER, p_y2 IN NUMBER,
        p_width_pt IN NUMBER DEFAULT 0.5, p_rgb IN VARCHAR2 DEFAULT '000000',
        p_style IN VARCHAR2 DEFAULT 'single'
    ) IS
        l_style VARCHAR2(30) := LOWER(NVL(p_style, 'single'));
        l_width NUMBER := NVL(p_width_pt, 0.5);
        l_pattern VARCHAR2(400);
        l_cap VARCHAR2(10) := '0 J ';
        l_length NUMBER := SQRT(POWER(p_x2 - p_x1, 2) + POWER(p_y2 - p_y1, 2));

        -- El grosor de double/triple es el ancho TOTAL, incluidos sus espacios.
        -- Desplazamientos perpendiculares en puntos, válidos también para bordes verticales.
        PROCEDURE stroke(p_offset IN NUMBER, p_width IN NUMBER) IS
            l_dx NUMBER := -(p_y2 - p_y1) / l_length * p_offset / c_pt_per_mm;
            l_dy NUMBER :=  (p_x2 - p_x1) / l_length * p_offset / c_pt_per_mm;
        BEGIN
            out('q ' || num(p_width) || ' w ' || rgb(p_rgb) || ' RG ' || l_cap || l_pattern
                || pt(p_x1 + l_dx) || ' ' || y_pt(p_y1 + l_dy) || ' m '
                || pt(p_x2 + l_dx) || ' ' || y_pt(p_y2 + l_dy) || ' l S Q');
        END stroke;
    BEGIN
        IF l_style IN ('none', 'nil') OR l_length = 0 THEN RETURN; END IF;
        IF l_width <= 0 THEN
            RAISE_APPLICATION_ERROR(-20703, 'RPT_PDF: grosor de linea no positivo.');
        END IF;
        -- Los patrones se expresan en puntos y escalan con el grosor del borde.
        CASE l_style
            WHEN 'single' THEN l_pattern := '[] 0 d ';
            WHEN 'thick' THEN l_pattern := '[] 0 d '; -- el grosor procede de w:sz de Word
            WHEN 'dotted' THEN
                l_cap := '1 J ';
                l_pattern := '[0 ' || num(3 * l_width) || '] 0 d ';
            WHEN 'dashed' THEN l_pattern := '[' || num(4 * l_width) || ' ' || num(3 * l_width) || '] 0 d ';
            WHEN 'dashsmallgap' THEN l_pattern := '[' || num(4 * l_width) || ' ' || num(l_width) || '] 0 d ';
            WHEN 'dotdash' THEN l_pattern := '[' || num(4 * l_width) || ' ' || num(2 * l_width)
                || ' ' || num(l_width) || ' ' || num(2 * l_width) || '] 0 d ';
            WHEN 'dotdotdash' THEN l_pattern := '[' || num(4 * l_width) || ' ' || num(2 * l_width)
                || ' ' || num(l_width) || ' ' || num(2 * l_width)
                || ' ' || num(l_width) || ' ' || num(2 * l_width) || '] 0 d ';
            WHEN 'double' THEN l_pattern := '[] 0 d ';
            WHEN 'triple' THEN l_pattern := '[] 0 d ';
            ELSE RAISE_APPLICATION_ERROR(-20703, 'RPT_PDF: estilo de linea no admitido.');
        END CASE;
        IF l_style = 'double' THEN
            stroke(-l_width / 3, l_width / 3);
            stroke(l_width / 3, l_width / 3);
        ELSIF l_style = 'triple' THEN
            stroke(-2 * l_width / 5, l_width / 5);
            stroke(0, l_width / 5);
            stroke(2 * l_width / 5, l_width / 5);
        ELSE
            stroke(0, l_width);
        END IF;
    END line;

    PROCEDURE rect(
        p_x IN NUMBER, p_y IN NUMBER, p_w IN NUMBER, p_h IN NUMBER,
        p_fill     IN VARCHAR2 DEFAULT NULL,
        p_stroke   IN VARCHAR2 DEFAULT '000000',
        p_width_pt IN NUMBER   DEFAULT 0.5
    ) IS
        l_op VARCHAR2(1);
    BEGIN
        l_op := CASE
            WHEN p_fill IS NOT NULL AND p_stroke IS NOT NULL THEN 'B'
            WHEN p_fill IS NOT NULL THEN 'f'
            WHEN p_stroke IS NOT NULL THEN 'S'
        END;
        IF l_op IS NULL THEN
            RETURN;
        END IF;
        out('q ' || num(p_width_pt) || ' w '
            || CASE WHEN p_fill IS NOT NULL THEN rgb(p_fill) || ' rg ' END
            || CASE WHEN p_stroke IS NOT NULL THEN rgb(p_stroke) || ' RG ' END
            || pt(p_x) || ' ' || y_pt(p_y + p_h) || ' ' || pt(p_w) || ' ' || pt(p_h) || ' re ' || l_op || ' Q');
    END rect;

    -- ------------------------ Imágenes JPEG y capas ------------------------
    -- Lee del JPEG lo que el PDF necesita (tamaño en píxeles y espacio de color) recorriendo
    -- sus segmentos hasta el encabezado de cuadro (SOF). El archivo no se decodifica.
    FUNCTION jpeg_info(p_data IN BLOB) RETURN r_image IS
        l_len    PLS_INTEGER := DBMS_LOB.GETLENGTH(p_data);
        l_pos    PLS_INTEGER := 3;                 -- después de FFD8
        l_marker PLS_INTEGER;
        l_size   PLS_INTEGER;
        l_img    r_image;
        l_adobe  BOOLEAN := FALSE;
        l_found  BOOLEAN := FALSE;

        PROCEDURE fail(p_reason IN VARCHAR2) IS
        BEGIN
            RAISE_APPLICATION_ERROR(-20710, 'RPT_PDF: la imagen ' || p_reason || '.');
        END fail;

        -- Entero sin signo de p_bytes bytes en p_at; p_little: orden Intel (EXIF "II").
        FUNCTION uint(p_at IN NUMBER, p_bytes IN PLS_INTEGER, p_little IN BOOLEAN DEFAULT FALSE)
            RETURN NUMBER IS
            l_raw RAW(4);
        BEGIN
            IF p_at < 1 OR p_at + p_bytes - 1 > l_len THEN
                fail('es un JPEG incompleto o dañado');
            END IF;
            l_raw := DBMS_LOB.SUBSTR(p_data, p_bytes, p_at);
            IF p_little THEN
                l_raw := UTL_RAW.REVERSE(l_raw);
            END IF;
            RETURN TO_NUMBER(RAWTOHEX(l_raw), 'XXXXXXXX');
        END uint;

        -- Orientación EXIF (APP1): el PDF no la aplica, así que una foto "girada" por la cámara
        -- saldría de costado. Se rechaza para que el archivo se guarde ya derecho.
        PROCEDURE check_orientation(p_start IN PLS_INTEGER, p_end IN PLS_INTEGER) IS
            l_tiff   PLS_INTEGER := p_start + 6;     -- después de 'Exif' 00 00
            l_little BOOLEAN;
            l_ifd    NUMBER;                              -- desplazamiento de 4 bytes (hasta 4 GB)
            l_count  PLS_INTEGER;
            l_entry  NUMBER;
            l_value  PLS_INTEGER;
        BEGIN
            IF p_end - p_start < 14 OR DBMS_LOB.SUBSTR(p_data, 6, p_start) <> HEXTORAW('457869660000') THEN
                RETURN;                                       -- APP1 que no es EXIF (XMP, etc.)
            END IF;
            IF DBMS_LOB.SUBSTR(p_data, 2, l_tiff) = HEXTORAW('4949') THEN
                l_little := TRUE;
            ELSIF DBMS_LOB.SUBSTR(p_data, 2, l_tiff) = HEXTORAW('4D4D') THEN
                l_little := FALSE;
            ELSE
                RETURN;
            END IF;
            l_ifd := l_tiff + uint(l_tiff + 4, 4, l_little);
            IF l_ifd + 1 > p_end THEN RETURN; END IF;
            l_count := uint(l_ifd, 2, l_little);
            FOR k IN 0 .. l_count - 1 LOOP
                l_entry := l_ifd + 2 + 12 * k;
                EXIT WHEN l_entry + 11 > p_end;
                IF uint(l_entry, 2, l_little) = 274 THEN      -- 0x0112 Orientation (SHORT)
                    l_value := uint(l_entry + 8, 2, l_little);
                    IF l_value BETWEEN 2 AND 8 THEN
                        fail('tiene una rotación EXIF (la cámara la guardó girada); ábrala en un editor, '
                             || 'gírela y guárdela de nuevo antes de subirla a Static Application Files');
                    END IF;
                    RETURN;
                END IF;
            END LOOP;
        END check_orientation;
    BEGIN
        IF l_len IS NULL OR l_len < 4 OR DBMS_LOB.SUBSTR(p_data, 2, 1) <> HEXTORAW('FFD8') THEN
            fail('no es un JPEG ni un PNG válido');
        END IF;
        WHILE NOT l_found LOOP
            IF l_pos + 3 > l_len THEN
                fail('es un JPEG sin tamaño o dañado');
            END IF;
            IF uint(l_pos, 1) <> 255 THEN
                fail('es un JPEG dañado');
            END IF;
            l_marker := uint(l_pos + 1, 1);
            IF l_marker = 255 THEN                            -- byte de relleno
                l_pos := l_pos + 1;
            ELSIF l_marker = 1 OR l_marker BETWEEN 208 AND 215 THEN
                l_pos := l_pos + 2;                           -- TEM y RSTn no tienen longitud
            ELSE
                l_size := uint(l_pos + 2, 2);
                IF l_size < 2 THEN
                    fail('es un JPEG dañado');
                END IF;
                IF l_marker IN (192, 193, 194) THEN           -- SOF0 base, SOF1 extendido, SOF2 progresivo
                    IF uint(l_pos + 4, 1) <> 8 THEN
                        fail('usa una profundidad de color distinta de 8 bits');
                    END IF;
                    l_img.height := uint(l_pos + 5, 2);
                    l_img.width  := uint(l_pos + 7, 2);
                    l_img.colors := CASE uint(l_pos + 9, 1)
                                        WHEN 1 THEN 'DeviceGray'
                                        WHEN 3 THEN 'DeviceRGB'
                                        WHEN 4 THEN 'DeviceCMYK'
                                    END;
                    IF l_img.colors IS NULL THEN
                        fail('usa un espacio de color no admitido');
                    END IF;
                    IF l_img.width = 0 OR l_img.height = 0 THEN
                        fail('no indica su tamaño en píxeles');
                    END IF;
                    l_found := TRUE;
                ELSIF l_marker BETWEEN 195 AND 207 AND l_marker NOT IN (196, 200, 204) THEN
                    fail('usa una compresión JPEG que los lectores de PDF no muestran (sin pérdida o aritmética)');
                ELSIF l_marker = 225 THEN                     -- APP1: EXIF
                    check_orientation(l_pos + 4, l_pos + 1 + l_size);
                ELSIF l_marker = 238 AND l_size >= 7
                      AND DBMS_LOB.SUBSTR(p_data, 5, l_pos + 4) = UTL_RAW.CAST_TO_RAW('Adobe') THEN
                    l_adobe := TRUE;                          -- APP14 de Adobe
                ELSIF l_marker IN (217, 218) THEN             -- EOI o SOS antes del SOF
                    fail('es un JPEG sin tamaño o dañado');
                END IF;
                l_pos := l_pos + 2 + l_size;
            END IF;
        END LOOP;
        l_img.invert := l_adobe AND l_img.colors = 'DeviceCMYK';
        l_img.codec := 'DCTDecode';
        RETURN l_img;
    END jpeg_info;

    FUNCTION add_image(p_data IN BLOB) RETURN PLS_INTEGER IS
        l_img r_image;
        l_id  PLS_INTEGER;
    BEGIN
        IF g_current = 0 THEN
            RAISE_APPLICATION_ERROR(-20700, 'RPT_PDF: llame a NEW_DOCUMENT antes de dibujar.');
        END IF;
        IF g_images.COUNT >= c_images_max THEN
            RAISE_APPLICATION_ERROR(-20712, 'RPT_PDF: el documento usa más de ' || c_images_max
                || ' imágenes distintas.');
        END IF;
        IF p_data IS NULL THEN
            RAISE_APPLICATION_ERROR(-20710, 'RPT_PDF: la imagen está vacía.');
        END IF;
        IF DBMS_LOB.SUBSTR(p_data, 8, 1) = HEXTORAW('89504E470D0A1A0A') THEN
            IF DBMS_LOB.GETLENGTH(p_data) < 24 THEN
                RAISE_APPLICATION_ERROR(-20710, 'RPT_PDF: el PNG está incompleto.');
            END IF;
            l_img.width := TO_NUMBER(RAWTOHEX(DBMS_LOB.SUBSTR(p_data, 4, 17)), 'XXXXXXXX');
            l_img.height := TO_NUMBER(RAWTOHEX(DBMS_LOB.SUBSTR(p_data, 4, 21)), 'XXXXXXXX');
            IF l_img.width <= 0 OR l_img.height <= 0 OR l_img.width > 20000 OR l_img.height > 20000
               OR l_img.width * l_img.height > 40000000 THEN
                RAISE_APPLICATION_ERROR(-20710, 'RPT_PDF: tamaño PNG no admitido.');
            END IF;
            l_img.colors := 'DeviceRGB';
            l_img.invert := FALSE;
            l_img.codec := 'FlateDecode';
            BEGIN
                l_img.data := png_rgb(p_data);
                l_img.mask := png_alpha(p_data);
            EXCEPTION
                WHEN OTHERS THEN
                    IF l_img.data IS NOT NULL AND DBMS_LOB.ISTEMPORARY(l_img.data) = 1 THEN
                        DBMS_LOB.FREETEMPORARY(l_img.data);
                    END IF;
                    RAISE_APPLICATION_ERROR(-20710,
                        'RPT_PDF: no se pudo leer el PNG. Instale rpt_zlib.sql (Oracle JVM). ' || SQLERRM);
            END;
        ELSE
            l_img := jpeg_info(p_data);
        END IF;
        l_id := g_images.COUNT + 1;
        g_images(l_id).width := l_img.width;
        g_images(l_id).height := l_img.height;
        g_images(l_id).colors := l_img.colors;
        g_images(l_id).invert := l_img.invert;
        g_images(l_id).codec := l_img.codec;
        -- Las copias pertenecen al estado del documento y se liberan en NEW_DOCUMENT.
        DBMS_LOB.CREATETEMPORARY(g_images(l_id).data, TRUE);
        IF l_img.codec = 'DCTDecode' THEN
            DBMS_LOB.COPY(g_images(l_id).data, p_data, DBMS_LOB.GETLENGTH(p_data));
        ELSE
            DBMS_LOB.COPY(g_images(l_id).data, l_img.data, DBMS_LOB.GETLENGTH(l_img.data));
            DBMS_LOB.FREETEMPORARY(l_img.data);
            IF l_img.mask IS NOT NULL THEN
                DBMS_LOB.CREATETEMPORARY(g_images(l_id).mask, TRUE);
                DBMS_LOB.COPY(g_images(l_id).mask, l_img.mask, DBMS_LOB.GETLENGTH(l_img.mask));
                DBMS_LOB.FREETEMPORARY(l_img.mask);
            END IF;
        END IF;
        RETURN l_id;
    END add_image;

    PROCEDURE check_image(p_image IN PLS_INTEGER) IS
    BEGIN
        IF p_image IS NULL OR NOT g_images.EXISTS(p_image) THEN
            RAISE_APPLICATION_ERROR(-20711, 'RPT_PDF: imagen inexistente ' || p_image || '.');
        END IF;
    END check_image;

    FUNCTION image_width_px(p_image IN PLS_INTEGER) RETURN PLS_INTEGER IS
    BEGIN
        check_image(p_image);
        RETURN g_images(p_image).width;
    END image_width_px;

    FUNCTION image_height_px(p_image IN PLS_INTEGER) RETURN PLS_INTEGER IS
    BEGIN
        check_image(p_image);
        RETURN g_images(p_image).height;
    END image_height_px;

    PROCEDURE image(
        p_image IN PLS_INTEGER,
        p_x     IN NUMBER,
        p_y     IN NUMBER,
        p_w     IN NUMBER,
        p_h     IN NUMBER,
        p_mode  IN VARCHAR2 DEFAULT 'N'
    ) IS
        l_mode VARCHAR2(10) := UPPER(NVL(p_mode, 'N'));
        l_cmd  VARCHAR2(400);
        l_lob  BLOB;
    BEGIN
        check_image(p_image);
        IF l_mode NOT IN ('N', 'M', 'B') THEN
            RAISE_APPLICATION_ERROR(-20711, 'RPT_PDF: modo de imagen no admitido ' || p_mode || '.');
        END IF;
        -- El PNG con transparencia ya tiene SMask: Multiplicar alteraría sus colores.
        IF l_mode = 'M' AND g_images(p_image).mask IS NOT NULL THEN l_mode := 'N'; END IF;
        IF g_current = 0 THEN
            RAISE_APPLICATION_ERROR(-20700, 'RPT_PDF: llame a NEW_DOCUMENT antes de dibujar.');
        END IF;
        IF p_w IS NULL OR p_h IS NULL OR p_w <= 0 OR p_h <= 0 THEN
            RETURN;
        END IF;
        -- La imagen ocupa el cuadrado unidad: cm la lleva al rectángulo (origen abajo a la izquierda).
        l_cmd := 'q ' || CASE WHEN l_mode = 'M' THEN '/GSM gs ' END
            || pt(p_w) || ' 0 0 ' || pt(p_h) || ' ' || pt(p_x) || ' ' || y_pt(p_y + p_h)
            || ' cm /Im' || p_image || ' Do Q';
        IF l_mode = 'B' THEN
            IF NOT g_under.EXISTS(g_current) THEN
                DBMS_LOB.CREATETEMPORARY(l_lob, TRUE);
                g_under(g_current) := l_lob;
            END IF;
            append(g_under(g_current), l_cmd || CHR(10));
        ELSE
            out(l_cmd);
        END IF;
    END image;

    PROCEDURE missing_image(
        p_x     IN NUMBER,
        p_y     IN NUMBER,
        p_w     IN NUMBER,
        p_h     IN NUMBER,
        p_label IN VARCHAR2
    ) IS
        c_gray  CONSTANT VARCHAR2(6) := '8A8F96';
        l_font  PLS_INTEGER := g_font;
        l_size  NUMBER := g_size;
        l_rgb   VARCHAR2(6) := g_text_rgb;
        l_full  VARCHAR2(4000) := SUBSTR(p_label, 1, 255);
        l_label VARCHAR2(4000);
        l_room  NUMBER := p_w - 2;                   -- 1 mm libre a cada lado
        l_cut   PLS_INTEGER;
    BEGIN
        IF p_w IS NULL OR p_h IS NULL OR p_w <= 0 OR p_h <= 0 THEN
            RETURN;
        END IF;
        line(p_x, p_y, p_x + p_w, p_y, 0.75, c_gray, 'dashed');
        line(p_x + p_w, p_y, p_x + p_w, p_y + p_h, 0.75, c_gray, 'dashed');
        line(p_x + p_w, p_y + p_h, p_x, p_y + p_h, 0.75, c_gray, 'dashed');
        line(p_x, p_y + p_h, p_x, p_y, 0.75, c_gray, 'dashed');
        IF l_full IS NULL OR l_room <= 2 OR p_h < 2 THEN
            RETURN;
        END IF;
        -- 7 pt, o menos (hasta 4 pt) si no cabe a lo ancho o a lo alto; si aún no cabe, se recorta con "...".
        g_font := c_regular;
        g_size := LEAST(7, FLOOR((p_h - 0.6) / 0.3528 * 2) / 2);
        g_text_rgb := '6B7076';
        l_label := l_full;
        WHILE g_size > 4 AND text_width_mm(l_label) > l_room LOOP
            g_size := g_size - 0.5;
        END LOOP;
        IF g_size >= 4 THEN
            l_cut := LENGTH(l_full);
            WHILE l_cut > 1 AND text_width_mm(l_label) > l_room LOOP
                l_cut := l_cut - 1;
                l_label := SUBSTR(l_full, 1, l_cut) || '...';
            END LOOP;
            text(p_x + 1, p_y + p_h / 2 + g_size * 0.3528 * 0.35, l_label, 'C', l_room);
        END IF;
        g_font := l_font;
        g_size := l_size;
        g_text_rgb := l_rgb;
    END missing_image;

    -- ------------------------ Compresión y ensamblaje del PDF ------------------------
    FUNCTION get_pdf RETURN BLOB IS
        TYPE t_offsets IS TABLE OF PLS_INTEGER INDEX BY PLS_INTEGER;
        l_pdf     BLOB;
        l_offsets t_offsets;
        l_images  PLS_INTEGER := g_images.COUNT;
        l_base    PLS_INTEGER := 6 + g_page_count * 2;     -- la imagen k es el objeto l_base + k
        l_objects PLS_INTEGER;
        TYPE t_mask_numbers IS TABLE OF PLS_INTEGER INDEX BY PLS_INTEGER;
        l_masks t_mask_numbers;
        l_mask_count PLS_INTEGER := 0;
        l_kids    VARCHAR2(32767);
        l_res     VARCHAR2(32767) := '/Font << /F1 3 0 R /F2 4 0 R /F3 5 0 R /F4 6 0 R >>';
        l_content BLOB;
        l_xref    PLS_INTEGER;
        l_len     PLS_INTEGER;
        l_zip     BLOB;
        l_try     BOOLEAN := g_compress;
        l_fonts   CONSTANT SYS.ODCIVARCHAR2LIST := SYS.ODCIVARCHAR2LIST(
            'Helvetica', 'Helvetica-Bold', 'Helvetica-Oblique', 'Helvetica-BoldOblique');

        PROCEDURE begin_object(p_number IN PLS_INTEGER) IS
        BEGIN
            l_offsets(p_number) := DBMS_LOB.GETLENGTH(l_pdf);
            append(l_pdf, p_number || ' 0 obj' || CHR(10));
        END begin_object;

        -- Contenido de una hoja, comprimido si se puede.
        PROCEDURE page_stream(p_page IN BLOB) IS
        BEGIN
            l_len := DBMS_LOB.GETLENGTH(p_page);
            l_zip := NULL;
            IF l_try AND l_len > 0 THEN
                -- Sin Java o con un error, esta hoja y las siguientes van sin comprimir: el PDF
                -- sigue siendo válido (cada stream declara su propio filtro).
                BEGIN
                    l_zip := zlib_deflate(p_page, c_deflate_level);
                EXCEPTION
                    WHEN OTHERS THEN
                        l_try := FALSE;
                        g_compress_err := SUBSTR(SQLERRM, 1, 4000);
                END;
            END IF;
            IF l_zip IS NOT NULL THEN
                append(l_pdf, '<< /Length ' || DBMS_LOB.GETLENGTH(l_zip) || ' /Filter /FlateDecode >>'
                    || CHR(10) || 'stream' || CHR(10));
                DBMS_LOB.APPEND(l_pdf, l_zip);
                DBMS_LOB.FREETEMPORARY(l_zip);
                l_zip := NULL;
            ELSE
                append(l_pdf, '<< /Length ' || l_len || ' >>' || CHR(10) || 'stream' || CHR(10));
                IF l_len > 0 THEN
                    DBMS_LOB.APPEND(l_pdf, p_page);
                END IF;
            END IF;
            append(l_pdf, CHR(10) || 'endstream' || CHR(10) || 'endobj' || CHR(10));
        END page_stream;

        PROCEDURE free_local(p_lob IN OUT NOCOPY BLOB) IS
        BEGIN
            IF p_lob IS NOT NULL AND DBMS_LOB.ISTEMPORARY(p_lob) = 1 THEN
                DBMS_LOB.FREETEMPORARY(p_lob);
            END IF;
        EXCEPTION
            WHEN OTHERS THEN NULL; -- no sustituye el error que originó la limpieza
        END free_local;
    BEGIN
        flush_buffer;                                       -- lo último dibujado aún está en el buffer
        g_compress_err := NULL;
        FOR k IN 1 .. l_images LOOP
            IF g_images(k).mask IS NOT NULL THEN
                l_mask_count := l_mask_count + 1;
                l_masks(k) := l_base + l_images + l_mask_count;
            END IF;
        END LOOP;
        l_objects := l_base + l_images + l_mask_count;
        DBMS_LOB.CREATETEMPORARY(l_pdf, TRUE);
        DBMS_LOB.WRITEAPPEND(l_pdf, 15, HEXTORAW('255044462D312E340A25E2E3CFD30A'));  -- %PDF-1.4 + binario

        begin_object(1);
        append(l_pdf, '<< /Type /Catalog /Pages 2 0 R >>' || CHR(10) || 'endobj' || CHR(10));

        FOR i IN 1 .. g_page_count LOOP
            l_kids := l_kids || (5 + i * 2) || ' 0 R ';
        END LOOP;
        begin_object(2);
        append(l_pdf, '<< /Type /Pages /Kids [' || l_kids || '] /Count ' || g_page_count
            || ' >>' || CHR(10) || 'endobj' || CHR(10));

        FOR i IN 1 .. 4 LOOP
            begin_object(2 + i);
            append(l_pdf, '<< /Type /Font /Subtype /Type1 /BaseFont /' || l_fonts(i)
                || ' /Encoding /WinAnsiEncoding >>' || CHR(10) || 'endobj' || CHR(10));
        END LOOP;

        -- Sin imágenes, los recursos son exactamente los de siempre (mismo PDF byte a byte).
        IF l_images > 0 THEN
            l_res := l_res || ' /XObject <<';
            FOR k IN 1 .. l_images LOOP
                l_res := l_res || ' /Im' || k || ' ' || (l_base + k) || ' 0 R';
            END LOOP;
            l_res := l_res || ' >> /ExtGState << /GSM << /Type /ExtGState /BM /Multiply >> >>';
        END IF;

        FOR i IN 1 .. g_page_count LOOP
            begin_object(5 + i * 2);
            append(l_pdf, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ' || num(g_width_pt) || ' '
                || num(g_height_pt) || '] /Resources << ' || l_res || ' >>'
                || ' /Contents ' || (6 + i * 2) || ' 0 R >>' || CHR(10) || 'endobj' || CHR(10));
            begin_object(6 + i * 2);
            IF g_under.EXISTS(i) THEN
                -- Capa de fondo primero: lo demás de la hoja se dibuja encima.
                DBMS_LOB.CREATETEMPORARY(l_content, TRUE);
                DBMS_LOB.APPEND(l_content, g_under(i));
                IF DBMS_LOB.GETLENGTH(g_pages(i)) > 0 THEN
                    DBMS_LOB.APPEND(l_content, g_pages(i));
                END IF;
                page_stream(l_content);
                DBMS_LOB.FREETEMPORARY(l_content);
                l_content := NULL;
            ELSE
                page_stream(g_pages(i));
            END IF;
        END LOOP;

        -- Imágenes: JPEG sin recodificar; PNG RGB y su canal alfa comprimidos con FlateDecode.
        FOR k IN 1 .. l_images LOOP
            begin_object(l_base + k);
            append(l_pdf, '<< /Type /XObject /Subtype /Image /Width ' || g_images(k).width
                || ' /Height ' || g_images(k).height || ' /ColorSpace /' || g_images(k).colors
                || ' /BitsPerComponent 8'
                || CASE WHEN g_images(k).invert THEN ' /Decode [1 0 1 0 1 0 1 0]' END
                || CASE WHEN l_masks.EXISTS(k) THEN ' /SMask ' || l_masks(k) || ' 0 R' END
                || ' /Filter /' || g_images(k).codec
                || ' /Length ' || DBMS_LOB.GETLENGTH(g_images(k).data) || ' >>'
                || CHR(10) || 'stream' || CHR(10));
            DBMS_LOB.APPEND(l_pdf, g_images(k).data);
            append(l_pdf, CHR(10) || 'endstream' || CHR(10) || 'endobj' || CHR(10));
        END LOOP;
        FOR k IN 1 .. l_images LOOP
            IF l_masks.EXISTS(k) THEN
                begin_object(l_masks(k));
                append(l_pdf, '<< /Type /XObject /Subtype /Image /Width ' || g_images(k).width
                    || ' /Height ' || g_images(k).height
                    || ' /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /FlateDecode'
                    || ' /Length ' || DBMS_LOB.GETLENGTH(g_images(k).mask) || ' >>'
                    || CHR(10) || 'stream' || CHR(10));
                DBMS_LOB.APPEND(l_pdf, g_images(k).mask);
                append(l_pdf, CHR(10) || 'endstream' || CHR(10) || 'endobj' || CHR(10));
            END IF;
        END LOOP;

        l_xref := DBMS_LOB.GETLENGTH(l_pdf);
        append(l_pdf, 'xref' || CHR(10) || '0 ' || (l_objects + 1) || CHR(10)
            || '0000000000 65535 f ' || CHR(10));
        FOR i IN 1 .. l_objects LOOP
            append(l_pdf, LPAD(l_offsets(i), 10, '0') || ' 00000 n ' || CHR(10));
        END LOOP;
        append(l_pdf, 'trailer' || CHR(10) || '<< /Size ' || (l_objects + 1) || ' /Root 1 0 R >>'
            || CHR(10) || 'startxref' || CHR(10) || l_xref || CHR(10) || '%%EOF' || CHR(10));
        -- El llamador recibe este LOB y asume su ciclo de vida. Las páginas e imágenes
        -- siguen en el package hasta NEW_DOCUMENT, para permitir otra salida del mismo diseño.
        RETURN l_pdf;
    EXCEPTION
        WHEN OTHERS THEN
            -- Estos LOB son locales a GET_PDF. Conservar el error de ensamblaje y dejar
            -- las páginas del documento disponibles para diagnóstico o reintento.
            free_local(l_zip);
            free_local(l_content);
            free_local(l_pdf);
            RAISE;
    END get_pdf;

    PROCEDURE set_compression(p_on IN BOOLEAN) IS
    BEGIN
        g_compress := NVL(p_on, TRUE);
    END set_compression;

    FUNCTION compression_error RETURN VARCHAR2 IS
    BEGIN
        RETURN g_compress_err;
    END compression_error;

END rpt_pdf;
/
