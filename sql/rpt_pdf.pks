-- RPT_PDF: primitivas de dibujo de PDF en PL/SQL puro (las usa RPT_LAYOUT).
-- No usa librerías externas ni servidores de impresión: escribe el PDF byte a byte con las
-- fuentes estándar (Helvetica) que todo lector trae. Las páginas se comprimen con la clase
-- Java RptZlib (rpt_zlib.sql) si está instalada; si no, salen sin comprimir. Los JPEG se
-- copian sin recomprimir; los PNG, incluso con transparencia, requieren RptZlib.
-- Coordenadas en milímetros desde la esquina superior izquierda de la página.
CREATE OR REPLACE PACKAGE rpt_pdf AUTHID CURRENT_USER AS

    -- Estilos de fuente (Helvetica estándar, sin incrustar)
    c_regular     CONSTANT PLS_INTEGER := 1;
    c_bold        CONSTANT PLS_INTEGER := 2;
    c_italic      CONSTANT PLS_INTEGER := 3;
    c_bold_italic CONSTANT PLS_INTEGER := 4;

    -- ------------------------ Documento y páginas ------------------------
    PROCEDURE new_document(
        p_landscape IN BOOLEAN DEFAULT FALSE,
        p_width_mm  IN NUMBER DEFAULT NULL,
        p_height_mm IN NUMBER DEFAULT NULL
    );
    PROCEDURE new_page;
    FUNCTION  page_count   RETURN PLS_INTEGER;
    FUNCTION  current_page RETURN PLS_INTEGER;
    PROCEDURE set_page(p_page IN PLS_INTEGER);    -- para dibujar encabezados/pies al final
    FUNCTION  page_width_mm  RETURN NUMBER;
    FUNCTION  page_height_mm RETURN NUMBER;
    FUNCTION  get_pdf RETURN BLOB;

    -- ------------------------ Dibujo y medidas ------------------------
    PROCEDURE set_font(p_style IN PLS_INTEGER, p_size_pt IN NUMBER);
    PROCEDURE set_text_color(p_rgb IN VARCHAR2);  -- 'RRGGBB'
    FUNCTION  text_width_mm(p_text IN VARCHAR2) RETURN NUMBER;
    -- p_y es la línea base del texto. p_align: L, R o C dentro de [p_x, p_x + p_width].
    PROCEDURE text(
        p_x     IN NUMBER,
        p_y     IN NUMBER,
        p_text  IN VARCHAR2,
        p_align IN VARCHAR2 DEFAULT 'L',
        p_width IN NUMBER   DEFAULT 0
    );
    PROCEDURE line(
        p_x1 IN NUMBER, p_y1 IN NUMBER, p_x2 IN NUMBER, p_y2 IN NUMBER,
        p_width_pt IN NUMBER DEFAULT 0.5, p_rgb IN VARCHAR2 DEFAULT '000000',
        p_style IN VARCHAR2 DEFAULT 'single'  -- dotted, dashed, dashSmallGap, dotDash, dotDotDash, double, triple
    );
    PROCEDURE rect(
        p_x IN NUMBER, p_y IN NUMBER, p_w IN NUMBER, p_h IN NUMBER,
        p_fill     IN VARCHAR2 DEFAULT NULL,       -- NULL = sin relleno
        p_stroke   IN VARCHAR2 DEFAULT '000000',   -- NULL = sin borde
        p_width_pt IN NUMBER   DEFAULT 0.5
    );

    -- ------------------------ Imágenes y capas ------------------------
    -- JPEG (DCTDecode) o PNG (FlateDecode con SMask si tiene transparencia). Una sola copia
    -- por documento. Se registran después de NEW_DOCUMENT; devuelve el número de imagen.
    FUNCTION  add_image(p_data IN BLOB) RETURN PLS_INTEGER;
    FUNCTION  image_width_px(p_image IN PLS_INTEGER)  RETURN PLS_INTEGER;
    FUNCTION  image_height_px(p_image IN PLS_INTEGER) RETURN PLS_INTEGER;
    -- Dibuja la imagen en el rectángulo indicado (mm; p_x, p_y es la esquina superior izquierda).
    -- p_mode:
    --   N  normal, en el orden de dibujo (logos, firmas en línea con el texto);
    --   M  encima, en modo Multiplicar: el blanco del archivo no tapa lo de abajo (sellos y firmas
    --      escaneadas sobre fondo blanco, "Delante del texto");
    --   B  debajo de todo lo de la hoja aunque se dibuje al final, como el encabezado (fondos y
    --      membretes, "Detrás del texto").
    PROCEDURE image(
        p_image IN PLS_INTEGER,
        p_x     IN NUMBER,
        p_y     IN NUMBER,
        p_w     IN NUMBER,
        p_h     IN NUMBER,
        p_mode  IN VARCHAR2 DEFAULT 'N'
    );
    -- Lugar de una imagen que no está en Static Application Files: recuadro gris punteado con
    -- p_label centrado (achicado o recortado para caber). No cambia la fuente ni el color en uso.
    PROCEDURE missing_image(
        p_x     IN NUMBER,
        p_y     IN NUMBER,
        p_w     IN NUMBER,
        p_h     IN NUMBER,
        p_label IN VARCHAR2
    );

    -- ------------------------ Compresión ------------------------
    -- Activa por omisión. Se puede apagar para comparar el contenido de las páginas.
    PROCEDURE set_compression(p_on IN BOOLEAN);
    -- Motivo por el que el último get_pdf dejó páginas sin comprimir (NULL si no hubo).
    FUNCTION  compression_error RETURN VARCHAR2;
END rpt_pdf;
/
