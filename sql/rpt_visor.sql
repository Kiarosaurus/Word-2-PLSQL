-- RPT_VISOR: muestra el PDF de un reporte en una pestaña del navegador, sin descargarlo.
-- Lo usan los reportes con "disposition": "viewer" en su .report.json.
--
-- El proceso APEX genera el PDF y lo guarda en RPT_VISOR_PDF con un código aleatorio. La pestaña
-- abre /ords/<alias>/rpt_visor/ver/<código>: una página con el PDF, servido desde una dirección
-- que termina en <archivo>.pdf, así el navegador propone ese nombre al guardarlo. Al salir de
-- la pestaña, pagehide intenta borrarlo mediante sendBeacon; el navegador puede no enviar ese
-- aviso. Pasados c_vida_minutos ya no se entrega y RPT_VISOR_PURGA lo borra cada 10 minutos.
-- Los servicios ORDS usan la posesión del token como control de acceso; la columna USUARIO
-- conserva el dato recibido, pero no interviene en la entrega.
--
-- Una sola vez por parsing schema, después de los paquetes RPT_PDF y RPT_LAYOUT.
-- Requiere ORDS habilitado en el esquema (ORDS.ENABLE_SCHEMA): las direcciones usan su alias.
-- SQLcl o SQL*Plus desde esta carpeta: @rpt_visor.sql. SQL Workshop > SQL Scripts: súbalo y
-- ejecútelo. Comprobación al final del archivo.

-- ------------------------ Almacenamiento temporal ------------------------
DECLARE
    l_n PLS_INTEGER;
BEGIN
    SELECT COUNT(*) INTO l_n FROM user_tables WHERE table_name = 'RPT_VISOR_PDF';
    IF l_n = 0 THEN
        EXECUTE IMMEDIATE q'[CREATE TABLE rpt_visor_pdf (
            token   VARCHAR2(64)  NOT NULL CONSTRAINT rpt_visor_pdf_pk PRIMARY KEY,
            archivo VARCHAR2(180) NOT NULL,
            usuario VARCHAR2(255),
            creado  TIMESTAMP DEFAULT SYSTIMESTAMP NOT NULL,
            pdf     BLOB
        )]';
    END IF;
END;
/

-- ------------------------ Contrato público del visor ------------------------
CREATE OR REPLACE PACKAGE rpt_visor AS
    -- Minutos que un PDF guardado se puede ver; después ya no se entrega y el job lo borra.
    c_vida_minutos CONSTANT PLS_INTEGER := 10;

    -- Guarda el PDF y devuelve la dirección de su visor, desde la raíz del servidor
    -- (/ords/<alias>/rpt_visor/ver/<código>). p_archivo: nombre sin extensión.
    FUNCTION guardar(p_pdf IN BLOB, p_archivo IN VARCHAR2, p_usuario IN VARCHAR2 DEFAULT NULL)
        RETURN VARCHAR2;

    -- Servicios ORDS del módulo rpt_visor (públicos: los protege el código aleatorio).
    PROCEDURE pagina(p_token IN VARCHAR2);       -- GET ver/:token
    PROCEDURE pdf(p_token IN VARCHAR2);          -- GET pdf/:token/:archivo
    PROCEDURE borrar(p_token IN VARCHAR2);       -- POST borrar/:token (intento al salir de la pestaña)

    -- Job RPT_VISOR_PURGA: borra los PDF vencidos.
    PROCEDURE purgar;
END rpt_visor;
/

CREATE OR REPLACE PACKAGE BODY rpt_visor AS

    -- ------------------------ Direcciones y vigencia ------------------------

    -- Dirección del módulo desde la raíz del servidor, por ejemplo '/ords/fondo/rpt_visor/'.
    -- NULL: se deduce de la petición (SCRIPT_NAME) y del alias ORDS del esquema (USER_ORDS_SCHEMAS).
    -- Fíjela si la dirección deducida no abre el visor.
    c_base CONSTANT VARCHAR2(400) := NULL;

    -- Hora de creación más antigua que todavía se entrega. Se usa con una variable local en las
    -- consultas: una función privada del body no se puede llamar desde SQL (PLS-00231).
    -- Hora del servidor sin zona, igual que la columna CREADO (DEFAULT SYSTIMESTAMP).
    FUNCTION vence RETURN TIMESTAMP IS
    BEGIN
        RETURN CAST(SYSTIMESTAMP AS TIMESTAMP) - NUMTODSINTERVAL(c_vida_minutos, 'MINUTE');
    END vence;

    -- 64 caracteres hexadecimales. DBMS_CRYPTO si el esquema tiene permiso; si no, un hash de
    -- valores difíciles de prever (suficiente para una vida de minutos).
    FUNCTION nuevo_token RETURN VARCHAR2 IS
        l_raw RAW(32);
    BEGIN
        BEGIN
            EXECUTE IMMEDIATE 'BEGIN :r := SYS.DBMS_CRYPTO.RANDOMBYTES(32); END;' USING OUT l_raw;
            RETURN RAWTOHEX(l_raw);
        EXCEPTION
            WHEN OTHERS THEN
                NULL;
        END;
        SELECT STANDARD_HASH(RAWTOHEX(SYS_GUID()) || DBMS_RANDOM.STRING('X', 64)
                             || TO_CHAR(SYSTIMESTAMP, 'YYYYMMDDHH24MISSFF9') || DBMS_RANDOM.VALUE, 'SHA256')
        INTO   l_raw
        FROM   dual;
        RETURN RAWTOHEX(l_raw);
    END nuevo_token;

    FUNCTION token_valido(p_token IN VARCHAR2) RETURN BOOLEAN IS
    BEGIN
        RETURN p_token IS NOT NULL AND REGEXP_LIKE(p_token, '^[0-9A-F]{64}$');
    END token_valido;

    FUNCTION base_url RETURN VARCHAR2 IS
        l_alias  VARCHAR2(200);
        l_script VARCHAR2(400);
    BEGIN
        IF c_base IS NOT NULL THEN
            RETURN RTRIM(c_base, '/') || '/';
        END IF;
        EXECUTE IMMEDIATE 'SELECT pattern FROM user_ords_schemas WHERE ROWNUM = 1' INTO l_alias;
        BEGIN
            l_script := OWA_UTIL.GET_CGI_ENV('SCRIPT_NAME');      -- /ords (o /ords/<pool>)
        EXCEPTION
            WHEN OTHERS THEN
                l_script := NULL;                               -- fuera de una petición web
        END;
        -- Con URL amigables de APEX puede venir /ords/r/<workspace>/<aplicación>: se quita esa cola.
        l_script := REGEXP_REPLACE(RTRIM(NVL(l_script, '/ords'), '/'), '/r/[^/]+/[^/]+$', '');
        RETURN l_script || '/' || l_alias || '/rpt_visor/';
    END base_url;

    -- ------------------------ Publicación y limpieza del visor ------------------------
    FUNCTION guardar(p_pdf IN BLOB, p_archivo IN VARCHAR2, p_usuario IN VARCHAR2 DEFAULT NULL)
        RETURN VARCHAR2
    IS
        -- Transacción autónoma: el PDF queda confirmado aunque el proceso APEX no confirme;
        -- ORDS lo lee en otra sesión apenas el navegador abre la pestaña.
        PRAGMA AUTONOMOUS_TRANSACTION;
        l_token   VARCHAR2(64) := nuevo_token;
        l_archivo VARCHAR2(180) := SUBSTR(NVL(REGEXP_REPLACE(p_archivo, '[^A-Za-z0-9_-]', '_'), 'reporte'), 1, 180);
        l_url     VARCHAR2(4000) := base_url;
        l_vence   TIMESTAMP := vence;
    BEGIN
        DELETE FROM rpt_visor_pdf WHERE creado <= l_vence;
        INSERT INTO rpt_visor_pdf (token, archivo, usuario, creado, pdf)
        VALUES (l_token, l_archivo, SUBSTR(p_usuario, 1, 255), CAST(SYSTIMESTAMP AS TIMESTAMP), p_pdf);
        COMMIT;
        RETURN l_url || 'ver/' || l_token;
    END guardar;

    PROCEDURE pagina(p_token IN VARCHAR2) IS
        l_archivo rpt_visor_pdf.archivo%TYPE;
        l_vence   TIMESTAMP := vence;
    BEGIN
        IF token_valido(p_token) THEN
            BEGIN
                SELECT archivo INTO l_archivo FROM rpt_visor_pdf WHERE token = p_token AND creado > l_vence;
            EXCEPTION
                WHEN NO_DATA_FOUND THEN
                    l_archivo := NULL;
            END;
        END IF;
        OWA_UTIL.MIME_HEADER('text/html', FALSE, 'UTF-8');
        HTP.P('Cache-Control: no-store');
        OWA_UTIL.HTTP_HEADER_CLOSE;
        HTP.P('<!DOCTYPE html><html lang="es"><head><meta charset="utf-8">');
        HTP.P('<title>' || HTF.ESCAPE_SC(NVL(l_archivo, 'Reporte')) || '</title>');
        HTP.P('<style>html,body{margin:0;height:100%;font-family:sans-serif}'
              || 'iframe{border:0;display:block;width:100%;height:100%}p{padding:2em}</style>');
        HTP.P('</head><body>');
        IF l_archivo IS NULL THEN
            HTP.P('<p>El reporte ya no está disponible: se borra al cerrar o recargar su pestaña, o a los '
                  || c_vida_minutos || ' minutos. Vuelva a generarlo desde la aplicación.</p>');
        ELSE
            -- Direcciones relativas a .../rpt_visor/ver/<código>.
            HTP.P('<iframe src="../pdf/' || p_token || '/' || l_archivo || '.pdf" title="'
                  || HTF.ESCAPE_SC(l_archivo) || '"></iframe>');
            HTP.P('<script>addEventListener("pagehide",function(){navigator.sendBeacon("../borrar/'
                  || p_token || '");});</script>');
        END IF;
        HTP.P('</body></html>');
    END pagina;

    PROCEDURE pdf(p_token IN VARCHAR2) IS
        l_pdf     BLOB;
        l_archivo rpt_visor_pdf.archivo%TYPE;
        l_vence   TIMESTAMP := vence;
    BEGIN
        IF token_valido(p_token) THEN
            BEGIN
                SELECT archivo, pdf INTO l_archivo, l_pdf
                FROM   rpt_visor_pdf
                WHERE  token = p_token AND creado > l_vence;
            EXCEPTION
                WHEN NO_DATA_FOUND THEN
                    l_archivo := NULL;
            END;
        END IF;
        IF l_archivo IS NULL OR l_pdf IS NULL THEN
            OWA_UTIL.STATUS_LINE(404, 'No disponible', FALSE);
            OWA_UTIL.MIME_HEADER('text/plain', FALSE, 'UTF-8');
            OWA_UTIL.HTTP_HEADER_CLOSE;
            HTP.P('El reporte ya no está disponible.');
            RETURN;
        END IF;
        OWA_UTIL.MIME_HEADER('application/pdf', FALSE);
        HTP.P('Content-Length: ' || DBMS_LOB.GETLENGTH(l_pdf));
        HTP.P('Content-Disposition: inline; filename="' || l_archivo || '.pdf"');
        HTP.P('Cache-Control: no-store');
        OWA_UTIL.HTTP_HEADER_CLOSE;
        WPG_DOCLOAD.DOWNLOAD_FILE(l_pdf);
    END pdf;

    PROCEDURE borrar(p_token IN VARCHAR2) IS
    BEGIN
        IF token_valido(p_token) THEN
            DELETE FROM rpt_visor_pdf WHERE token = p_token;
            COMMIT;
        END IF;
    END borrar;

    PROCEDURE purgar IS
        l_vence TIMESTAMP := vence;
    BEGIN
        DELETE FROM rpt_visor_pdf WHERE creado <= l_vence;
        COMMIT;
    END purgar;

END rpt_visor;
/

-- ------------------------ Servicios ORDS ------------------------
-- Módulo rpt_visor del alias ORDS del esquema. DEFINE_MODULE lo reemplaza si ya existe.
BEGIN
    ORDS.DEFINE_MODULE(
        p_module_name => 'rpt_visor',
        p_base_path   => '/rpt_visor/',
        p_status      => 'PUBLISHED',
        p_comments    => 'Visor de PDF de los reportes (RPT_VISOR).');
    ORDS.DEFINE_TEMPLATE(p_module_name => 'rpt_visor', p_pattern => 'ver/:token');
    ORDS.DEFINE_HANDLER(
        p_module_name => 'rpt_visor',
        p_pattern     => 'ver/:token',
        p_method      => 'GET',
        p_source_type => ORDS.source_type_plsql,
        p_source      => 'BEGIN rpt_visor.pagina(:token); END;');
    ORDS.DEFINE_TEMPLATE(p_module_name => 'rpt_visor', p_pattern => 'pdf/:token/:archivo');
    ORDS.DEFINE_HANDLER(
        p_module_name => 'rpt_visor',
        p_pattern     => 'pdf/:token/:archivo',
        p_method      => 'GET',
        p_source_type => ORDS.source_type_plsql,
        p_source      => 'BEGIN rpt_visor.pdf(:token); END;');
    ORDS.DEFINE_TEMPLATE(p_module_name => 'rpt_visor', p_pattern => 'borrar/:token');
    ORDS.DEFINE_HANDLER(
        p_module_name => 'rpt_visor',
        p_pattern     => 'borrar/:token',
        p_method      => 'POST',
        p_source_type => ORDS.source_type_plsql,
        p_source      => 'BEGIN rpt_visor.borrar(:token); END;');
    COMMIT;
END;
/

-- ------------------------ Job de purga ------------------------
BEGIN
    BEGIN
        DBMS_SCHEDULER.DROP_JOB('RPT_VISOR_PURGA', force => TRUE);
    EXCEPTION
        WHEN OTHERS THEN
            IF SQLCODE <> -27475 THEN                -- el job aún no existía
                RAISE;
            END IF;
    END;
    DBMS_SCHEDULER.CREATE_JOB(
        job_name        => 'RPT_VISOR_PURGA',
        job_type        => 'PLSQL_BLOCK',
        job_action      => 'BEGIN rpt_visor.purgar; END;',
        start_date      => SYSTIMESTAMP,
        repeat_interval => 'FREQ=MINUTELY;INTERVAL=10',
        enabled         => TRUE,
        comments        => 'Borra los PDF del visor (RPT_VISOR) vencidos.');
END;
/

-- Comprobación (SQL Commands):
--   SELECT object_name, object_type, status FROM user_objects
--   WHERE  object_name IN ('RPT_VISOR', 'RPT_VISOR_PDF') ORDER BY 1, 2;    (VALID)
--   SELECT job_name, enabled, repeat_interval FROM user_scheduler_jobs WHERE job_name = 'RPT_VISOR_PURGA';
--   SELECT name, uri_prefix FROM user_ords_modules WHERE name = 'rpt_visor';
-- Desinstalar:
--   BEGIN ORDS.DELETE_MODULE('rpt_visor'); COMMIT; END;
--   BEGIN DBMS_SCHEDULER.DROP_JOB('RPT_VISOR_PURGA'); END;
--   DROP PACKAGE rpt_visor;
--   DROP TABLE rpt_visor_pdf PURGE;
