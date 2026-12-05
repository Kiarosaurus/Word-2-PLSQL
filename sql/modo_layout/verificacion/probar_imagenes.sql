-- Verificación de la etapa 2 de imágenes: RPT_PDF dibuja JPEG (normal, Multiplicar y capa de fondo).
--
-- Se ejecuta en el esquema de los reportes (APEX > SQL Workshop > SQL Commands), una sentencia o
-- bloque a la vez: SQL Commands ejecuta todo el cuadro como una sola sentencia, así que pegue (o
-- seleccione antes de Run) solo un BEGIN ... END; o un SELECT. Si el cuadro tiene dos, Oracle
-- responde PLS-00103 «Encountered the symbol "SELECT"» y no ejecuta nada.
-- Usa rpt_ref y rpt_ref_run de comparar_pdf.sql (secciones 1 a 3): si ya no existen, créelos
-- primero desde ese archivo.
--
-- Orden:
--   1. Con el RPT_PDF actual instalado: sección 1 (PDF "img_antes").
--   2. Instalar rpt_pdf.pks y rpt_pdf.pkb (sección 2).
--   3. Sección 3 (PDF "img_despues") y sección 4: los reportes deben salir IDENTICOS, porque sin
--      imágenes RPT_PDF escribe exactamente el mismo PDF.
--   4. Secciones 5 a 7: lectura de JPEG, archivos reales de Static Application Files y un PDF de
--      prueba que se abre en el navegador con RPT_VISOR.

-- ---------------------------------------------------------------- 1. PDF "img_antes"
-- Mismos reportes y parámetros que comparar_pdf.sql. Corre en segundo plano (FCR208_ANUAL tarda
-- unos 4 minutos).
BEGIN
    DBMS_SCHEDULER.CREATE_JOB(
        job_name   => 'RPT_IMG_ANTES',
        job_type   => 'PLSQL_BLOCK',
        job_action => q'[BEGIN
            rpt_ref_run('FCR200_A', 'img_antes', 'rpt_fcr200_a.build');
            rpt_ref_run('FCR106',   'img_antes', 'rpt_fcr106.build');
            rpt_ref_run('FCR108_B', 'img_antes',
                        q'~rpt_fcr108_b.build(p_ano => '2025', p_compro1 => '25558089', p_compro2 => '25570156', p_fondo => '5', p_mes => '05', p_tip_comp1 => 'B')~');
            rpt_ref_run('FCR119_A', 'img_antes', 'rpt_fcr119_a.build');
            rpt_ref_run('FCR107_A', 'img_antes', 'rpt_fcr107_a.build(p_numero1 => 1, p_numero2 => 2, p_numero3 => 3)');
            rpt_ref_run('FCR207_A_ANUAL', 'img_antes',
                        q'~rpt_fcr207_a_anual.build(p_ano => '2024', p_tipo1 => 3, p_tipo2 => 7, p_tipo3 => 1)~');
            rpt_ref_run('FCR208_ANUAL', 'img_antes', q'~rpt_fcr208_anual.build(p_ano => '2024')~');
        END;]',
        enabled    => TRUE);
END;

-- Avance (repetir hasta que las 7 filas tengan "segundos" o "error"):
SELECT id, reporte, etiqueta, segundos, bytes, error FROM rpt_ref WHERE etiqueta LIKE 'img%' ORDER BY id;

-- ---------------------------------------------------------------- 2. instalar RPT_PDF
-- Solo cuando la sección 1 terminó. En SQL Scripts: ejecutar rpt_pdf.pks y luego rpt_pdf.pkb.
-- Después, recompilar RPT_LAYOUT (usa RPT_PDF) y comprobar que todo quedó válido:
ALTER PACKAGE rpt_layout COMPILE;

SELECT name, type, line, position, text FROM user_errors WHERE name IN ('RPT_PDF', 'RPT_LAYOUT') ORDER BY name, type, sequence;

SELECT object_name, object_type, status FROM user_objects WHERE status <> 'VALID' ORDER BY object_name;

-- ---------------------------------------------------------------- 3. PDF "img_despues"
BEGIN
    DBMS_SCHEDULER.CREATE_JOB(
        job_name   => 'RPT_IMG_DESPUES',
        job_type   => 'PLSQL_BLOCK',
        job_action => q'[BEGIN
            rpt_ref_run('FCR200_A', 'img_despues', 'rpt_fcr200_a.build');
            rpt_ref_run('FCR106',   'img_despues', 'rpt_fcr106.build');
            rpt_ref_run('FCR108_B', 'img_despues',
                        q'~rpt_fcr108_b.build(p_ano => '2025', p_compro1 => '25558089', p_compro2 => '25570156', p_fondo => '5', p_mes => '05', p_tip_comp1 => 'B')~');
            rpt_ref_run('FCR119_A', 'img_despues', 'rpt_fcr119_a.build');
            rpt_ref_run('FCR107_A', 'img_despues', 'rpt_fcr107_a.build(p_numero1 => 1, p_numero2 => 2, p_numero3 => 3)');
            rpt_ref_run('FCR207_A_ANUAL', 'img_despues',
                        q'~rpt_fcr207_a_anual.build(p_ano => '2024', p_tipo1 => 3, p_tipo2 => 7, p_tipo3 => 1)~');
            rpt_ref_run('FCR208_ANUAL', 'img_despues', q'~rpt_fcr208_anual.build(p_ano => '2024')~');
        END;]',
        enabled    => TRUE);
END;

-- ---------------------------------------------------------------- 4. comparación
-- Esperado: IDENTICO en los 7. Los que imprimen la fecha y hora de generación ({{GENERATED_AT}})
-- pueden salir DISTINTO solo por eso: rpt_pdf_diff_resto (comparar_pdf.sql, sección 7) debe
-- informar 0 diferencias que no son fecha u hora.
WITH e AS (SELECT 'img_antes' AS a, 'img_despues' AS d FROM dual)
SELECT a.reporte,
       a.segundos AS seg_antes,
       d.segundos AS seg_despues,
       a.bytes    AS bytes_antes,
       d.bytes    AS bytes_despues,
       CASE WHEN a.pdf IS NULL OR d.pdf IS NULL THEN 'SIN PDF'
            WHEN DBMS_LOB.COMPARE(a.pdf, d.pdf) = 0 THEN 'IDENTICO'
            ELSE 'DISTINTO' END AS resultado,
       a.error AS error_antes,
       d.error AS error_despues
FROM   e, rpt_ref a, rpt_ref d
WHERE  d.reporte = a.reporte
AND    a.id = (SELECT MAX(x.id) FROM rpt_ref x WHERE x.reporte = a.reporte AND x.etiqueta = e.a)
AND    d.id = (SELECT MAX(x.id) FROM rpt_ref x WHERE x.reporte = d.reporte AND x.etiqueta = e.d)
ORDER  BY a.reporte;

-- ---------------------------------------------------------------- 5. lectura de JPEG
-- Archivos pequeños de prueba. Cada línea debe empezar con OK (en SQL Commands, la salida de
-- DBMS_OUTPUT aparece debajo del resultado).
DECLARE
    PROCEDURE probar(p_caso IN VARCHAR2, p_espera IN VARCHAR2, p_hex IN VARCHAR2) IS
        l_blob BLOB;
        l_id   PLS_INTEGER;
        l_res  VARCHAR2(4000);
    BEGIN
        DBMS_LOB.CREATETEMPORARY(l_blob, TRUE);
        DBMS_LOB.WRITEAPPEND(l_blob, LENGTH(p_hex) / 2, HEXTORAW(p_hex));
        BEGIN
            l_id := rpt_pdf.add_image(l_blob);
            l_res := rpt_pdf.image_width_px(l_id) || 'x' || rpt_pdf.image_height_px(l_id);
        EXCEPTION
            WHEN OTHERS THEN
                l_res := SQLERRM;
        END;
        DBMS_LOB.FREETEMPORARY(l_blob);
        DBMS_OUTPUT.PUT_LINE(CASE WHEN l_res LIKE p_espera THEN 'OK    ' ELSE 'FALLA ' END
                             || p_caso || ': ' || l_res);
    END probar;
BEGIN
    rpt_pdf.new_document;
    probar('JPEG RGB 16x8', '16x8',
           'FFD8FFE000104A46494600010100000100010000FFDB004300100B0C0E0C0A100E0D0E1211101318281A181616183123251D283A333D3C3933383740'
            || '485C4E404457453738506D51575F626768673E4D71797064785C656763FFDB0043011112121815182F1A1A2F63423842636363636363636363636363'
            || '6363636363636363636363636363636363636363636363636363636363636363636363636363FFC00011080008001003012200021101031101FFC400'
            || '1F0000010501010101010100000000000000000102030405060708090A0BFFC400B5100002010303020403050504040000017D010203000411051221'
            || '31410613516107227114328191A1082342B1C11552D1F02433627282090A161718191A25262728292A3435363738393A434445464748494A53545556'
            || '5758595A636465666768696A737475767778797A838485868788898A92939495969798999AA2A3A4A5A6A7A8A9AAB2B3B4B5B6B7B8B9BAC2C3C4C5C6'
            || 'C7C8C9CAD2D3D4D5D6D7D8D9DAE1E2E3E4E5E6E7E8E9EAF1F2F3F4F5F6F7F8F9FAFFC4001F0100030101010101010101010000000000000102030405'
            || '060708090A0BFFC400B51100020102040403040705040400010277000102031104052131061241510761711322328108144291A1B1C109233352F015'
            || '6272D10A162434E125F11718191A262728292A35363738393A434445464748494A535455565758595A636465666768696A737475767778797A828384'
            || '85868788898A92939495969798999AA2A3A4A5A6A7A8A9AAB2B3B4B5B6B7B8B9BAC2C3C4C5C6C7C8C9CAD2D3D4D5D6D7D8D9DAE2E3E4E5E6E7E8E9EA'
            || 'F2F3F4F5F6F7F8F9FAFFDA000C03010002110311003F00C7A28A2B84FA83FFD9');
    probar('JPEG progresivo 8x16', '8x16',
           'FFD8FFE000104A46494600010100000100010000FFDB004300100B0C0E0C0A100E0D0E1211101318281A181616183123251D283A333D3C3933383740'
            || '485C4E404457453738506D51575F626768673E4D71797064785C656763FFDB0043011112121815182F1A1A2F63423842636363636363636363636363'
            || '6363636363636363636363636363636363636363636363636363636363636363636363636363FFC20011080010000803012200021101031101FFC400'
            || '1500010100000000000000000000000000000004FFC4001501010100000000000000000000000000000305FFDA000C030100021003100000018C054F'
            || 'FFC40014100100000000000000000000000000000010FFDA00080101000105023FFFC40014110100000000000000000000000000000000FFDA000801'
            || '0301013F017FFFC40014110100000000000000000000000000000000FFDA0008010201013F017FFFC400141001000000000000000000000000000000'
            || '10FFDA0008010100063F023FFFC40014100100000000000000000000000000000010FFDA0008010100013F213FFFDA000C0301000200030000001003'
            || 'FFC40014110100000000000000000000000000000000FFDA0008010301013F107FFFC40014110100000000000000000000000000000000FFDA000801'
            || '0201013F107FFFC40014100100000000000000000000000000000010FFDA0008010100013F103FFFD9');
    probar('JPEG en grises 12x12', '12x12',
           'FFD8FFE000104A46494600010100000100010000FFDB004300100B0C0E0C0A100E0D0E1211101318281A181616183123251D283A333D3C3933383740'
            || '485C4E404457453738506D51575F626768673E4D71797064785C656763FFC0000B08000C000C01011100FFC4001F0000010501010101010100000000'
            || '000000000102030405060708090A0BFFC400B5100002010303020403050504040000017D01020300041105122131410613516107227114328191A108'
            || '2342B1C11552D1F02433627282090A161718191A25262728292A3435363738393A434445464748494A535455565758595A636465666768696A737475'
            || '767778797A838485868788898A92939495969798999AA2A3A4A5A6A7A8A9AAB2B3B4B5B6B7B8B9BAC2C3C4C5C6C7C8C9CAD2D3D4D5D6D7D8D9DAE1E2'
            || 'E3E4E5E6E7E8E9EAF1F2F3F4F5F6F7F8F9FAFFDA0008010100003F0028A28AFFD9');
    probar('JPEG CMYK 10x6', '10x6',
           'FFD8FFEE000E41646F626500640000000000FFDB004300100B0C0E0C0A100E0D0E1211101318281A181616183123251D283A333D3C3933383740485C'
            || '4E404457453738506D51575F626768673E4D71797064785C656763FFC00014080006000A044311004D11005911004B1100FFC4001F00000105010101'
            || '01010100000000000000000102030405060708090A0BFFC400B5100002010303020403050504040000017D0102030004110512213141061351610722'
            || '7114328191A1082342B1C11552D1F02433627282090A161718191A25262728292A3435363738393A434445464748494A535455565758595A63646566'
            || '6768696A737475767778797A838485868788898A92939495969798999AA2A3A4A5A6A7A8A9AAB2B3B4B5B6B7B8B9BAC2C3C4C5C6C7C8C9CAD2D3D4D5'
            || 'D6D7D8D9DAE1E2E3E4E5E6E7E8E9EAF1F2F3F4F5F6F7F8F9FAFFDA000E0443004D0059004B00003F00F40AF3FAF40AF40A28A28AFFD9');
    probar('EXIF orientación 1 (Intel)', '16x8',
           'FFD8FFE1002245786966000049492A0008000000010012010300010000000100000000000000FFE000104A46494600010100000100010000FFDB0043'
            || '00100B0C0E0C0A100E0D0E1211101318281A181616183123251D283A333D3C3933383740485C4E404457453738506D51575F626768673E4D71797064'
            || '785C656763FFDB0043011112121815182F1A1A2F63423842636363636363636363636363636363636363636363636363636363636363636363636363'
            || '6363636363636363636363636363FFC00011080008001003012200021101031101FFC4001F0000010501010101010100000000000000000102030405'
            || '060708090A0BFFC400B5100002010303020403050504040000017D01020300041105122131410613516107227114328191A1082342B1C11552D1F024'
            || '33627282090A161718191A25262728292A3435363738393A434445464748494A535455565758595A636465666768696A737475767778797A83848586'
            || '8788898A92939495969798999AA2A3A4A5A6A7A8A9AAB2B3B4B5B6B7B8B9BAC2C3C4C5C6C7C8C9CAD2D3D4D5D6D7D8D9DAE1E2E3E4E5E6E7E8E9EAF1'
            || 'F2F3F4F5F6F7F8F9FAFFC4001F0100030101010101010101010000000000000102030405060708090A0BFFC400B51100020102040403040705040400'
            || '010277000102031104052131061241510761711322328108144291A1B1C109233352F0156272D10A162434E125F11718191A262728292A3536373839'
            || '3A434445464748494A535455565758595A636465666768696A737475767778797A82838485868788898A92939495969798999AA2A3A4A5A6A7A8A9AA'
            || 'B2B3B4B5B6B7B8B9BAC2C3C4C5C6C7C8C9CAD2D3D4D5D6D7D8D9DAE2E3E4E5E6E7E8E9EAF2F3F4F5F6F7F8F9FAFFDA000C03010002110311003F00C7'
            || 'A28A2B84FA83FFD9');
    probar('EXIF orientación 6 (Motorola)', '%rotación EXIF%',
           'FFD8FFE100224578696600004D4D002A00000008000101120003000000010006000000000000FFE000104A46494600010100000100010000FFDB0043'
            || '00100B0C0E0C0A100E0D0E1211101318281A181616183123251D283A333D3C3933383740485C4E404457453738506D51575F626768673E4D71797064'
            || '785C656763FFDB0043011112121815182F1A1A2F63423842636363636363636363636363636363636363636363636363636363636363636363636363'
            || '6363636363636363636363636363FFC00011080008001003012200021101031101FFC4001F0000010501010101010100000000000000000102030405'
            || '060708090A0BFFC400B5100002010303020403050504040000017D01020300041105122131410613516107227114328191A1082342B1C11552D1F024'
            || '33627282090A161718191A25262728292A3435363738393A434445464748494A535455565758595A636465666768696A737475767778797A83848586'
            || '8788898A92939495969798999AA2A3A4A5A6A7A8A9AAB2B3B4B5B6B7B8B9BAC2C3C4C5C6C7C8C9CAD2D3D4D5D6D7D8D9DAE1E2E3E4E5E6E7E8E9EAF1'
            || 'F2F3F4F5F6F7F8F9FAFFC4001F0100030101010101010101010000000000000102030405060708090A0BFFC400B51100020102040403040705040400'
            || '010277000102031104052131061241510761711322328108144291A1B1C109233352F0156272D10A162434E125F11718191A262728292A3536373839'
            || '3A434445464748494A535455565758595A636465666768696A737475767778797A82838485868788898A92939495969798999AA2A3A4A5A6A7A8A9AA'
            || 'B2B3B4B5B6B7B8B9BAC2C3C4C5C6C7C8C9CAD2D3D4D5D6D7D8D9DAE2E3E4E5E6E7E8E9EAF2F3F4F5F6F7F8F9FAFFDA000C03010002110311003F00C7'
            || 'A28A2B84FA83FFD9');
    probar('EXIF orientación 8 (Intel)', '%rotación EXIF%',
           'FFD8FFE1002245786966000049492A0008000000010012010300010000000800000000000000FFE000104A46494600010100000100010000FFDB0043'
            || '00100B0C0E0C0A100E0D0E1211101318281A181616183123251D283A333D3C3933383740485C4E404457453738506D51575F626768673E4D71797064'
            || '785C656763FFDB0043011112121815182F1A1A2F63423842636363636363636363636363636363636363636363636363636363636363636363636363'
            || '6363636363636363636363636363FFC00011080008001003012200021101031101FFC4001F0000010501010101010100000000000000000102030405'
            || '060708090A0BFFC400B5100002010303020403050504040000017D01020300041105122131410613516107227114328191A1082342B1C11552D1F024'
            || '33627282090A161718191A25262728292A3435363738393A434445464748494A535455565758595A636465666768696A737475767778797A83848586'
            || '8788898A92939495969798999AA2A3A4A5A6A7A8A9AAB2B3B4B5B6B7B8B9BAC2C3C4C5C6C7C8C9CAD2D3D4D5D6D7D8D9DAE1E2E3E4E5E6E7E8E9EAF1'
            || 'F2F3F4F5F6F7F8F9FAFFC4001F0100030101010101010101010000000000000102030405060708090A0BFFC400B51100020102040403040705040400'
            || '010277000102031104052131061241510761711322328108144291A1B1C109233352F0156272D10A162434E125F11718191A262728292A3536373839'
            || '3A434445464748494A535455565758595A636465666768696A737475767778797A82838485868788898A92939495969798999AA2A3A4A5A6A7A8A9AA'
            || 'B2B3B4B5B6B7B8B9BAC2C3C4C5C6C7C8C9CAD2D3D4D5D6D7D8D9DAE2E3E4E5E6E7E8E9EAF2F3F4F5F6F7F8F9FAFFDA000C03010002110311003F00C7'
            || 'A28A2B84FA83FFD9');
    probar('PNG', '%no es un JPEG%',
           '89504E470D0A1A0A0000000D4948445200000004000000040802000000269309290000000C49444154789C6360201D000000340001765EAEC3000000'
            || '0049454E44AE426082');
    probar('JPEG cortado antes del tamaño', '%JPEG%dañado%',
           'FFD8FFE000104A46494600010100000100010000');
END;

-- ---------------------------------------------------------------- 6. archivos reales
-- Cambie 100 por el número de la aplicación. Cada JPEG de Static Application Files debe mostrar
-- su tamaño en píxeles; un error indica que ese archivo no se podrá usar en un reporte.
DECLARE
    l_app NUMBER := 100;
    l_id  PLS_INTEGER;
BEGIN
    rpt_pdf.new_document;
    FOR f IN (SELECT file_name, file_content, DBMS_LOB.GETLENGTH(file_content) AS bytes
              FROM   apex_application_static_files
              WHERE  application_id = l_app
              AND    LOWER(file_name) LIKE '%.jp%g'
              ORDER  BY file_name) LOOP
        BEGIN
            l_id := rpt_pdf.add_image(f.file_content);
            DBMS_OUTPUT.PUT_LINE('OK    ' || f.file_name || ': ' || rpt_pdf.image_width_px(l_id) || 'x'
                                 || rpt_pdf.image_height_px(l_id) || ' px, ' || f.bytes || ' bytes');
        EXCEPTION
            WHEN OTHERS THEN
                DBMS_OUTPUT.PUT_LINE('FALLA ' || f.file_name || ': ' || SQLERRM);
        END;
    END LOOP;
END;

-- ---------------------------------------------------------------- 7. PDF de prueba
-- Cambie 100 por el número de la aplicación. Muestra la URL del PDF: ábrala en el navegador
-- (como en la prueba de RPT_VISOR). Debe verse:
--   hoja 1: el logo arriba; dos firmas con el sello encima: en la izquierda (Multiplicar) se lee la
--           línea y el texto debajo del sello; en la derecha (normal) el blanco del sello los tapa;
--           abajo, Fondo3.jpg estirado a un recuadro, DETRÁS del texto aunque se dibujó al final;
--   hoja 2: el mismo logo (el PDF lo guarda una sola vez) y ENCABEZADO CARTA26.jpg.
DECLARE
    l_app   NUMBER := 100;
    l_logo  PLS_INTEGER;
    l_sello PLS_INTEGER;
    l_fondo PLS_INTEGER;
    l_carta PLS_INTEGER;
    l_url   VARCHAR2(4000);

    FUNCTION archivo(p_nombre IN VARCHAR2) RETURN PLS_INTEGER IS
        l_blob BLOB;
    BEGIN
        SELECT file_content INTO l_blob
        FROM   apex_application_static_files
        WHERE  application_id = l_app
        AND    file_name = p_nombre;
        RETURN rpt_pdf.add_image(l_blob);
    EXCEPTION
        WHEN NO_DATA_FOUND THEN
            RAISE_APPLICATION_ERROR(-20000, 'Falta ' || p_nombre || ' en la aplicación ' || l_app || '.');
    END archivo;

    -- Alto en mm para un ancho dado, con las proporciones del archivo.
    FUNCTION alto(p_image IN PLS_INTEGER, p_ancho IN NUMBER) RETURN NUMBER IS
    BEGIN
        RETURN p_ancho * rpt_pdf.image_height_px(p_image) / rpt_pdf.image_width_px(p_image);
    END alto;

    PROCEDURE firma(p_x IN NUMBER, p_modo IN VARCHAR2) IS
    BEGIN
        rpt_pdf.line(p_x, 130, p_x + 70, 130);
        rpt_pdf.set_font(rpt_pdf.c_bold, 9);
        rpt_pdf.text(p_x, 135, 'Jefe de Tesorería', 'C', 70);
        rpt_pdf.set_font(rpt_pdf.c_regular, 8);
        rpt_pdf.text(p_x, 140, CASE p_modo WHEN 'M' THEN 'Sello en modo Multiplicar (M)'
                                           ELSE 'Sello normal (N)' END, 'C', 70);
        rpt_pdf.image(l_sello, p_x + 20, 105, 35, alto(l_sello, 35), p_modo);
    END firma;
BEGIN
    rpt_pdf.new_document;
    l_logo  := archivo('logo_oee.jpg');
    l_sello := archivo('SELLO CARTA.jpg');
    l_fondo := archivo('Fondo3.jpg');
    l_carta := archivo('ENCABEZADO CARTA26.jpg');

    rpt_pdf.image(l_logo, 20, 15, 30, alto(l_logo, 30));
    rpt_pdf.set_font(rpt_pdf.c_bold, 14);
    rpt_pdf.text(60, 30, 'Prueba de imágenes de Static Application Files');
    firma(20, 'M');
    firma(115, 'N');
    rpt_pdf.set_font(rpt_pdf.c_regular, 11);
    rpt_pdf.text(25, 200, 'Este texto se escribió ANTES que la imagen de fondo,');
    rpt_pdf.text(25, 207, 'pero la imagen (capa B) queda detrás de él.');
    rpt_pdf.image(l_fondo, 20, 185, 170, 40, 'B');

    rpt_pdf.new_page;
    rpt_pdf.image(l_logo, 20, 15, 30, alto(l_logo, 30));
    rpt_pdf.image(l_carta, 20, 60, 170, alto(l_carta, 170));

    l_url := rpt_visor.guardar(rpt_pdf.get_pdf, 'prueba_imagenes', 'PRUEBA');
    DBMS_OUTPUT.PUT_LINE(l_url);
END;

-- Al terminar:
--   DELETE FROM rpt_ref WHERE etiqueta IN ('img_antes', 'img_despues'); COMMIT;
