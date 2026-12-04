-- Motor PDF del modo layout: se instala una sola vez por parsing schema.
-- SQLcl o SQL*Plus desde esta carpeta: @install.sql
-- SQL Workshop > SQL Scripts: ejecute los cinco archivos en este orden.
-- rpt_zlib.sql (Java) comprime las páginas; sin Java falla solo ese paso y los PDF salen sin
-- comprimir: en ese caso quite la línea WHENEVER o ejecute los demás archivos por separado.
WHENEVER SQLERROR EXIT FAILURE
PROMPT RptZlib (compresión de las páginas, Java)...
@@rpt_zlib.sql
PROMPT RPT_PDF (dibujo de PDF en PL/SQL)...
@@rpt_pdf.pks
@@rpt_pdf.pkb
PROMPT RPT_LAYOUT (intérprete del layout compilado desde Word)...
@@rpt_layout.pks
@@rpt_layout.pkb
SHOW ERRORS
SELECT object_name, object_type, status
  FROM user_objects
 WHERE object_name IN ('RPT_PDF', 'RPT_LAYOUT', 'RptZlib')
 ORDER BY object_name, object_type;
