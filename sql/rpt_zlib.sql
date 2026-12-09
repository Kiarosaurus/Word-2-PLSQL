-- RptZlib: comprime las páginas del PDF en formato zlib (/FlateDecode) con java.util.zip de la
-- base. RPT_PDF la usa si existe; sin ella los PDF salen igual, pero sin comprimir (mucho más
-- grandes). Requiere Java en la base (Oracle JVM) y ningún permiso especial.
-- SQLcl o SQL*Plus desde esta carpeta: @rpt_zlib.sql (install.sql ya lo incluye).
-- SQL Workshop > SQL Scripts: súbalo y ejecútelo como los paquetes, antes de rpt_pdf.pkb.
-- Comprobación: SELECT object_name, object_type, status FROM user_objects
--               WHERE object_name LIKE 'RptZlib%';   (JAVA SOURCE y JAVA CLASS, VALID)
BEGIN
    EXECUTE IMMEDIATE q'~CREATE OR REPLACE AND COMPILE JAVA SOURCE NAMED "RptZlib" AS
import java.io.BufferedInputStream;
import java.io.BufferedOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.sql.Connection;
import java.sql.DriverManager;
import java.util.zip.Deflater;
import java.util.zip.DeflaterOutputStream;
import java.util.zip.InflaterInputStream;
import oracle.sql.BLOB;

public class RptZlib {
    private static final int BUFFER = 65536;

    /* Comprime src en formato zlib (encabezado, deflate y Adler-32), el de /FlateDecode. */
    public static BLOB deflate(BLOB src, int level) throws Exception {
        BLOB dst = newBlob();
        try {
            Deflater deflater = new Deflater(level);
            try {
                InputStream in = new BufferedInputStream(src.getBinaryStream(), BUFFER);
                try {
                    OutputStream out = new DeflaterOutputStream(
                        new BufferedOutputStream(dst.setBinaryStream(1L), BUFFER), deflater, BUFFER);
                    try {
                        copy(in, out);
                    } finally {
                        out.close();
                    }
                } finally {
                    in.close();
                }
            } finally {
                deflater.end();
            }
            return dst;
        } catch (Exception error) {
            /* El destino es de sesión: si falla la copia, Java debe liberarlo. */
            try { dst.freeTemporary(); } catch (Exception ignored) { }
            throw error;
        }
    }

    /* Descomprime un stream zlib: solo para verificar los PDF. */
    public static BLOB inflate(BLOB src) throws Exception {
        BLOB dst = newBlob();
        try {
            InputStream in = new InflaterInputStream(new BufferedInputStream(src.getBinaryStream(), BUFFER));
            try {
                OutputStream out = new BufferedOutputStream(dst.setBinaryStream(1L), BUFFER);
                try {
                    copy(in, out);
                } finally {
                    out.close();
                }
            } finally {
                in.close();
            }
            return dst;
        } catch (Exception error) {
            try { dst.freeTemporary(); } catch (Exception ignored) { }
            throw error;
        }
    }

    private static BLOB newBlob() throws Exception {
        Connection conn = DriverManager.getConnection("jdbc:default:connection:");
        return BLOB.createTemporary(conn, true, BLOB.DURATION_SESSION);
    }

    private static void copy(InputStream in, OutputStream out) throws IOException {
        byte[] buf = new byte[BUFFER];
        int n = in.read(buf);
        while (n >= 0) {
            out.write(buf, 0, n);
            n = in.read(buf);
        }
    }
}
~';
END;
/
