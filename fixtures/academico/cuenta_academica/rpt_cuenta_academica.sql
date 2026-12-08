-- Generado por apex-word-report-compiler 1.0.0 desde cuenta_academica.docx.
-- No lo edite a mano: cambie la plantilla Word, las consultas o el proyecto y recompile.
-- Disposición COLUMNS/AFTER: instale sql/modo_layout/rpt_layout.pkb actualizado antes de ejecutar.
CREATE OR REPLACE PACKAGE rpt_cuenta_academica AUTHID CURRENT_USER AS
    FUNCTION build(
        p_cod_alumno IN VARCHAR2,
        p_con_mora IN VARCHAR2 DEFAULT 'S',
        p_app_user IN VARCHAR2 DEFAULT USER
    ) RETURN BLOB;
END rpt_cuenta_academica;
/

CREATE OR REPLACE PACKAGE BODY rpt_cuenta_academica AS

    -- Consulta ALUMNO (q_alumno.sql)
    FUNCTION q_alumno RETURN CLOB IS
    BEGIN
        RETURN to_clob(q'~-- Q_ALUMNO: grupo maestro (una fila). Las columnas de fórmula (importe neto,
-- cuota mensual, deuda total) van como expresiones del SELECT.
select a.cod_alumno,
       a.carrera,
       a.nombre,
       a.fec_matricula,
       a.modalidad,
       a.sede,
       a.costo_programa,
       a.saldo_anterior,
       a.seguro,
       a.beca,
       nvl(a.costo_programa, 0) + nvl(a.saldo_anterior, 0)
         + nvl(a.seguro, 0) - nvl(a.beca, 0)            as importe_neto,
       a.cuota_pension,
       a.cuota_servicios,
       a.cuota_pension + a.cuota_servicios              as cuota_mensual,
       a.nro_cuotas,
       a.servicios_total,
       a.costo_programa + a.servicios_total             as deuda_total,
       a.recargo_mensual,
       case when a.beca > 0
            then 'Beca parcial por rendimiento académico, aplicada a la pensión.'
       end                                              as observacion
  from pruebap_alumno a
 where a.cod_alumno = :P_COD_ALUMNO~');
    END q_alumno;

    -- Consulta ATRASOS (q_atrasos.sql)
    FUNCTION q_atrasos RETURN CLOB IS
    BEGIN
        RETURN to_clob(q'~-- Q_ATRASOS: meses con pago atrasado. Las transferencias regularizan los meses más
-- antiguos: esos quedan con pendiente 0 (la notificación no los imprime).
select a.anio,
       lpad(a.mes, 2, '0')  as mes,
       a.nro,
       a.importe,
       case when sum(a.importe) over (order by a.nro) <= t.abonado
            then 0 else a.importe
       end                  as pendiente
  from pruebap_alumno_atraso a
 cross join (select nvl(sum(x.pension + x.servicios + nvl(x.mora, 0)), 0) as abonado
               from pruebap_alumno_transferencia x
              where x.cod_alumno = :P_COD_ALUMNO) t
 where a.cod_alumno = :P_COD_ALUMNO
 order by a.anio, a.nro~');
    END q_atrasos;

    -- Consulta CAJA (q_caja.sql)
    FUNCTION q_caja RETURN CLOB IS
    BEGIN
        RETURN to_clob(q'~-- Q_CAJA: cuotas pagadas en caja.
select c.anio,
       lpad(c.mes, 2, '0')                        as mes,
       c.caja,
       c.nro_cuota,
       c.pension,
       c.servicios,
       c.descuento,
       c.mora,
       c.pension + c.servicios + nvl(c.mora, 0)   as total,
       c.boleta,
       c.pension + c.servicios                    as importe
  from pruebap_alumno_cuota c
 where c.cod_alumno = :P_COD_ALUMNO
   and c.estado = 'C'
 order by c.nro_cuota~');
    END q_caja;

    -- Consulta CUOTAS (q_cuotas.sql)
    FUNCTION q_cuotas RETURN CLOB IS
    BEGIN
        RETURN to_clob(q'~-- Q_CUOTAS: cuotas por pagar.
select c.anio,
       lpad(c.mes, 2, '0')        as mes,
       c.caja,
       c.nro_cuota,
       c.pension,
       c.servicios,
       c.pension + c.servicios    as total
  from pruebap_alumno_cuota c
 where c.cod_alumno = :P_COD_ALUMNO
   and c.estado = 'P'
 order by c.anio, c.nro_cuota~');
    END q_cuotas;

    -- Consulta RESUMEN (q_resumen.sql)
    FUNCTION q_resumen RETURN CLOB IS
    BEGIN
        RETURN to_clob(q'~-- Q_RESUMEN: columnas de resumen calculadas en SQL.
select r.*,
       r.costo_total - r.pagos_caja - r.becas
         - r.pagos_transferencia - nvl(r.otros_abonos, 0) + r.devoluciones   as saldo
  from (select a.costo_programa + a.servicios_total                    as costo_total,
               (select nvl(sum(c.pension + c.servicios), 0)
                  from pruebap_alumno_cuota c
                 where c.cod_alumno = a.cod_alumno
                   and c.estado = 'C')                                 as pagos_caja,
               nvl(a.beca, 0)                                          as becas,
               (select nvl(sum(t.pension + t.servicios + nvl(t.mora, 0)), 0)
                  from pruebap_alumno_transferencia t
                 where t.cod_alumno = a.cod_alumno)                    as pagos_transferencia,
               cast(null as number)                                    as otros_abonos,
               0                                                       as devoluciones,
               (select nvl(sum(x.importe), 0)
                  from pruebap_alumno_atraso x
                 where x.cod_alumno = a.cod_alumno) * a.recargo_mensual / 100  as mora_proyectada
          from pruebap_alumno a
         where a.cod_alumno = :P_COD_ALUMNO) r~');
    END q_resumen;

    -- Consulta TRANSFERENCIAS (q_transferencias.sql)
    FUNCTION q_transferencias RETURN CLOB IS
    BEGIN
        RETURN to_clob(q'~-- Q_TRANSFERENCIAS: pagos por transferencia bancaria.
select t.nro,
       t.fecha,
       t.nro_operacion,
       t.nro_cuota,
       t.pension,
       t.servicios,
       t.descuento,
       t.mora,
       t.pension + t.servicios + nvl(t.mora, 0)  as total
  from pruebap_alumno_transferencia t
 where t.cod_alumno = :P_COD_ALUMNO
 order by t.nro~');
    END q_transferencias;

    -- Layout compilado desde la plantilla Word.
    -- Estilo editable: cada borde usa [grosor_pt, color_RGB_hex, estilo_opcional].
    -- Sin estilo = single; dotted, dashed, dashSmallGap, dotDash, dotDotDash, double o triple.
    -- En body, busque la consulta (por ejemplo Q_8); bd.cs contiene la fila
    -- repetida y b.b es su borde inferior. D9D9D9 = gris claro.
    FUNCTION layout RETURN CLOB IS
    BEGIN
        RETURN to_clob(q'~{
 "page": {
  "w": 210.01,
  "h": 297.0,
  "mt": 26.0,
  "mb": 50.01,
  "ml": 14.99,
  "mr": 14.99,
  "hd": 6.0,
  "fd": 43.99
 },
 "header": [
  {
   "k": "G",
   "x": 0.0,
   "w": [
    59.99,
    59.99,
    59.99
   ],
   "pd": [
    0.0,
    0.0,
    0.0,
    0.0
   ],
   "rs": [
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:SISTEMA}}","f":1,"s":6.0,"c":"000000"}],[{"t":"{{FIELD:MODULO}}","f":1,"s":6.0,"c":"000000"}],[{"t":"{{FIELD:CODIGO}}","f":1,"s":6.0,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{GENERATED_AT|DD/MM/YYYY}}","f":1,"s":6.0,"c":"000000"}],[{"t":"{{GENERATED_AT|HH:MI:SS AM}}","f":1,"s":6.0,"c":"000000"}],[{"t":"{{APP_USER}}","f":1,"s":6.0,"c":"000000"}]]}]}]
    }
   ]
  },
  {
   "k": "P",
   "al": "C",
   "bf": 0.0,
   "af": 0.0,
   "es": 11.0,
   "ln": [
    [
     {"t":"{{REPORT_TITLE}}","f":1,"s":10.0,"c":"000000"}
    ]
   ]
  }
 ],
 "body": [
  {
   "k": "G",
   "x": 0.0,
   "w": [
    23.99,
    20.99,
    22.0,
    22.98,
    20.99,
    19.98,
    24.99,
    22.0
   ],
   "pd": [
    0.79,
    0.0,
    0.79,
    0.0
   ],
   "rs": [
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":8,"fl":"D9D9D9","va":"T","b":{"t":[0.75,"000000"],"b":[0.75,"000000"],"l":[0.75,"000000"],"r":[0.75,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Alumno   :  {{FIELD:ALUMNO.COD_ALUMNO}}          {{FIELD:ALUMNO.CARRERA}}          ","f":1,"s":8.5,"c":"000000"},{"t":"{{FIELD:ALUMNO.NOMBRE}}","f":3,"s":8.5,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"l":[0.75,"000000"],"r":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Código :","f":1,"s":7.5,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:ALUMNO.COD_ALUMNO}}","f":1,"s":7.5,"c":"000000"}]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"000000"],"r":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Costo Programa :","f":1,"s":7.5,"c":"000000"}]]}]},{"c":3,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:ALUMNO.COSTO_PROGRAMA|FM999G999G990D00}}","f":1,"s":7.5,"c":"000000"}]]}]},{"c":4,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"000000"],"r":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Cuota Pensión :","f":1,"s":7.5,"c":"000000"}]]}]},{"c":5,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:ALUMNO.CUOTA_PENSION|FM999G999G990D00}}","f":1,"s":7.5,"c":"000000"}]]}]},{"c":6,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"000000"],"r":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Programa : S/.","f":1,"s":7.5,"c":"000000"}]]}]},{"c":7,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"FFFFFF"],"r":[0.75,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:ALUMNO.COSTO_PROGRAMA|FM999G999G990D00}}","f":1,"s":7.5,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"l":[0.75,"000000"],"r":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Fecha Matrícula :","f":1,"s":7.5,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:ALUMNO.FEC_MATRICULA|DD/MM/YYYY}}","f":1,"s":7.5,"c":"000000"}]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"000000"],"r":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Saldo Anterior :","f":1,"s":7.5,"c":"000000"}]]}]},{"c":3,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:ALUMNO.SALDO_ANTERIOR|FM999G999G990D00}}","f":1,"s":7.5,"c":"000000"}]]}]},{"c":4,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"000000"],"r":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Cuota Servicios :","f":1,"s":7.5,"c":"000000"}]]}]},{"c":5,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:ALUMNO.CUOTA_SERVICIOS|FM999G999G990D00}}","f":1,"s":7.5,"c":"000000"}]]}]},{"c":6,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"000000"],"r":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Servicios : S/.","f":1,"s":7.5,"c":"000000"}]]}]},{"c":7,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"FFFFFF"],"r":[0.75,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:ALUMNO.SERVICIOS_TOTAL|FM999G999G990D00}}","f":1,"s":7.5,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"l":[0.75,"000000"],"r":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Modalidad :","f":1,"s":7.5,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:ALUMNO.MODALIDAD}}","f":1,"s":7.5,"c":"000000"}]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"000000"],"r":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Seguro :","f":1,"s":7.5,"c":"000000"}]]}]},{"c":3,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:ALUMNO.SEGURO|FM999G999G990D00}}","f":1,"s":7.5,"c":"000000"}]]}]},{"c":4,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"000000"],"r":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Cuota Mensual","f":1,"s":7.5,"c":"000000"}]]}]},{"c":5,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:ALUMNO.CUOTA_MENSUAL|FM999G999G990D00}}","f":1,"s":7.5,"c":"000000"}]]}]},{"c":6,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"000000"],"r":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Deuda Total : S/.","f":1,"s":7.5,"c":"000000"}]]}]},{"c":7,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.75,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:ALUMNO.DEUDA_TOTAL|FM999G999G990D00}}","f":1,"s":7.5,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
~') ||
        q'~     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"l":[0.75,"000000"],"r":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Sede :","f":1,"s":7.5,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:ALUMNO.SEDE}}","f":3,"s":7.5,"c":"000000"}]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"000000"],"r":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Beca :","f":1,"s":7.5,"c":"000000"}]]}]},{"c":3,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:ALUMNO.BECA|FM999G999G990D00}}","f":1,"s":7.5,"c":"000000"}]]}]},{"c":4,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"000000"],"r":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":5,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":6,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"000000"],"r":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":7,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"FFFFFF"],"r":[0.75,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"b":[0.75,"000000"],"l":[0.75,"000000"],"r":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{"b":[0.75,"000000"],"l":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"b":[0.75,"000000"],"l":[0.5,"000000"],"r":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Importe Neto :","f":1,"s":7.5,"c":"000000"}]]}]},{"c":3,"sp":1,"fl":null,"va":"T","b":{"b":[0.75,"000000"],"l":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:ALUMNO.IMPORTE_NETO|FM999G999G990D00}}","f":1,"s":7.5,"c":"000000"}]]}]},{"c":4,"sp":1,"fl":null,"va":"T","b":{"b":[0.75,"000000"],"l":[0.5,"000000"],"r":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Nro Cuotas :","f":1,"s":7.5,"c":"000000"}]]}]},{"c":5,"sp":1,"fl":null,"va":"T","b":{"b":[0.75,"000000"],"l":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:ALUMNO.NRO_CUOTAS}}","f":1,"s":7.5,"c":"000000"}]]}]},{"c":6,"sp":1,"fl":null,"va":"T","b":{"b":[0.75,"000000"],"l":[0.5,"000000"],"r":[0.5,"FFFFFF"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Recargo Mensual %:","f":1,"s":7.5,"c":"000000"}]]}]},{"c":7,"sp":1,"fl":null,"va":"T","b":{"b":[0.75,"000000"],"l":[0.5,"FFFFFF"],"r":[0.75,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:ALUMNO.RECARGO_MENSUAL|FM990D00}}","f":1,"s":7.5,"c":"000000"}]]}]}]
    }
   ]
  },
  {
   "k": "P",
   "al": "L",
   "bf": 0.0,
   "af": 0.0,
   "es": 6.0,
   "ln": [
    []
   ]
  },
  {
   "k": "P",
   "al": "L",
   "bf": 0.0,
   "af": 0.0,
   "es": 11.0,
   "ln": [
    [
     {"t":"{{LABEL_IF:ALUMNO.OBSERVACION|Observación:}} ","f":2,"s":7.5,"c":"000000"},
     {"t":"{{FIELD:ALUMNO.OBSERVACION}}","f":3,"s":7.5,"c":"000000"}
    ]
   ]
  },
  {
   "k": "P",
   "al": "L",
   "bf": 0.0,
   "af": 0.0,
   "es": 6.0,
   "ln": [
    []
   ]
  },
  {
   "k": "D",
   "q": "CAJA",
   "x": 0.0,
   "w": [
    6.98,
    11.39,
    13.99,
    13.9,
    17.99,
    16.0,
    16.0,
    13.99,
    19.98,
    23.99,
    19.98
   ],
   "pd": [
    0.79,
    0.0,
    0.79,
    0.0
   ],
   "hd": [
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":5,"fl":"BFBFBF","va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"PAGOS REGISTRADOS EN CAJA","f":3,"s":7.5,"c":"000000"}]]}]},{"c":5,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":6,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":7,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":8,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":9,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":10,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Año","f":3,"s":7.0,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Mes","f":3,"s":7.0,"c":"000000"}]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Caja","f":3,"s":7.0,"c":"000000"}]]}]},{"c":3,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"N° Cuota","f":3,"s":7.0,"c":"000000"}]]}]},{"c":4,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Pensión","f":3,"s":7.0,"c":"000000"}]]}]},{"c":5,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Servicios","f":3,"s":7.0,"c":"000000"}]]}]},{"c":6,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Descuento","f":3,"s":7.0,"c":"000000"}]]}]},{"c":7,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Mora","f":3,"s":7.0,"c":"000000"}]]}]},{"c":8,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"TOTAL","f":3,"s":7.0,"c":"000000"}]]}]},{"c":9,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Boleta","f":3,"s":7.0,"c":"000000"}]]}]},{"c":10,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Importe","f":3,"s":7.0,"c":"000000"}]]}]}],
     "ho": true
    }
   ],
   "bd": {
    "h": 0.0,
    "hr": "auto",
    "cs": [
     {"c":0,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:CAJA.ANIO}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":1,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:CAJA.MES}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":2,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:CAJA.CAJA}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":3,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:CAJA.NRO_CUOTA}}","f":1,"s":7.0,"c":"000000"}]]}]},
~' ||
        q'~     {"c":4,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:CAJA.PENSION|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":5,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:CAJA.SERVICIOS|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":6,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:CAJA.DESCUENTO|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":7,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:CAJA.MORA|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":8,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:CAJA.TOTAL|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":9,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:CAJA.BOLETA}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":10,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:CAJA.IMPORTE|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]}
    ]
   },
   "ft": [
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":4,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Cuotas pagadas: {{COUNT:CAJA.NRO_CUOTA}}","f":3,"s":7.0,"c":"000000"}]]}]},{"c":4,"sp":1,"fl":"D9D9D9","va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{SUM:CAJA.PENSION|FM999G999G990D00}}","f":2,"s":7.0,"c":"000000"}]]}]},{"c":5,"sp":1,"fl":"D9D9D9","va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{SUM:CAJA.SERVICIOS|FM999G999G990D00}}","f":2,"s":7.0,"c":"000000"}]]}]},{"c":6,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":7,"sp":1,"fl":"D9D9D9","va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{SUM:CAJA.MORA|FM999G999G990D00}}","f":2,"s":7.0,"c":"000000"}]]}]},{"c":8,"sp":1,"fl":"D9D9D9","va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{SUM:CAJA.TOTAL|FM999G999G990D00}}","f":2,"s":7.0,"c":"000000"}]]}]},{"c":9,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":10,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]}]
    }
   ],
   "sm": [
    "MORA",
    "NRO_CUOTA",
    "PENSION",
    "SERVICIOS",
    "TOTAL"
   ]
  },
  {
   "k": "P",
   "al": "L",
   "bf": 0.0,
   "af": 0.0,
   "es": 5.0,
   "ln": [
    []
   ]
  },
  {
   "k": "D",
   "q": "CUOTAS",
   "x": 0.0,
   "w": [
    6.98,
    11.39,
    13.99,
    13.9,
    17.99,
    16.0,
    29.99,
    19.98
   ],
   "pd": [
    0.79,
    0.0,
    0.79,
    0.0
   ],
   "hd": [
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":5,"fl":"BFBFBF","va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"CUOTAS POR PAGAR","f":3,"s":7.5,"c":"000000"}]]}]},{"c":5,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":6,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":7,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Mes","f":3,"s":7.0,"c":"000000"}]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Caja","f":3,"s":7.0,"c":"000000"}]]}]},{"c":3,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"N° Cuota","f":3,"s":7.0,"c":"000000"}]]}]},{"c":4,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Pensión","f":3,"s":7.0,"c":"000000"}]]}]},{"c":5,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Servicios","f":3,"s":7.0,"c":"000000"}]]}]},{"c":6,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":7,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"TOTAL","f":3,"s":7.0,"c":"000000"}]]}]}],
     "hrep": true
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":8,"fl":null,"va":"T","b":{"b":[0.5,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Año {{COLUMN:CUOTAS.ANIO}}","f":2,"s":7.5,"c":"000000"}]]}]}],
     "g": ["ANIO"],
     "gh": true,
     "gr": true
    }
   ],
   "bd": {
    "h": 0.0,
    "hr": "auto",
    "cs": [
     {"c":0,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},
     {"c":1,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:CUOTAS.MES}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":2,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:CUOTAS.CAJA}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":3,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:CUOTAS.NRO_CUOTA}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":4,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:CUOTAS.PENSION|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":5,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:CUOTAS.SERVICIOS|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":6,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},
     {"c":7,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:CUOTAS.TOTAL|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]}
    ]
   },
   "ft": [],
   "sm": [
    "NRO_CUOTA",
    "PENSION",
    "SERVICIOS",
    "TOTAL"
   ],
   "gf": {
    "g": [
     "ANIO"
    ],
    "rs": [
~' ||
        q'~     {"h":0.0,"hr":"auto","cs":[{"c":0,"sp":4,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Subtotal {{FIELD:CUOTAS.ANIO}}: {{COUNT:CUOTAS.NRO_CUOTA}} cuotas","f":3,"s":7.0,"c":"000000"}]]}]},{"c":4,"sp":1,"fl":"D9D9D9","va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{SUM:CUOTAS.PENSION|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]},{"c":5,"sp":1,"fl":"D9D9D9","va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{SUM:CUOTAS.SERVICIOS|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]},{"c":6,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Promedio {{AVG:CUOTAS.TOTAL|FM999G999G990D00}}","f":3,"s":7.0,"c":"000000"}]]}]},{"c":7,"sp":1,"fl":"D9D9D9","va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{SUM:CUOTAS.TOTAL|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]}]}
    ],
    "nb": true
   }
  },
  {
   "k": "P",
   "al": "L",
   "bf": 0.0,
   "af": 0.0,
   "es": 5.0,
   "ln": [
    []
   ]
  },
  {
   "k": "D",
   "q": "TRANSFERENCIAS",
   "x": 0.0,
   "w": [
    6.98,
    18.4,
    20.99,
    13.9,
    17.99,
    16.0,
    16.0,
    13.99,
    19.98
   ],
   "pd": [
    0.79,
    0.0,
    0.79,
    0.0
   ],
   "hd": [
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":5,"fl":"BFBFBF","va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"PAGOS POR TRANSFERENCIA BANCARIA","f":3,"s":7.5,"c":"000000"}]]}]},{"c":5,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":6,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":7,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":8,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"N°","f":3,"s":7.0,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Fecha","f":3,"s":7.0,"c":"000000"}]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"N° Operación","f":3,"s":7.0,"c":"000000"}]]}]},{"c":3,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"N° Cuota","f":3,"s":7.0,"c":"000000"}]]}]},{"c":4,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Pensión","f":3,"s":7.0,"c":"000000"}]]}]},{"c":5,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Servicios","f":3,"s":7.0,"c":"000000"}]]}]},{"c":6,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Descuento","f":3,"s":7.0,"c":"000000"}]]}]},{"c":7,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Mora","f":3,"s":7.0,"c":"000000"}]]}]},{"c":8,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"TOTAL","f":3,"s":7.0,"c":"000000"}]]}]}],
     "ho": true
    }
   ],
   "bd": {
    "h": 0.0,
    "hr": "auto",
    "cs": [
     {"c":0,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:TRANSFERENCIAS.NRO}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":1,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:TRANSFERENCIAS.FECHA|DD/MM/YYYY}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":2,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:TRANSFERENCIAS.NRO_OPERACION}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":3,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:TRANSFERENCIAS.NRO_CUOTA}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":4,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:TRANSFERENCIAS.PENSION|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":5,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:TRANSFERENCIAS.SERVICIOS|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":6,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:TRANSFERENCIAS.DESCUENTO|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":7,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:TRANSFERENCIAS.MORA|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":8,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:TRANSFERENCIAS.TOTAL|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]}
    ]
   },
   "ft": [
    {
     "h": 0.0,
     "hr": "auto",
~' ||
        q'~     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":3,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":4,"sp":1,"fl":"D9D9D9","va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{SUM:TRANSFERENCIAS.PENSION|FM999G999G990D00}}","f":2,"s":7.0,"c":"000000"}]]}]},{"c":5,"sp":1,"fl":"D9D9D9","va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{SUM:TRANSFERENCIAS.SERVICIOS|FM999G999G990D00}}","f":2,"s":7.0,"c":"000000"}]]}]},{"c":6,"sp":1,"fl":"D9D9D9","va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{SUM:TRANSFERENCIAS.DESCUENTO|FM999G999G990D00}}","f":2,"s":7.0,"c":"000000"}]]}]},{"c":7,"sp":1,"fl":"D9D9D9","va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{SUM:TRANSFERENCIAS.MORA|FM999G999G990D00}}","f":2,"s":7.0,"c":"000000"}]]}]},{"c":8,"sp":1,"fl":"D9D9D9","va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{SUM:TRANSFERENCIAS.TOTAL|FM999G999G990D00}}","f":2,"s":7.0,"c":"000000"}]]}]}]
    }
   ],
   "sm": [
    "DESCUENTO",
    "MORA",
    "PENSION",
    "SERVICIOS",
    "TOTAL"
   ]
  },
  {
   "k": "P",
   "al": "L",
   "bf": 0.0,
   "af": 0.0,
   "es": 5.0,
   "ln": [
    []
   ]
  },
  {
   "k": "D",
   "q": "ATRASOS",
   "x": 0.0,
   "w": [
    6.98,
    17.99,
    17.99,
    46.99,
    19.98,
    19.98
   ],
   "pd": [
    0.79,
    0.0,
    0.79,
    0.0
   ],
   "hd": [
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":4,"fl":"BFBFBF","va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"NOTIFICACIÓN DE MESES CON PAGO ATRASADO","f":3,"s":7.5,"c":"000000"}]]}]},{"c":4,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":5,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Mes","f":3,"s":7.0,"c":"000000"}]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"N° Atraso","f":3,"s":7.0,"c":"000000"}]]}]},{"c":3,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Concepto","f":3,"s":7.0,"c":"000000"}]]}]},{"c":4,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Importe","f":3,"s":7.0,"c":"000000"}]]}]},{"c":5,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Pendiente","f":3,"s":7.0,"c":"000000"}]]}]}],
     "hrep": true
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":6,"fl":null,"va":"T","b":{"b":[0.5,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Año {{COLUMN:ATRASOS.ANIO}}","f":2,"s":7.5,"c":"000000"}]]}]}],
     "g": ["ANIO"],
     "hx": true
    }
   ],
   "bd": {
    "h": 0.0,
    "hr": "auto",
    "cs": [
     {"c":0,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},
     {"c":1,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:ATRASOS.MES}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":2,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:ATRASOS.NRO}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":3,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Pensión y servicios del mes","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":4,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:ATRASOS.IMPORTE|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]},
     {"c":5,"sp":1,"fl":null,"va":"T","b":{"b":[0.25,"D9D9D9"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{COLUMN:ATRASOS.PENDIENTE|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]}
    ]
   },
   "ft": [],
   "sm": [
    "IMPORTE",
    "PENDIENTE"
   ],
   "gf": {
    "g": [
     "ANIO"
    ],
    "rs": [
     {"h":0.0,"hr":"auto","cs":[{"c":0,"sp":4,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Pendiente del año {{FIELD:ATRASOS.ANIO}}","f":3,"s":7.0,"c":"000000"}]]}]},{"c":4,"sp":1,"fl":"D9D9D9","va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{SUM:ATRASOS.IMPORTE|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]},{"c":5,"sp":1,"fl":"D9D9D9","va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{SUM:ATRASOS.PENDIENTE|FM999G999G990D00}}","f":1,"s":7.0,"c":"000000"}]]}]}]}
    ],
    "hx": true,
    "tb": {
     "x": 10.03,
     "w": [69.99,19.98,69.99],
     "pd": [0.79,0.0,0.79,0.0],
     "rs": [{"h":0.0,"hr":"auto","cs":[{"c":0,"sp":1,"fl":null,"va":"T","b":{"b":[0.75,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":" ","f":1,"s":14.0,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"b":[0.75,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":" ","f":1,"s":14.0,"c":"000000"}]]}]}]},{"h":0.0,"hr":"auto","cs":[{"c":0,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Recibí la notificación","f":1,"s":7.0,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Tesorería","f":1,"s":7.0,"c":"000000"}]]}]}]}]
    },
    "bottom": true
   },
   "vis": [
    [
     "PENDIENTE"
    ]
   ],
   "vh": true
  },
  {
   "k": "P",
   "al": "L",
   "bf": 0.0,
   "af": 0.0,
   "es": 5.0,
   "ln": [
    []
   ],
   "group_only": true
  },
  {
   "k": "G",
   "x": 10.03,
   "w": [
    69.99,
    19.98,
    69.99
   ],
   "pd": [
    0.79,
    0.0,
    0.79,
    0.0
   ],
   "rs": [
    {
     "h": 0.0,
     "hr": "auto",
~' ||
        q'~     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"b":[0.75,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":" ","f":1,"s":14.0,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"b":[0.75,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":" ","f":1,"s":14.0,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Recibí la notificación","f":1,"s":7.0,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Tesorería","f":1,"s":7.0,"c":"000000"}]]}]}]
    }
   ],
   "group_only": true
  },
  {
   "k": "G",
   "x": 27.53,
   "w": [
    84.98,
    11.99,
    27.99
   ],
   "pd": [
    1.5,
    0.0,
    1.5,
    0.0
   ],
   "rs": [
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":3,"fl":null,"va":"T","b":{"t":[0.75,"000000"],"l":[0.75,"000000"],"r":[0.75,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"RESUMEN DE LA CUENTA DEL ALUMNO","f":2,"s":8.0,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"l":[0.75,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Costo total del programa","f":1,"s":7.5,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"+","f":1,"s":7.5,"c":"000000"}]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"r":[0.75,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:RESUMEN.COSTO_TOTAL|FM999G999G990D00}}","f":1,"s":7.5,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"l":[0.75,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Pagos registrados en caja","f":1,"s":7.5,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"-","f":1,"s":7.5,"c":"000000"}]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"r":[0.75,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:RESUMEN.PAGOS_CAJA|FM999G999G990D00}}","f":1,"s":7.5,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"l":[0.75,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Becas y descuentos","f":1,"s":7.5,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"-","f":1,"s":7.5,"c":"000000"}]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"r":[0.75,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:RESUMEN.BECAS|FM999G999G990D00}}","f":1,"s":7.5,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"l":[0.75,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Pagos por transferencia bancaria","f":1,"s":7.5,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"-","f":1,"s":7.5,"c":"000000"}]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"r":[0.75,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:RESUMEN.PAGOS_TRANSFERENCIA|FM999G999G990D00}}","f":1,"s":7.5,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"l":[0.75,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Otros abonos","f":1,"s":7.5,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"-","f":1,"s":7.5,"c":"000000"}]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"r":[0.75,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:RESUMEN.OTROS_ABONOS|FM999G999G990D00}}","f":1,"s":7.5,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"l":[0.75,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Devoluciones","f":1,"s":7.5,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"+","f":1,"s":7.5,"c":"000000"}]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"b":[0.75,"000000"],"r":[0.75,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:RESUMEN.DEVOLUCIONES|FM999G999G990D00}}","f":1,"s":7.5,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"l":[0.75,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Saldo Pendiente","f":3,"s":8.0,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"S/","f":3,"s":8.0,"c":"000000"}]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"r":[0.75,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:RESUMEN.SALDO|FM999G999G990D00}}","f":2,"s":8.0,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"b":[0.75,"000000"],"l":[0.75,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Recargo por mora proyectado (no incluido en el saldo)","f":3,"s":7.0,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{"b":[0.75,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"b":[0.75,"000000"],"r":[0.75,"000000"]},"ps":[{"k":"P","al":"R","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{FIELD:RESUMEN.MORA_PROYECTADA|FM999G999G990D00}}","f":3,"s":7.0,"c":"000000"}]]}]}],
     "row_if": ["P_CON_MORA","S"]
    }
   ],
   "kg": 1
  },
  {
   "k": "P",
   "al": "L",
   "bf": 0.0,
   "af": 0.0,
   "es": 6.0,
   "ln": [
    []
   ]
  },
  {
   "k": "G",
   "x": 0.0,
   "w": [
    87.98
   ],
   "pd": [
    1.5,
    0.0,
    1.5,
    0.0
   ],
   "rs": [
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":"D9D9D9","va":"T","b":{"t":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"DÓNDE PAGAR","f":2,"s":7.5,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Caja de la sede: lunes a viernes, de 8:00 a 18:00.","f":1,"s":7.0,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Transferencia a la cuenta recaudadora 000-1234567-0-89.","f":1,"s":7.0,"c":"000000"}]]}]}]
    }
   ],
   "side": {
    "id": "A",
    "lane": 1,
    "width": 88.0,
    "x": 0.0,
    "start": true
   }
  },
  {
   "k": "G",
   "x": 0.0,
   "w": [
    87.98
   ],
   "pd": [
    1.5,
    0.0,
    1.5,
    0.0
   ],
   "rs": [
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":"D9D9D9","va":"T","b":{"t":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"ANTES DE PAGAR","f":2,"s":7.5,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
~' ||
        q'~     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Indique su código de alumno como referencia.","f":1,"s":7.0,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Las cuotas vencen el día 15 de cada mes.","f":1,"s":7.0,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Desde el día 16 se aplica el recargo mensual por mora.","f":1,"s":7.0,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Los pagos por transferencia se registran en 48 horas.","f":1,"s":7.0,"c":"000000"}]]}]}]
    }
   ],
   "side": {
    "id": "B",
    "lane": 2,
    "width": 88.0,
    "x": 92.0
   }
  },
  {
   "k": "G",
   "x": 0.0,
   "w": [
    87.98
   ],
   "pd": [
    1.5,
    0.0,
    1.5,
    0.0
   ],
   "rs": [
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Conserve sus comprobantes hasta el final del programa.","f":1,"s":7.0,"c":"000000"}]]}]}]
    }
   ],
   "side": {
    "id": "C",
    "lane": 1,
    "width": 88.0,
    "x": 0.0,
    "after": "B",
    "end": true
   }
  },
  {
   "k": "P",
   "al": "L",
   "bf": 0.0,
   "af": 0.0,
   "es": 11.0,
   "ln": [
    [
     {"t":"Declaro haber recibido este estado de cuenta y estar conforme con los importes.","f":1,"s":7.5,"c":"000000"}
    ]
   ],
   "rb": true,
   "bottom_only": true
  },
  {
   "k": "P",
   "al": "L",
   "bf": 0.0,
   "af": 0.0,
   "es": 10.0,
   "ln": [
    []
   ],
   "bottom_only": true
  },
  {
   "k": "G",
   "x": 10.03,
   "w": [
    69.99,
    19.98,
    69.99
   ],
   "pd": [
    0.79,
    0.0,
    0.79,
    0.0
   ],
   "rs": [
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"b":[0.75,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":" ","f":1,"s":14.0,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"b":[0.75,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":" ","f":1,"s":14.0,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Firma del alumno","f":1,"s":7.0,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Tesorería","f":1,"s":7.0,"c":"000000"}]]}]}]
    }
   ],
   "bottom_only": true
  }
 ],
 "footer": [
  {
   "k": "G",
   "x": 0.0,
   "w": [
    78.0,
    4.99,
    6.98,
    4.99,
    65.99
   ],
   "pd": [
    0.49,
    0.0,
    0.49,
    0.0
   ],
   "rs": [
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"t":[1.5,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Generado por {{APP_USER}}","f":1,"s":7.0,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{PAGE}}","f":1,"s":7.0,"c":"000000"}]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"t":[1.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"DE","f":1,"s":7.0,"c":"000000"}]]}]},{"c":3,"sp":1,"fl":null,"va":"T","b":{"t":[0.5,"000000"],"b":[0.5,"000000"],"l":[0.5,"000000"],"r":[0.5,"000000"]},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"{{PAGES}}","f":1,"s":7.0,"c":"000000"}]]}]},{"c":4,"sp":1,"fl":null,"va":"T","b":{"t":[1.5,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]}]
    }
   ]
  }
 ],
 "bottom": [
  {
   "k": "P",
   "al": "L",
   "bf": 0.0,
   "af": 0.0,
   "es": 11.0,
   "ln": [
    [
     {"t":"Declaro haber recibido este estado de cuenta y estar conforme con los importes.","f":1,"s":7.5,"c":"000000"}
    ]
   ],
   "rb": true
  },
  {
   "k": "P",
   "al": "L",
   "bf": 0.0,
   "af": 0.0,
   "es": 10.0,
   "ln": [
    []
   ]
  },
  {
   "k": "G",
   "x": 10.03,
   "w": [
    69.99,
    19.98,
    69.99
   ],
   "pd": [
    0.79,
    0.0,
    0.79,
    0.0
   ],
   "rs": [
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{"b":[0.75,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":" ","f":1,"s":14.0,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{"b":[0.75,"000000"]},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":" ","f":1,"s":14.0,"c":"000000"}]]}]}]
    },
    {
     "h": 0.0,
     "hr": "auto",
     "cs": [{"c":0,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Firma del alumno","f":1,"s":7.0,"c":"000000"}]]}]},{"c":1,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"L","bf":0.0,"af":0.0,"es":6.0,"ln":[[]]}]},{"c":2,"sp":1,"fl":null,"va":"T","b":{},"ps":[{"k":"P","al":"C","bf":0.0,"af":0.0,"es":6.0,"ln":[[{"t":"Tesorería","f":1,"s":7.0,"c":"000000"}]]}]}]
    }
   ]
  }
 ]
}~';
    END layout;

    FUNCTION build(
        p_cod_alumno IN VARCHAR2,
        p_con_mora IN VARCHAR2 DEFAULT 'S',
        p_app_user IN VARCHAR2 DEFAULT USER
    ) RETURN BLOB IS
        l_queries JSON_OBJECT_T := JSON_OBJECT_T();
        l_values  JSON_OBJECT_T := JSON_OBJECT_T();
        l_query   JSON_OBJECT_T;
        l_binds   JSON_ARRAY_T;
        l_layout  JSON_OBJECT_T;
        l_blocks  JSON_ARRAY_T;
        l_table   JSON_OBJECT_T;
        l_rows    JSON_ARRAY_T;
    BEGIN
        IF p_cod_alumno IS NULL THEN
            RAISE_APPLICATION_ERROR(-20740, 'Falta el parámetro obligatorio P_COD_ALUMNO.');
        END IF;
        l_query := JSON_OBJECT_T();
        l_query.put('sql', q_alumno);
        l_binds := JSON_ARRAY_T();
        l_binds.append('P_COD_ALUMNO');
        l_query.put('binds', l_binds);
        l_queries.put('ALUMNO', l_query);
        l_query := JSON_OBJECT_T();
        l_query.put('sql', q_atrasos);
        l_binds := JSON_ARRAY_T();
        l_binds.append('P_COD_ALUMNO');
        l_query.put('binds', l_binds);
        l_queries.put('ATRASOS', l_query);
        l_query := JSON_OBJECT_T();
        l_query.put('sql', q_caja);
        l_binds := JSON_ARRAY_T();
        l_binds.append('P_COD_ALUMNO');
        l_query.put('binds', l_binds);
        l_queries.put('CAJA', l_query);
        l_query := JSON_OBJECT_T();
        l_query.put('sql', q_cuotas);
        l_binds := JSON_ARRAY_T();
        l_binds.append('P_COD_ALUMNO');
        l_query.put('binds', l_binds);
        l_queries.put('CUOTAS', l_query);
        l_query := JSON_OBJECT_T();
        l_query.put('sql', q_resumen);
        l_binds := JSON_ARRAY_T();
        l_binds.append('P_COD_ALUMNO');
        l_query.put('binds', l_binds);
        l_queries.put('RESUMEN', l_query);
        l_query := JSON_OBJECT_T();
        l_query.put('sql', q_transferencias);
        l_binds := JSON_ARRAY_T();
        l_binds.append('P_COD_ALUMNO');
        l_query.put('binds', l_binds);
        l_queries.put('TRANSFERENCIAS', l_query);
        l_values.put('REPORT_TITLE', q'~ESTADO DE CUENTA DEL ALUMNO~');
        l_values.put('APP_USER', p_app_user);
        l_values.put('CODIGO', q'~EDU-CTA-01~');
        l_values.put('MODULO', q'~Tesorería~');
        l_values.put('SISTEMA', q'~ACADEMIA DEMO~');
        -- SHOW_IF_PARAM: se retira la fila completa cuando su condición no se cumple.
        l_layout := JSON_OBJECT_T.parse(layout);
        l_blocks := l_layout.get_array('body');
        l_table := TREAT(l_blocks.get(13) AS JSON_OBJECT_T);
        l_rows := l_table.get_array('rs');
        IF NVL(p_con_mora, 'S') IS NULL OR NVL(p_con_mora, 'S') <> 'S' THEN
            l_rows.remove(8);
        END IF;
        l_table.put('rs', l_rows);
        l_blocks.put(13, l_table, TRUE);
        l_layout.put('body', l_blocks);
        RETURN rpt_layout.render(
            p_layout  => l_layout.to_clob,
            p_queries => l_queries.to_clob,
            p_values  => l_values.to_clob,
            p_binds   => rpt_layout.t_binds(
                rpt_layout.bind_text('P_COD_ALUMNO', p_cod_alumno),
                rpt_layout.bind_text('P_CON_MORA', NVL(p_con_mora, 'S'))
            )
        );
    END build;

END rpt_cuenta_academica;
/
