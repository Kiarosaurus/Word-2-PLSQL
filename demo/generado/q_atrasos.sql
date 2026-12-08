-- Q_ATRASOS: meses con pago atrasado. Las transferencias regularizan los meses más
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
 order by a.anio, a.nro
