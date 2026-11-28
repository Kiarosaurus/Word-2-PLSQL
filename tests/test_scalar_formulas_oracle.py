"""Regresión de FIELD/LABEL sobre fórmulas de fila, con datos completamente ficticios.

Usa PRINT_ORACLE_DSN/USER/PASSWORD como las otras pruebas Oracle. Requiere un
esquema de pruebas con CREATE PROCEDURE: crea un paquete temporal de nombre único
y lo elimina al terminar. Sin conexión configurada se omite; nunca usa proyectos privados.
"""
from __future__ import annotations

import json
from uuid import uuid4

import pytest

from tests.test_layout import base_document, data_table
from tests.test_side_layout import read
from tests.test_side_layout_oracle import oracle  # noqa: F401 (fixture)


@pytest.fixture
def formula_package(oracle):
    name = "T_SCALAR_" + uuid4().hex[:12].upper()
    with oracle.cursor() as cursor:
        created = False
        try:
            cursor.execute(f"""create package {name} authid current_user as
                function row_label return varchar2;
                function global_label return varchar2;
                function current_label return varchar2;
            end;""")
            created = True
            cursor.execute(f"""create package body {name} as
                function row_label return varchar2 is
                    code varchar2(100) := rpt_layout.txt('CODE');
                begin
                    if code is null then raise no_data_found; end if;
                    return 'ACCOUNT_' || code;
                end;
                function global_label return varchar2 is begin return 'GLOBAL_OK'; end;
                function current_label return varchar2 is begin return 'AFTER_' || rpt_layout.txt('CODE'); end;
            end;""")
            cursor.execute("select text from user_errors where name=:name order by sequence", name=name)
            assert not cursor.fetchall(), "El paquete ficticio no compila; revisar USER_ERRORS"
            yield oracle, name
        finally:
            if created:
                cursor.execute(f"drop package {name}")


@pytest.mark.parametrize("with_detail", [False, True])
@pytest.mark.parametrize("empty_master", [False, True])
def test_scalar_descriptions_survive_measurement_draw_and_other_query_context(tmp_path, formula_package, with_detail, empty_master):
    import oracledb

    connection, package = formula_package
    doc = base_document()
    if with_detail:
        data_table(doc, ["{{COLUMN:DETAIL.CODE}}"])
    # La descripción se mide ANTES que el importe, exactamente la secuencia que perdía el texto.
    doc.add_paragraph("{{FIELD:MASTER.CF_LABEL}}")
    doc.add_paragraph("{{FIELD:MASTER.AMOUNT}}")
    doc.add_paragraph("{{LABEL:MASTER.CF_LABEL|LABEL_OK}}")
    if with_detail:
        doc.add_paragraph("{{FIELD:CF_CURRENT}}")
    # Una fórmula global no debe abrir la consulta artificial que fallaría al ejecutarse.
    doc.add_paragraph("{{FIELD:UNUSED.CF_GLOBAL}}")
    template, diagnostics = read(doc, tmp_path)
    assert template is not None, diagnostics.to_dict()
    queries = {
        "MASTER": {"sql": "select 'GOOD' as code, 17 as amount from dual" + (" where 1=0" if empty_master else ""),
                   "columns": ["CODE", "AMOUNT"], "formulas": ["CF_LABEL"], "binds": []},
        "DETAIL": {"sql": "select 'STALE' as code from dual", "columns": ["CODE"], "binds": []},
        "UNUSED": {"sql": "select 1/0 as x from dual", "columns": ["X"], "binds": []},
    }
    model = {"package": package, "formulas": {
        "CF_LABEL": {"q": "MASTER", "t": "T", "f": "row_label"},
        "CF_GLOBAL": {"q": None, "t": "T", "f": "global_label"},
        "CF_CURRENT": {"q": None, "t": "T", "f": "current_label"},
    }, "placeholders": {}, "summaries": {}}
    with connection.cursor() as cursor:
        cursor.setinputsizes(layout=oracledb.DB_TYPE_CLOB, queries=oracledb.DB_TYPE_CLOB, model=oracledb.DB_TYPE_CLOB)
        cursor.execute("select rpt_layout.render(:layout,:queries,'{}',rpt_layout.t_binds(),:model) from dual",
                       layout=json.dumps(template.layout), queries=json.dumps(queries), model=json.dumps(model))
        pdf = cursor.fetchone()[0].read()
    assert (b"ACCOUNT_GOOD" in pdf) == (not empty_master)
    assert (b"LABEL_OK" in pdf) == (not empty_master)
    assert b"ACCOUNT_STALE" not in pdf
    assert b"GLOBAL_OK" in pdf
    if with_detail:
        assert b"AFTER_STALE" in pdf
