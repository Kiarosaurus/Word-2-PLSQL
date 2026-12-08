"""Regresión de FIELD/LABEL_IF sobre fórmulas de fila, con datos completamente ficticios.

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
                function row_amount return number;
                function running_balance return number;
                function group_value return number;
                function detail_value return number;
                function stats return varchar2;
            end;""")
            created = True
            cursor.execute(f"""create package body {name} as
                group_calls number := 0;
                detail_calls number := 0;
                function row_label return varchar2 is
                    code varchar2(100) := rpt_layout.txt('CODE');
                begin
                    if code is null then raise no_data_found; end if;
                    return 'ACCOUNT_' || code;
                end;
                function global_label return varchar2 is begin return 'GLOBAL_OK'; end;
                function current_label return varchar2 is begin return 'AFTER_' || rpt_layout.txt('CODE'); end;
                function row_amount return number is begin return rpt_layout.num('AMOUNT'); end;
                function running_balance return number is begin return 1000-rpt_layout.num('CS_CREDIT'); end;
                function group_value return number is
                    ignored number;
                begin
                    group_calls := group_calls + 1;
                    ignored := rpt_layout.num('CS_ALL');
                    rpt_layout.set_txt('CP_GROUP', 'G_' || group_calls);
                    return group_calls;
                end;
                function detail_value return number is begin detail_calls := detail_calls+1; return rpt_layout.num('SEQ'); end;
                function stats return varchar2 is begin return group_calls || ':' || detail_calls; end;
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
    doc.add_paragraph("{{LABEL_IF:MASTER.CF_LABEL|LABEL_OK}}")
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


@pytest.mark.parametrize("buffered", [False, True])
@pytest.mark.parametrize("filtered", [False, True])
@pytest.mark.parametrize("reset", [False, True])
def test_formulas_see_current_running_total_with_filters_and_group_resets(tmp_path, formula_package, buffered, filtered, reset):
    import oracledb

    connection, package = formula_package
    doc = base_document()
    data_table(doc, ["{{COLUMN:MOV.SEQ}}", "BAL {{COLUMN:MOV.CF_BAL|FM9990}}",
                     "ROW {{COLUMN:MOV.CS_ROW|FM9990}}"])
    if buffered:
        doc.tables[0].rows[0].cells[0].text = "TOTAL {{SUM:MOV.AMOUNT|FM9990}}"
    template, diagnostics = read(doc, tmp_path)
    assert template is not None, diagnostics.to_dict()
    query = {"sql": "select 1 seq, 1 day_id, 10 amount from dual union all "
                    "select 2, 1, -50 from dual union all select 3, 1, 20 from dual union all "
                    "select 4, 2, 7 from dual order by seq",
             "columns": ["SEQ", "DAY_ID", "AMOUNT"], "formulas": ["CF_BAL", "CF_AMOUNT"], "binds": []}
    if filtered:
        query["rf"] = [{"s": "AMOUNT", "v": 0}]
    summaries = {"CS_CREDIT": {"q": "MOV", "s": "CF_AMOUNT", "f": "sum", "run": True},
                 "CS_ROW": {"q": "MOV", "s": "SEQ", "f": "count", "run": True}}
    if reset:
        for definition in summaries.values():
            definition["rk"] = ["DAY_ID"]
    model = {"package": package, "formulas": {
        "CF_BAL": {"q": "MOV", "t": "N", "f": "running_balance"},
        "CF_AMOUNT": {"q": "MOV", "t": "N", "f": "row_amount"}},
        "summaries": summaries, "placeholders": {}}
    with connection.cursor() as cursor:
        cursor.setinputsizes(layout=oracledb.DB_TYPE_CLOB, queries=oracledb.DB_TYPE_CLOB, model=oracledb.DB_TYPE_CLOB)
        cursor.execute("select rpt_layout.render(:layout,:queries,'{}',rpt_layout.t_binds(),:model) from dual",
                       layout=json.dumps(template.layout), queries=json.dumps({"MOV": query}), model=json.dumps(model))
        pdf = cursor.fetchone()[0].read()
    total = count = 0
    previous = None
    expected = []
    for group, amount in [(1, 10), (1, -50), (1, 20), (2, 7)]:
        if filtered and amount <= 0:
            continue
        if reset and group != previous:
            total = count = 0
        total += amount
        count += 1
        previous = group
        expected.append((1000-total, count))
    for balance, count in expected:
        assert f"BAL {balance}".encode() in pdf
        assert f"ROW {count}".encode() in pdf
    assert pdf.count(b"BAL ") == len(expected)


def test_group_formulas_run_once_per_group_and_preserve_holder_values(tmp_path, formula_package):
    import oracledb

    connection, package = formula_package
    doc = base_document()
    data_table(doc, ["{{COLUMN:MOV.CF_GROUP}} {{COLUMN:MOV.CP_GROUP}}", "D {{COLUMN:MOV.CF_DETAIL}}"])
    # Fuerza el flujo con filas almacenadas, como los cierres mensuales de Reports.
    doc.tables[0].rows[0].cells[0].text = "TOTAL {{SUM:MOV.AMOUNT}}"
    template, diagnostics = read(doc, tmp_path)
    assert template is not None, diagnostics.to_dict()
    query = {"sql": "select 1 seq, 2025 yr, cast(null as varchar2(2)) mo, 1 amount from dual union all "
                    "select 2,2025,null,1 from dual union all select 3,2025,'01',1 from dual union all "
                    "select 4,2025,'01',1 from dual union all select 5,2025,'02',1 from dual union all "
                    "select 6,2026,'01',1 from dual union all select 7,2025,'01',1 from dual order by seq",
             "columns": ["SEQ", "YR", "MO", "AMOUNT"], "formulas": ["CF_GROUP", "CF_DETAIL"], "binds": []}
    model = {"package": package, "formulas": {
        "CF_GROUP": {"q": "MOV", "t": "N", "f": "group_value", "g": ["YR", "MO"]},
        "CF_DETAIL": {"q": "MOV", "t": "N", "f": "detail_value"}},
        "placeholders": {"CP_GROUP": {"t": "T", "by": ["CF_GROUP"]}},
        "summaries": {"CS_ALL": {"q": "MOV", "s": "AMOUNT", "f": "sum"}}}
    with connection.cursor() as cursor:
        cursor.setinputsizes(layout=oracledb.DB_TYPE_CLOB, queries=oracledb.DB_TYPE_CLOB, model=oracledb.DB_TYPE_CLOB)
        cursor.execute("select rpt_layout.render(:layout,:queries,'{}',rpt_layout.t_binds(),:model) from dual",
                       layout=json.dumps(template.layout), queries=json.dumps({"MOV": query}), model=json.dumps(model))
        pdf = cursor.fetchone()[0].read()
        cursor.execute(f"select {package}.stats from dual")
        assert cursor.fetchone()[0] == "5:7"
    for group, count in [(1,2),(2,2),(3,1),(4,1),(5,1)]:
        assert pdf.count(f"{group} G_{group}".encode()) == count
