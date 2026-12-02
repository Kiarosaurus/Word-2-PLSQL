"""La conversión y compilación no deben bloquear el hilo de Tk."""
from pathlib import Path
from threading import Event, get_ident
from time import monotonic, sleep

import pytest

from corporate_report_compiler.gui import CompilerApplication
from tests.support import make_valid_project


@pytest.fixture(scope="module")
def tk_root():
    import tkinter as tk

    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"Tk no disponible: {exc}")
    root.withdraw()
    yield root
    root.destroy()


@pytest.fixture
def app(tk_root):
    import gc

    # Recolectar en el hilo de Tk los ciclos de ventanas cerradas antes de crear trabajadores.
    gc.collect()
    application = CompilerApplication(tk_root)
    yield application
    for child in tk_root.winfo_children():
        child.destroy()


def pump(app, done):
    deadline = monotonic() + 5
    while not done() and monotonic() < deadline:
        app.root.update()
        sleep(.005)
    assert done(), "La operación no entregó su resultado a Tk"


def test_worker_keeps_tk_responsive_and_delivers_result_on_main_thread(app):
    main_thread = get_ident()
    gate = Event()
    events = []
    result = []

    def work():
        assert get_ident() != main_thread
        assert gate.wait(3), "Tk no atendió el evento que permite continuar"
        return 42

    def tick():
        events.append(app._busy)
        gate.set()

    def complete(value):
        result.append((value, get_ident()))

    app.root.after(100, tick)
    app._background(work, complete)
    assert app._busy
    assert str(app.copy_button.cget("state")) == "disabled"
    # Otra operación no puede competir con la que está escribiendo el proyecto.
    app._background(lambda: pytest.fail("Operación duplicada"), complete)
    pump(app, lambda: bool(result))
    assert events == [True]
    assert result == [(42, main_thread)]
    assert not app._busy
    assert str(app.copy_button.cget("state")) == "disabled"  # estado anterior


def test_failure_displays_traceback_and_restores_controls(app):
    def fail():
        raise ValueError("fallo ficticio")

    app.open_button.configure(state="normal")
    app._background(fail, lambda _: pytest.fail("No debe invocar éxito"))
    pump(app, lambda: not app._busy)
    assert "ValueError: fallo ficticio" in app.result.get("1.0", "end")
    assert str(app.open_button.cget("state")) == "normal"
    assert app.root.cget("cursor") == ""


def test_completion_can_start_the_next_stage(app):
    received = []

    def stage_two(value):
        app._background(lambda: value + 1, received.append)

    app._background(lambda: 1, stage_two)
    pump(app, lambda: bool(received))
    assert received == [2]


def test_compile_button_uses_background_and_keeps_generated_output(tmp_path, app):
    project = make_valid_project(tmp_path / "project")
    app._set_project(Path(project))
    app._compile()
    assert app._busy
    pump(app, lambda: not app._busy)
    assert app._last_result is not None
    assert app._last_result.valid, app.result.get("1.0", "end")
    assert app._last_process.is_file()
    assert str(app.copy_button.cget("state")) == "normal"


def test_page_item_change_recompiles_into_the_custom_output(tmp_path, app):
    from corporate_report_compiler.workspace import change_page

    project = make_valid_project(tmp_path / "project")
    app._set_project(project)
    app._output_chosen_for = app.project.get()
    app.output.set(str(tmp_path / "custom"))
    change = change_page(project, "94")
    assert change.error is None
    app._show_renamed(project, change)
    pump(app, lambda: not app._busy)
    assert app._last_result.valid, app.result.get("1.0", "end")
    assert app._last_process.parent == tmp_path / "custom"
    assert '"item":"P94_DNI"' in app._last_process.read_text(encoding="utf-8")
    assert "Compilación automática correcta" in app.result.get("1.0", "end")


def walk(widget):
    for child in widget.winfo_children():
        yield child
        yield from walk(child)


@pytest.mark.parametrize("tab", ["tables", "functions"])
def test_source_apply_button_saves_and_recompiles(tmp_path, app, tab):
    from corporate_report_compiler.sources import project_tables, project_functions

    project = make_valid_project(tmp_path / "project", query=(
        "select identidad(p.vdni) as vdni, p.vnom, d.descripcion as departamento "
        "from persona p left join departamento d on d.id=p.departamento_id "
        "where (:P_DNI is null or p.vdni=:P_DNI)"))
    app._set_project(project)
    window = app.tk.Toplevel(app.root)
    window.withdraw()
    frame = app.ttk.Frame(window)
    frame.pack()
    (app._tables_tab if tab == "tables" else app._functions_tab)(frame, project, window)
    schema = next(w for w in walk(frame) if w.winfo_class() == "TEntry")
    schema.delete(0, "end")
    schema.insert(0, "APP")
    button = next(w for w in walk(frame) if w.winfo_class() == "TButton" and w.cget("text") == "Aplicar a todas")
    button.invoke()
    assert app._busy
    pump(app, lambda: not app._busy)
    assert app._last_result.valid, app.result.get("1.0", "end")
    objects = project_tables(project) if tab == "tables" else project_functions(project)
    assert any(form.startswith("APP.") for obj in objects for form in obj.forms)
    sql = "\n".join(f.read_text(encoding="utf-8") for f in app._last_result.artifacts if f.suffix == ".sql")
    assert "APP." in sql
    if tab == "functions":
        tree = next(w for w in walk(frame) if w.winfo_class() == "Treeview")
        tree.selection_set("IDENTIDAD")
        next(w for w in walk(frame) if w.winfo_class() == "TRadiobutton" and w.cget("text") == "Esquema").invoke()
        label = "Eliminar esquema y DB link"
    else:
        label = "Quitar esquema y DB link a todas"
    next(w for w in walk(frame) if w.winfo_class() == "TButton" and w.cget("text") == label).invoke()
    pump(app, lambda: not app._busy)
    assert app._last_result.valid, app.result.get("1.0", "end")
    sql = "\n".join(f.read_text(encoding="utf-8") for f in app._last_result.artifacts if f.suffix == ".sql")
    assert "APP." not in sql


def test_automatic_compile_failure_keeps_previous_output_and_reports_errors(tmp_path, app):
    import json

    project = make_valid_project(tmp_path / "project")
    app._set_project(project)
    app._compile()
    pump(app, lambda: not app._busy)
    before = {p: p.read_bytes() for p in app._last_result.artifacts}
    data = json.loads(project.read_text(encoding="utf-8"))
    data["template"] = "missing.docx"
    project.write_text(json.dumps(data), encoding="utf-8")
    app._compile_saved(project, "Cambio guardado")
    pump(app, lambda: not app._busy)
    assert not app._last_result.valid
    assert "compilación automática falló" in app.result.get("1.0", "end")
    assert {p: p.read_bytes() for p in before} == before


@pytest.mark.parametrize("valid_word", [True, False])
def test_update_word_recompiles_only_after_a_successful_update(tmp_path, app, monkeypatch, valid_word):
    from tests.support import build_valid_docx

    project = make_valid_project(tmp_path / "project")
    app._set_project(project)
    source = tmp_path / "new.docx"
    if valid_word:
        build_valid_docx(source)
    monkeypatch.setattr("tkinter.filedialog.askopenfilename", lambda **_: str(source))
    monkeypatch.setattr("tkinter.messagebox.askyesno", lambda *_, **__: True)
    app._update_docx()
    pump(app, lambda: not app._busy)
    if valid_word:
        assert app._last_result.valid, app.result.get("1.0", "end")
        assert app._last_process.is_file()
        assert "Compilación automática correcta" in app.result.get("1.0", "end")
    else:
        assert app._last_result is None
        assert "NO SE ACTUALIZÓ EL WORD" in app.result.get("1.0", "end")


def test_automatic_layout_compile_keeps_package_and_process_in_project_root(tmp_path, app):
    import json
    from tests.test_side_layout import example, project_for
    from corporate_report_compiler.workspace import import_docx, change_page

    project_for(example(), tmp_path)
    loaded = import_docx(tmp_path / "side.docx", projects_root=tmp_path / "proyectos", page="71")
    project = loaded.paths.project
    raw = json.loads(project.read_text(encoding="utf-8"))
    raw["parameters"] = [{"name": "N", "item": "P71_N", "type": "NUMBER"}]
    project.write_text(json.dumps(raw), encoding="utf-8")
    (project.parent / raw["queries"]["QA"]).write_text("select 1 as N from dual where :N is null", encoding="utf-8")
    app._set_project(project)
    change = change_page(project, "94")
    assert change.error is None
    app._show_renamed(project, change)
    pump(app, lambda: not app._busy)
    assert app._last_result.valid, app.result.get("1.0", "end")
    assert app._last_process.parent == loaded.paths.project_dir
    assert (loaded.paths.generated_dir / "layout.json").is_file()
    assert any(p.name.startswith("rpt_") and p.parent == loaded.paths.project_dir for p in app._last_result.artifacts)
