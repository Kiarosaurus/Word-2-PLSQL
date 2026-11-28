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
