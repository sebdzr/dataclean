"""Comprobación Tk real de filtros y estado con diálogos sintéticos sustituidos."""

import copy
import csv
import hashlib
from pathlib import Path
import sys
import tempfile
import time
import tkinter as tk
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from desktop_app import DataCleanApp


def wait(root, app):
    deadline = time.monotonic() + 20
    while app.ocupado:
        root.update()
        if time.monotonic() > deadline:
            raise AssertionError("La operación excedió el plazo")
        time.sleep(0.01)
    root.update()
    assert app.progreso.winfo_manager() == ""
    assert float(app.progreso["value"]) == 0


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def main():
    inspector = ROOT / "tests/fixtures/desktop_acceptance/inspector.xlsx"
    inventory = ROOT / "tests/fixtures/desktop_acceptance/inventario.xlsx"
    hashes = {p: digest(p) for p in (inspector, inventory)}
    errors, infos = [], []
    with tempfile.TemporaryDirectory(prefix="dataclean-ux-widget-") as temporary:
        directory = Path(temporary)
        invalid = directory / "invalido.xlsx"
        invalid.write_bytes(b"marcador sintetico invalido")
        root = tk.Tk()
        root.withdraw()
        try:
            app = DataCleanApp(root)
            root.update()
            assert app.progreso.winfo_manager() == ""
            with (
                patch("desktop_app.messagebox.showerror",
                      side_effect=lambda title, message, **kw: errors.append(message)),
                patch("desktop_app.messagebox.showinfo",
                      side_effect=lambda title, message, **kw: infos.append(message)),
                patch("desktop_app.messagebox.askokcancel", return_value=True),
            ):
                app.modo.set("Inspector Excel")
                app._cambiar_modo()
                with patch("desktop_app.filedialog.askopenfilename", return_value=str(inspector)):
                    app.elegir.invoke()
                    assert app.ocupado
                    assert app.progreso.winfo_manager() == "pack"
                    assert app.elegir.instate(["disabled"])
                    wait(root, app)
                app.procesar_boton.invoke()
                assert app.ocupado
                assert app.progreso.winfo_manager() == "pack"
                wait(root, app)
                original = copy.deepcopy(app.resultado)
                all_count = len(original["hallazgos"])
                shown = [app.tabla.item(item, "values") for item in app.tabla.get_children()]
                assert shown
                assert all(row[2] in ("Error", "Advertencia") for row in shown)
                assert len(shown) < all_count
                assert f"Total {all_count}" in app.contador.get()
                app._mostrar_todo()
                assert len(app.tabla.get_children()) == all_count
                app._filtros_iniciales()
                assert len(app.tabla.get_children()) == len(shown)
                assert app.resultado == original
                with patch("desktop_app.filedialog.askdirectory", return_value=str(directory)):
                    app.exportar_boton.invoke()
                    wait(root, app)
                (report,) = directory.glob("inspeccion-*")
                with (report / "hallazgos.csv").open(encoding="utf-8-sig", newline="") as stream:
                    assert len(list(csv.DictReader(stream, delimiter=";"))) == all_count
                assert app.resultado == original

                # Al procesar de nuevo se descarta antes el resultado previo.
                with patch("desktop_app.presenter.procesar", side_effect=ValueError("SECRETO_SINTETICO")):
                    app.procesar_boton.invoke()
                    assert app.resultado is None
                    wait(root, app)
                assert len(errors) == 1
                assert "SECRETO" not in errors[0]
                assert len(app.tabla.get_children()) == 0
                assert app.exportar_boton.instate(["disabled"])
                assert not app.elegir.instate(["disabled"])

                app.modo.set("Inventarios")
                app._cambiar_modo()
                with patch("desktop_app.filedialog.askopenfilename", return_value=str(inventory)):
                    app.elegir.invoke()
                    wait(root, app)
                app.hoja.set("Entrada")
                app._cambiar_hoja()
                app.procesar_boton.invoke()
                wait(root, app)
                assert "Aceptadas 1" in app.resumen.get()
                assert app.resultado is not None
                with patch("desktop_app.filedialog.askopenfilename", return_value=str(invalid)):
                    app.elegir.invoke()
                    assert app.resultado is None
                    wait(root, app)
                assert len(errors) == 2
                assert app.ruta == ""
                assert app.resultado is None
                assert app.exportar_boton.instate(["disabled"])
                assert app.procesar_boton.instate(["disabled"])
                assert len(app.tabla.get_children()) == 0
                assert app.contador.get() == "Visibles 0 · Total 0"
                assert str(invalid) not in errors[-1]
        finally:
            root.destroy()
    assert {p: digest(p) for p in hashes} == hashes
    print("PASS Tk: filtros iniciales/todas, contador y exportación completa sin mutar resultado.")
    print("PASS Tk: progreso oculto/restablecido en éxito, fallo de proceso y fallo de lectura.")
    print("PASS Tk: nuevo archivo descarta resultados y controles coherentes; SHA conservados.")


if __name__ == "__main__":
    main()
