"""Verificación automatizada de widgets Tk reales con diálogos sustituidos."""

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


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def wait(root, app):
    deadline = time.monotonic() + 20
    while app.ocupado:
        root.update()
        if time.monotonic() > deadline:
            raise AssertionError("La operación de interfaz excedió el plazo")
        time.sleep(0.01)
    root.update()


def main():
    inventory = ROOT / "tests/fixtures/desktop_acceptance/inventario.xlsx"
    inspector = ROOT / "tests/fixtures/inspector_acceptance/desplazados_combinadas.xlsx"
    watched = [inventory, inspector]
    before = {path: digest(path) for path in watched}
    errors, infos = [], []
    with tempfile.TemporaryDirectory(prefix="dataclean-widget-qa-") as temporary:
        directory = Path(temporary)
        invalid = directory / "entrada_invalida.xlsx"
        invalid.write_bytes(b"contenido sintetico invalido")
        inv_exports = directory / "inventario"
        ins_exports = directory / "inspector"
        inv_exports.mkdir()
        ins_exports.mkdir()
        root = tk.Tk()
        root.withdraw()
        try:
            app = DataCleanApp(root)
            root.update()
            with patch("desktop_app.messagebox.showerror",
                       side_effect=lambda title, message, **kw: errors.append(message)), \
                 patch("desktop_app.messagebox.showinfo",
                       side_effect=lambda title, message, **kw: infos.append(message)), \
                 patch("desktop_app.messagebox.askokcancel", return_value=True):
                assert app.procesar_boton.instate(["disabled"])
                assert app.exportar_boton.instate(["disabled"])
                with patch("desktop_app.filedialog.askopenfilename", return_value=str(inventory)):
                    app.elegir.invoke()
                    assert app.ocupado
                    assert app.elegir.instate(["disabled"])
                    assert app.selector_modo.instate(["disabled"])
                    wait(root, app)
                assert not errors
                assert tuple(app.selector_hoja["values"]) == ("Catalogo", "Entrada")
                assert app.hoja.get() == ""
                assert app.procesar_boton.instate(["disabled"])
                app.hoja.set("Entrada")
                app.selector_hoja.event_generate("<<ComboboxSelected>>")
                root.update()
                assert not app.procesar_boton.instate(["disabled"])
                app.procesar_boton.invoke()
                assert app.ocupado
                assert app.exportar_boton.instate(["disabled"])
                wait(root, app)
                assert "Recibidas 2" in app.resumen.get()
                assert "Aceptadas 1" in app.resumen.get()
                assert "Cuarentena 1" in app.resumen.get()
                assert len(app.tabla.get_children()) == 1
                assert not app.exportar_boton.instate(["disabled"])
                assert list(inv_exports.iterdir()) == []
                with patch("desktop_app.filedialog.askdirectory", return_value=str(inv_exports)):
                    app.exportar_boton.invoke()
                    wait(root, app)
                (inv_run,) = inv_exports.iterdir()
                assert {p.name for p in inv_run.iterdir()} == {
                    "movimientos.csv", "incidencias.csv", "saldos.csv"}
                assert len(infos) == 1
                app.modo.set("Inspector Excel")
                app.selector_modo.event_generate("<<ComboboxSelected>>")
                root.update()
                assert app.resultado is None
                assert app.exportar_boton.instate(["disabled"])
                assert len(app.tabla.get_children()) == 0
                assert "Cero candidatos no significa ausencia" in app.nota.get()
                with patch("desktop_app.filedialog.askopenfilename", return_value=str(inspector)):
                    app.elegir.invoke()
                    wait(root, app)
                assert app.hoja.get() == "Todas las hojas"
                assert app.selector_hoja.instate(["disabled"])
                app.procesar_boton.invoke()
                wait(root, app)
                assert "Candidatos 2" in app.resumen.get()
                assert "Grupos repetidos 1" in app.resumen.get()
                assert len(app.tabla.get_children()) > 0
                for item in app.tabla.get_children():
                    visible = str(app.tabla.item(item, "values"))
                    assert "Persona Ficticia" not in visible
                    assert "quincena" not in visible
                with patch("desktop_app.filedialog.askdirectory", return_value=""):
                    app.exportar_boton.invoke()
                assert list(ins_exports.iterdir()) == []
                with patch("desktop_app.filedialog.askdirectory", return_value=str(ins_exports)):
                    app.exportar_boton.invoke()
                    wait(root, app)
                (ins_run,) = ins_exports.iterdir()
                assert {p.name for p in ins_run.iterdir()} == {"hallazgos.csv"}
                assert len(infos) == 2
                with patch("desktop_app.filedialog.askopenfilename", return_value=str(invalid)):
                    app.elegir.invoke()
                    wait(root, app)
                assert len(errors) == 1
                assert str(invalid) not in errors[0]
                assert "contenido sintetico" not in errors[0]
                assert app.ruta == ""
                assert app.resultado is None
                assert app.procesar_boton.instate(["disabled"])
                assert app.exportar_boton.instate(["disabled"])
                assert "interrumpida" in app.estado.get()
                assert invalid.read_bytes() == b"contenido sintetico invalido"
        finally:
            root.destroy()
        assert {path: digest(path) for path in watched} == before
    print("PASS widgets Tk reales: selección, hojas, estados, procesamiento y exportación voluntaria.")
    print("PASS cambio de modo limpia resultados; cancelación sin exportar; entrada inválida segura.")
    print("PASS originales sintéticos conservan SHA-256. Diálogos sustituidos, sin aceptación humana.")


if __name__ == "__main__":
    main()
