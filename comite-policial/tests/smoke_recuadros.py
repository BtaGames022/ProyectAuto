import os, sys
ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
os.chdir(ROOT)
os.environ.setdefault("COMITE_TIPOS_JSON", os.path.join(
    __import__("tempfile").gettempdir(), "comite_tipos_prueba.json"))
sys.path.insert(0, ROOT)
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
import tempfile

from comite_policial.ui.app import App
from comite_policial.ui.recuadros import CASILLA_SI, CASILLA_NO
from comite_policial.core.recuadros import *

a = App(); a.update()
a._switch("recuadros"); a.update()

# Cargar el ejemplo mediante el formulario real
a.rv_tipo.set("Operativo con incautación de especies")
a._rec_cambiar_tipo()
a.rv_unidad.set("BRIGADA DE INVESTIGACION CRIMINAL VILLA ALEMANA")
a.rv_grupo.set("Grupo MT-0"); a.rv_det.set("1")
a.rv_titulo.insert("1.0", "Asociación ilícita\nInfracción Ley 20.000")
w = a._rec_widgets
w["Fecha"][0].delete(0, "end"); w["Fecha"][0].insert(0, "31.AGO.026")
w["Lugar"][0].insert(0, "Troncos Viejos.")
w["Detenidos"][0].insert("1.0", "01 hombre, chileno, de 43 años de edad, con orden de detención vigente por asociación ilícita.")
w["Diligencias"][0].insert("1.0", "Equipo Micro Tráfico Cero se percató de un vehículo con encargo por robo de placas patentes.")
w["Especies incautadas"][0].insert("1.0", "-01 vehículo tipo SUV, marca Ford, modelo Territory.\n-02 placas Patentes.")
w["Avaluó de las especies incautadas"][0].insert("1.0", "-19.300.000.-")
w["Resultados"][0].insert("1.0", "Fiscalía instruyó la devolución del vehículo a su propietario.")
a._rec_guardar(); a.update()
a._rec_duplicar(); a.update()
a.rv_tipo.set("Fiscalización Migratoria"); a._rec_cambiar_tipo(); a.update()
print("n recuadros", len(a.recuadros))
rec = a.recuadros[0]
print(grupos_izquierda(rec))
for p in parrafos_derecha(rec): print(p)
# Selección de recuadros para el PowerPoint (casilla PPT)
assert len(a._estado_pptx()["recuadros"]) == len(a.recuadros)
a.recuadros[0]["en_pptx"] = False
assert len(a._estado_pptx()["recuadros"]) == len(a.recuadros) - 1
a._rec_refrescar_lista(0); a.update()
assert a.t_rec.raw_values(a.t_rec.get_children()[0])[0] == CASILLA_NO
print(a.v_rec_pptx.get())
a._rec_marcar_todas(False)
assert a._estado_pptx()["recuadros"] == []
a._rec_marcar_todas(True)

# Tipo de procedimiento escrito a mano (no está en la lista ni se guarda en JSON)
from comite_policial.config.catalogos import TIPOS_RECUADRO
a._rec_nuevo(); a.update()
campos_antes = [d[0] for d in a._rec_defs_actuales()]
a.rv_unidad.set("Brigada de Prueba")
a.rv_tipo.set("Procedimiento   especial de prueba")      # texto libre
a._rec_guardar(); a.update()                                # sin pulsar Enter
nuevo = a.recuadros[-1]
assert nuevo["tipo"] == "Procedimiento especial de prueba", nuevo["tipo"]
assert [d[0] for d in nuevo["defs"]] == campos_antes        # hereda los campos en el recuadro
assert nuevo["tipo"] not in TIPOS_RECUADRO
assert nuevo["tipo"] not in a._rec_cb.cget("values")
assert not os.path.isfile(os.environ["COMITE_TIPOS_JSON"])
# mayúsculas distintas: usa el tipo existente del catálogo
a._rec_nuevo(); a.rv_tipo.set("operativo con incautación de especies"); a._rec_tipo_escrito()
assert a.rv_tipo.get() == "Operativo con incautación de especies"
# texto vacío: vuelve al último tipo válido
a.rv_tipo.set("  "); a._rec_tipo_escrito()
assert a.rv_tipo.get().strip() in TIPOS_RECUADRO
a.recuadros.pop()
# Cuadro único de Detalle: edición libre también en los tipos del catálogo
a._rec_nuevo(); a.update()
assert a._rec_det_libre
assert "Fecha" in a._rec_widgets and a._rec_widgets["Fecha"][0].winfo_class() == "Entry"
assert a._rec_texto.winfo_class() == "Text"
texto_tipo = a._rec_texto.get("1.0", "end-1c")
assert texto_tipo.startswith("Lugar:")
# Escribir después del rótulo
a._rec_texto.insert("1.6", " Av. Alemania 123")
a._rec_texto.edit_modified(True)
a._rec_det_modificado()
assert a._rec_valores_campos()["Lugar"] == "Av. Alemania 123"
# Un rótulo nuevo escrito a mano es un campo propio, no parte del anterior
a._rec_texto.insert("end", "\n\nVictima: N.N., 30 años")
a._rec_texto.edit_modified(True)
a._rec_det_modificado()
campos = a._rec_valores_campos()
assert campos["Victima"] == "N.N., 30 años", campos
assert not campos["Resultados"], campos
assert [e for e, _ in a._rec_defs_actuales()][-1] == "Victima"
par = parrafos_derecha(a._rec_leer_form())
assert par[-1] == [("Victima: ", True), ("N.N., 30 años", False)], par
# Borrar un rótulo del tipo lo quita de verdad (del cuadro y de la vista previa)
ini = a._rec_texto.search("Diligencias:", "1.0")
a._rec_texto.delete(ini, ini + " lineend")
a._rec_texto.edit_modified(True)
a._rec_det_modificado()
assert "Diligencias" not in a._rec_valores_campos()
assert "Diligencias" not in [e for e, _ in a._rec_defs_actuales()]
# Sobrescribir un rótulo del tipo por otro
ini = a._rec_texto.search("Resultados:", "1.0")
a._rec_texto.delete(ini, ini + " lineend")
a._rec_texto.insert(ini, "Especies: 01 teléfono")
a._rec_texto.edit_modified(True)
a._rec_det_modificado()
campos = a._rec_valores_campos()
assert "Resultados" not in campos and campos["Especies"] == "01 teléfono", campos
# El formato por defecto del tipo no se tocó: al volver a elegirlo, vuelve entero
a._rec_nuevo(); a.update()
assert [e for e, _ in TIPOS_RECUADRO["Otro (Formato Libre)"]] == [
    "Fecha", "Lugar", "Diligencias", "Resultados"]
assert a._rec_texto.get("1.0", "end-1c") == texto_tipo

# Tipo nuevo manual -> permite reemplazar todo el recuadro de texto libremente
a.rv_unidad.set("Brigada de Prueba")
a.rv_tipo.set("Operativo libre de prueba")
a._rec_tipo_escrito()
assert a._rec_det_libre
a._rec_widgets["Fecha"][0].delete(0, "end")
a._rec_widgets["Fecha"][0].insert(0, "02.NOV.026")
a._rec_texto.delete("1.0", "end")
a._rec_texto.insert("1.0", "Sector: Feria Pinto\n\nFiscalizados: 40 personas\n\nDetalle:\n-02 detenidos\n-01 vehículo incautado")
a._rec_texto.edit_modified(True)
a._rec_det_modificado()
a._rec_guardar(); a.update()
libre = a.recuadros[-1]
assert libre["tipo"] == "Operativo libre de prueba"
assert libre["campos"]["Fecha"] == "02.NOV.026"
assert libre["campos"]["Sector"] == "Feria Pinto"
assert libre["campos"]["Fiscalizados"] == "40 personas"
assert "-02 detenidos" in libre["campos"]["Detalle"]
assert [d[0] for d in campos_def(libre)] == ["Fecha", "Sector", "Fiscalizados", "Detalle"]
a.recuadros.pop()
assert "Operativo libre de prueba" not in TIPOS_RECUADRO
assert "Procedimiento especial de prueba" not in TIPOS_RECUADRO
assert not os.path.isfile(os.environ["COMITE_TIPOS_JSON"])
with tempfile.TemporaryDirectory() as tmp:
    ruta, avisos = a._gen_pptx(tmp)
    assert os.path.isfile(ruta), ruta
    print("pptx OK:", len(a.recuadros), "recuadros, avisos:", avisos)
a.destroy()
