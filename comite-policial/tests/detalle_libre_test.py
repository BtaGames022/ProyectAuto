"""Edición libre del cuadro «Detalle»: agregar, cambiar y borrar rótulos.

Sin interfaz: prueba el núcleo que usan el editor y la vista previa
(core.detalle y core.recuadros.parrafos_derecha).
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from comite_policial.core.detalle import clases_de, marcas, parse, render

TIPO = [("Lugar", "linea"), ("Diligencias", "parrafo"), ("Resultados", "parrafo")]
CLASES = clases_de(TIPO)


def campos_y_defs(texto):
    defs, campos = parse(texto, CLASES)
    return [list(d) for d in defs], campos


# ── Punto de partida: los rótulos del tipo ───────────────────────────────────
base = render(TIPO, {})
assert base == "Lugar: \n\nDiligencias: \n\nResultados: ", repr(base)
defs, campos = campos_y_defs(base)
assert [d[0] for d in defs] == ["Lugar", "Diligencias", "Resultados"]
assert all(v == "" for v in campos.values())

# ── Un rótulo escrito a mano es un campo propio, no parte del anterior ───────
texto = ("Lugar: Av. Alemania 123\n\nDiligencias: Empadronamiento\n\n"
         "Resultados: 01 detenido\n\nVictima: N.N., 30 años")
defs, campos = campos_y_defs(texto)
assert [d[0] for d in defs] == ["Lugar", "Diligencias", "Resultados", "Victima"]
assert campos["Resultados"] == "01 detenido", campos["Resultados"]
assert campos["Victima"] == "N.N., 30 años", campos["Victima"]
assert ("Victima", "parrafo") in [tuple(d) for d in defs]

# en la vista previa sale como una línea aparte, con su rótulo en negrita
from comite_policial.core.recuadros import parrafos_derecha

rec = {"defs": defs, "campos": campos}
par = parrafos_derecha(rec)
assert par[-1] == [("Victima: ", True), ("N.N., 30 años", False)], par
assert [("Resultados: ", True), ("01 detenido", False)] in par, par

# ── Borrar un rótulo del tipo lo quita de verdad ─────────────────────────────
defs, campos = campos_y_defs("Lugar: Av. Alemania 123\n\nResultados: 01 detenido")
assert [d[0] for d in defs] == ["Lugar", "Resultados"]
assert "Diligencias" not in campos
assert all("Diligencias" not in t for p in parrafos_derecha({"defs": defs, "campos": campos})
           for t, _ in p)

# borrarlo todo deja el cuadro sin campos
assert parse("", CLASES) == ([], {})
assert parse("   \n\n ", CLASES) == ([], {})

# ── Sobrescribir un rótulo por otro ──────────────────────────────────────────
defs, campos = campos_y_defs("Lugar: Quilpué\n\nEspecies: 01 teléfono")
assert [d[0] for d in defs] == ["Lugar", "Especies"]
assert campos["Especies"] == "01 teléfono"

# ── El formato por defecto del tipo se conserva ──────────────────────────────
# «Resultados» es párrafo en este tipo: sigue siéndolo aunque el texto vaya debajo
defs, campos = campos_y_defs("Resultados:\n01 detenido")
assert dict(defs)["Resultados"] == "parrafo", defs
assert campos["Resultados"] == "01 detenido"
# y si el tipo lo define como lista, sigue siendo lista aunque se escriba al lado
lista = clases_de([("Resultados", "lista")])
defs, campos = parse("Resultados: 01 detenido", lista)
assert defs == [("Resultados", "lista")], defs
# un rótulo nuevo sin texto al lado arranca como lista (ítems debajo)
defs, campos = campos_y_defs("Especies:\n-01 teléfono\n-02 relojes")
assert defs == [["Especies", "lista"]], defs
assert campos["Especies"] == "-01 teléfono\n-02 relojes"
# el tipo del catálogo no se tocó
assert TIPO == [("Lugar", "linea"), ("Diligencias", "parrafo"), ("Resultados", "parrafo")]

# ── Rótulos repetidos y negrita ──────────────────────────────────────────────
defs, campos = campos_y_defs("Victima: uno\n\nVictima: dos")
assert [d[0] for d in defs] == ["Victima", "Victima (2)"]
assert campos["Victima (2)"] == "dos"
assert parrafos_derecha({"defs": defs, "campos": campos})[-1][0] == ("Victima: ", True)

t = "Lugar: Quilpué\nno es un rotulo: minúsculas\n\nVictima: N.N."
assert [t[i:f] for i, f in marcas(t)] == ["Lugar:", "Victima:"]

# texto suelto antes del primer rótulo no se pierde
defs, campos = campos_y_defs("algo escrito sin rótulo\n\nLugar: Quilpué")
assert defs[0][0] == "Detalle" and campos["Detalle"] == "algo escrito sin rótulo"

print("detalle_libre_test OK")
