"""Editor del detalle del recuadro: fecha con calendario + un cuadro de texto como el del Word.

El cuadro es siempre de edición libre: se puede agregar, cambiar, sobrescribir o
borrar cualquier rótulo, incluidos los que trae el tipo de procedimiento. Lo que
el tipo aporta es el formato por defecto (con qué rótulos arranca el cuadro y la
clase de cada uno), y ese formato no se altera por editar un recuadro.
"""
import tkinter as tk

from comite_policial.config.catalogos import TIPOS_RECUADRO
from comite_policial.config.theme import *
from comite_policial.core.detalle import clases_de, marcas, parse, render
from comite_policial.core.recuadros import TIPO_DEFECTO, TIPO_IMPORTADO
from comite_policial.ui.widgets import Boton

AYUDA = ("Escribe a continuación de cada rótulo. Puedes agregar, cambiar o borrar "
         "cualquiera: una línea «Rótulo: texto» crea un campo en negrita y borrar "
         "la línea lo quita. Al elegir de nuevo el tipo vuelven sus rótulos.")


class _Campo:
    """Acceso a un campo del cuadro con la interfaz mínima de un Entry/Text
    (get, insert, delete). Sirve a pruebas y a código que edita un campo por nombre."""

    def __init__(self, app, etiqueta, clase):
        self._app, self._etq, self._clase = app, etiqueta, clase

    def winfo_class(self):
        return "Text"

    def get(self, *_a):
        return self._app._rec_det_leer()[1].get(self._etq, "")

    def insert(self, indice, texto):
        v = self.get()
        self._app._rec_det_campo(self._etq, self._clase,
                                 texto + v if str(indice) in ("0", "1.0") else v + texto)

    def delete(self, *_a):
        self._app._rec_det_campo(self._etq, self._clase, "")

    def __getattr__(self, nombre):
        return getattr(self._app._rec_texto, nombre)


class DetalleMixin:

    # ── Tipos ────────────────────────────────────────────────────────────────
    def _rec_defs_tipo(self, tipo: str) -> list:
        """Campos (etiqueta, clase) que define el tipo, sin mirar lo escrito."""
        if tipo == TIPO_IMPORTADO or tipo not in TIPOS_RECUADRO:
            return [tuple(d) for d in (self._rec_defs_imp or TIPOS_RECUADRO.get(TIPO_DEFECTO, []))]
        return [tuple(d) for d in TIPOS_RECUADRO.get(tipo, [])]

    def _rec_defs_actuales(self) -> list:
        """Campos del formulario tal como están ahora (los que haya en el cuadro)."""
        if hasattr(self, "_rec_texto"):
            defs = self._rec_det_leer()[0]
            fecha = [("Fecha", "linea")] if "Fecha" in self._rec_widgets else []
            return fecha + list(defs)
        return self._rec_defs_tipo(self._rec_tipo_valido())

    # ── Construcción ─────────────────────────────────────────────────────────
    def _rec_construir_campos(self, valores: dict, fecha_def="", defs=None):
        cf = self._rec_campos_frame
        for w in cf.winfo_children():
            w.destroy()
        self._rec_widgets = {}
        tipo = self._rec_tipo_valido()
        defs = [tuple(d) for d in (defs or self._rec_defs_tipo(tipo))]
        self._rec_det_libre = True       # el cuadro siempre es editable
        cf.grid_columnconfigure(1, weight=1)

        fila = 0
        if any(e == "Fecha" for e, _ in defs):
            tk.Label(cf, text="Fecha", bg=SURFACE, fg=INK, font=(FONT, SIZE_SMALL, "bold"),
                     anchor="ne", justify="right", width=20
                     ).grid(row=0, column=0, sticky="ne", padx=(0, 10), pady=(7, 0))
            ent = tk.Entry(cf)
            ent.insert(0, valores.get("Fecha", fecha_def))
            ent.grid(row=0, column=1, sticky="ew", pady=3, ipady=4)
            ent.bind("<KeyRelease>", lambda e: self._rec_preview_later())
            Boton(cf, "Calendario", lambda en=ent: self._rec_elegir_fecha(en),
                  "secondary", chico=True).grid(row=0, column=2, padx=(8, 0))
            self._rec_widgets["Fecha"] = (ent, "linea")
            fila = 1

        self._rec_det_defs = [d for d in defs if d[0] != "Fecha"]
        caja = tk.Text(cf, height=12, wrap="word", font=(FONT, SIZE_BASE), undo=True,
                       relief="solid", bd=1, padx=10, pady=8)
        caja.grid(row=fila, column=0, columnspan=3, sticky="ew", pady=(8, 0))
        caja.tag_configure("etq", font=(FONT, SIZE_BASE, "bold"))
        caja.bind("<<Modified>>", self._rec_det_modificado)
        caja.bind("<Map>", self._rec_det_ajustar)
        self._rec_texto = caja
        self._rec_det_ayuda = tk.StringVar(value=AYUDA)
        tk.Label(cf, textvariable=self._rec_det_ayuda, bg=SURFACE, fg=INK_SOFT,
                 font=(FONT, SIZE_SMALL), anchor="w", justify="left", wraplength=620
                 ).grid(row=fila + 1, column=0, columnspan=3, sticky="w", pady=(4, 0))

        self._rec_det_poner(self._rec_det_defs, valores)
        self._rec_det_inicial = caja.get("1.0", "end-1c")
        self._rec_det_orig = (list(self._rec_det_defs), dict(valores))
        for e, c in self._rec_det_defs:
            self._rec_widgets[e] = (_Campo(self, e, c), c)

    # ── Texto del cuadro ─────────────────────────────────────────────────────
    def _rec_det_clases(self) -> dict:
        """Clase por rótulo del formato en curso: así, reescribir una línea no
        cambia si el campo es «linea», «parrafo» o «lista»."""
        return clases_de(getattr(self, "_rec_det_defs", []))

    def _rec_det_poner(self, defs, campos):
        """Escribe `campos` en el cuadro (carga programática, sin disparar la vista previa)."""
        c = self._rec_texto
        texto = render(defs, campos)
        self._rec_det_ok = texto
        c.delete("1.0", "end")
        c.insert("1.0", texto)
        c.edit_reset()
        c.edit_modified(False)
        self._rec_det_estilo()
        self._rec_det_ajustar()

    def _rec_det_modificado(self, _e=None):
        c = self._rec_texto
        try:
            if not c.edit_modified():
                return
            c.edit_modified(False)
            texto = c.get("1.0", "end-1c")
            if texto == self._rec_det_ok:
                return
            self._rec_det_ok = texto
            self._rec_det_estilo()
            self._rec_det_ajustar()
            self._rec_preview_later()
        except tk.TclError:
            pass

    def _rec_det_estilo(self):
        c = self._rec_texto
        c.tag_remove("etq", "1.0", "end")
        for ini, fin in marcas(c.get("1.0", "end-1c")):
            c.tag_add("etq", f"1.0+{ini}c", f"1.0+{fin}c")

    def _rec_det_ajustar(self, _e=None):
        c = self._rec_texto
        try:
            lineas = c.get("1.0", "end-1c").count("\n") + 1
            if c.winfo_ismapped() and c.winfo_width() > 50:
                c.update_idletasks()
                n = c.count("1.0", "end", "displaylines")
                if n:
                    lineas = max(lineas, n[0])
            c.configure(height=max(8, min(26, lineas + 1)))
        except tk.TclError:
            pass

    def _rec_det_modo_libre(self):
        """El cuadro ya es libre; se mantiene por compatibilidad."""
        self._rec_det_libre = True
        self._rec_det_ayuda.set(AYUDA)
        self._rec_det_estilo()

    # ── Lectura ──────────────────────────────────────────────────────────────
    def _rec_det_leer(self):
        """(defs, campos) del cuadro, sin la fecha.

        No toca el tipo escrito en el desplegable: leer el cuadro (lo hace la vista
        previa en cada tecla) no debe rehacer el formulario a medio escribir."""
        texto = self._rec_texto.get("1.0", "end-1c")
        if texto == self._rec_det_inicial and self._rec_det_orig:
            defs, campos = self._rec_det_orig      # sin tocar: el formato del tipo, tal cual
            return [d for d in defs if d[0] != "Fecha"], dict(campos)
        return parse(texto, self._rec_det_clases())

    def _rec_valores_campos(self) -> dict:
        out = {}
        if "Fecha" in self._rec_widgets:
            out["Fecha"] = self._rec_widgets["Fecha"][0].get().strip()
        out.update({k: v.strip() for k, v in self._rec_det_leer()[1].items()})
        return out

    def _rec_det_campo(self, etiqueta, clase, valor):
        """Cambia el valor de un campo y reescribe el cuadro."""
        defs, campos = self._rec_det_leer()
        defs = list(defs)
        if all(e != etiqueta for e, _ in defs):
            defs.append((etiqueta, clase))
        if all(e != etiqueta for e, _ in self._rec_det_defs):
            self._rec_det_defs = list(self._rec_det_defs) + [(etiqueta, clase)]
        campos[etiqueta] = valor
        self._rec_det_poner(defs, campos)
        self._rec_preview_later()
