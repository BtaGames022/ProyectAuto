"""Texto del recuadro (columna derecha) como un solo cuadro, igual que en el Word.

El cuadro siempre es de **edición libre**: se puede escribir, cambiar o borrar
cualquier rótulo, también los que trae el tipo de procedimiento. Una línea
«Rótulo: texto» define un campo en negrita; borrar esa línea borra el campo.

El tipo de procedimiento solo aporta el **formato por defecto**: los rótulos con
que arranca el cuadro y la clase de cada uno («linea», «parrafo» o «lista»). Esa
clase se conserva aunque el usuario reescriba la línea, y el catálogo de tipos
nunca se modifica al editar un recuadro.

La fecha va aparte (campo con botón de calendario).
"""
import re

LINEA = ("FECHA", "LUGAR")
_ETQ = re.compile(r"^[ \t]*([A-ZÁÉÍÓÚÑ][^:\n]{1,59}?)[ \t]*:[ \t]*(.*)$")


def es_etiqueta(texto: str) -> bool:
    t = texto.strip()
    return 0 < len(t) <= 60 and len(t.split()) <= 7


_SUFIJO_DUP = re.compile(r"\s+\(\d+\)$")


def rotulo_visible(etq: str) -> str:
    return _SUFIJO_DUP.sub("", str(etq))


def clave_rotulo(etq: str) -> str:
    """Clave para comparar rótulos (sin el sufijo «(2)», sin mayúsculas ni espacios de más)."""
    return " ".join(rotulo_visible(etq).split()).lower()


def clases_de(defs) -> dict:
    """{clave de rótulo: clase} a partir de unos campos (el formato del tipo)."""
    return {clave_rotulo(e): c for e, c in (defs or [])}


def _bloque(etq: str, clase: str, valor) -> str:
    rot = rotulo_visible(etq)
    valor = str(valor or "").strip("\n")
    if clase == "lista":
        return f"{rot}:" + (f"\n{valor}" if valor else "")
    return f"{rot}: {valor}"


def render(defs, campos: dict) -> str:
    """Texto del cuadro: un bloque «Rótulo: valor» por campo, separados por una línea en blanco."""
    return "\n\n".join(_bloque(e, c, campos.get(e, "")) for e, c in defs)


def marcas(texto: str):
    """[(inicio, fin)] de los rótulos de las líneas «Rótulo: …» (para la negrita)."""
    out, off = [], 0
    for ln in texto.split("\n"):
        m = _ETQ.match(ln)
        if m and es_etiqueta(m.group(1)):
            ini = off + m.start(1)
            out.append((ini, off + ln.find(":", m.end(1)) + 1))
        off += len(ln) + 1
    return out


def parse(texto: str, clases=None):
    """(defs, campos) a partir del texto del cuadro.

    `clases` ({clave de rótulo: clase}) conserva el formato por defecto del tipo
    para sus rótulos; los rótulos nuevos se deducen de cómo están escritos."""
    clases = clases or {}
    defs, campos, actual, previo = [], {}, None, []
    for ln in texto.split("\n"):
        m = _ETQ.match(ln)
        if m and es_etiqueta(m.group(1)):
            base = " ".join(m.group(1).split())
            etq, k = base, 2
            while etq in campos:
                etq, k = f"{base} ({k})", k + 1
            resto = m.group(2).strip()
            clase = clases.get(clave_rotulo(base))
            if clase is None:
                clase = ("linea" if base.upper() in LINEA
                         else ("parrafo" if resto else "lista"))
            defs.append((etq, clase))
            campos[etq] = resto
            actual = etq
        elif actual is None:
            if ln.strip():
                previo.append(ln.strip())
        else:
            campos[actual] = campos[actual] + "\n" + ln
    campos = {k: v.strip() for k, v in campos.items()}
    if previo:                                    # texto sin rótulo al comienzo
        nombre = "Detalle"
        while nombre in campos:
            nombre += "*"
        defs.insert(0, (nombre, "parrafo"))
        campos[nombre] = "\n".join(previo)
    return defs, campos
