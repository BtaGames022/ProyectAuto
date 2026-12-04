"""Catálogos estructurales de las tablas del informe semanal."""
from comite_policial.config.settings import settings
from comite_policial.core.fechas import semana_str
from comite_policial.docio.semana import periodo_cerrado

ANO_ANT = settings.ano_ant
ANO_ACT = settings.ano_act
PERIODO = (periodo_cerrado(semana_str()) if settings.periodo.strip().lower() in ("", "auto")
           else settings.periodo)

TIPOS_ARMAS    = ["Armas de Fuego", "Armas Fogueo", "Aire Comprimido",
                  "Armas Hechizas", "Armas de Fantasía", "Réplicas de Armas"]
TIPOS_DROGAS_G = ["Cannabis Sativa (g.)", "Clorhidrato Cocaína (g.)",
                  "Cocaína Base (g.)", "Sintéticas (g.) (*)"]
NOTA_SINTETICA = "(*) Droga Sintética: Ketamina – Éxtasis"   # nota bajo la tabla de gramos
TIPOS_DROGAS_P =["Cannabis Sativa Plantas (unidad)", "Éxtasis (unidad)"]
BH_PREF        = ["BH Valparaíso", "BH Los Andes", "BH San Antonio"]
MODALIDADES    = ["Arma de Fuego", "Arma Cortante",
                  "Elemento Contundente", "Otras Modalidades"]
RESULTADOS     = ["Con Detenido PDI", "Esclarecido", "Identificado", "Investigación"]
HOMI_COMP_CATS = ["Homicidios", "Femicidios", "Parricidios", "Infanticidios"]
MIGR_UNITS     = ["POLINT VPO", "POLINT VMA", "POLINT LAD",
                  "POLINT SAN", "SEPI QTO", "SEPI IPA"]
VEH_ESTADO     = ["Incautado", "Recuperado"]
VEH_TIPOS      = ["Camión", "Motocicleta", "Tractocamión",
                  "Veh. Furgón", "Maquinaria", "Automóvil (Suv)"]
BRISEX_UNITS   = ["Brisex VPO", "Brisex SAN", "Brisex LAD"]
BANDAS_PREFS   = ["PROVPO", "PREVMA", "PROSAN", "PROLAD"]
DET_PREFS      = ["PREVMA", "PROLAD", "PROVPO", "PROSAN", "PRECOCEN", "JENACIBER"]


# ──────────────────────────────────────────────────────────────────────────────
# X. CONCURRENCIAS Y DILIGENCIAS RELEVANTES  (recuadros de 2 columnas)
# Cada tipo define los campos de la columna derecha, en orden:
#   (etiqueta, clase)   clase: "linea" = Etiqueta: valor (campos cortos, sin salto entre sí)
#                              "parrafo" = Etiqueta: texto corrido
#                              "lista" = Etiqueta: y debajo un ítem por línea
# ──────────────────────────────────────────────────────────────────────────────
_F, _L = ("Fecha", "linea"), ("Lugar", "linea")

TIPOS_RECUADRO = {
    "Otro (Formato Libre)": [
        _F, _L, ("Diligencias", "parrafo"), ("Resultados", "parrafo")],
    "Homicidios / Lesiones graves": [
        _F, _L, ("Detenidos", "parrafo"), ("Victima", "parrafo"),
        ("Hechos", "parrafo"), ("Diligencias", "parrafo"),
        ("Resultados", "parrafo")],
    "Delitos Sexuales": [
        _F, _L, ("Victima", "parrafo"), ("Detenidos", "parrafo"),
        ("Hechos", "parrafo"), ("Diligencias", "parrafo"),
        ("Resultados", "parrafo")],
    "Denuncia / Amenaza": [
        _F, _L, ("Hechos", "parrafo"), ("Diligencia", "parrafo"),
        ("Resultados", "parrafo")],
    "Concurrencia por Muerte / Suicidio": [
        _F, _L, ("Victima", "parrafo"), ("Hechos", "parrafo"),
        ("Diligencia", "parrafo"), ("Resultados", "parrafo")],
    "Fiscalización Migratoria": [
        _F, _L, ("Diligencia", "parrafo"), ("Resultados", "lista")],
    "Hallazgo / Recuperación de Vehículos": [
        _F, _L, ("Especies recuperadas", "lista"),
        ("Avaluó de las especies recuperadas", "lista"),
        ("Diligencia", "parrafo"), ("Resultados", "parrafo")],
    "Operativo con incautación de especies": [
        _F, _L, ("Detenidos", "parrafo"), ("Diligencias", "parrafo"),
        ("Especies incautadas", "lista"),
        ("Avaluó de las especies incautadas", "lista"),
        ("Resultados", "parrafo")],
    "Concurrencia Maltrato Animal": [
        _F, _L, ("Detenidos", "parrafo"), ("Hechos", "parrafo"),
        ("Diligencias", "parrafo"), ("Resultados", "parrafo")],
}

UNIDADES_RECUADRO = [
    # V Región Policial
    "LABORATORIO DE CRIMINALISTICA REGIONAL DE VALPARAISO",
    # Prefectura Provincial Valparaíso
    "BRIGADA DE INVESTIGACION DE DELITOS SEXUALES VALPARAISO",
    "BRIGADA INVESTIGADORA DE LAVADO DE ACTIVOS VALPARAISO",
    "BRIGADA DE INVESTIGACION CRIMINAL VALPARAISO",
    "BRIGADA DE ROBOS VALPARAISO",
    "BRIGADA INVESTIGADORA DE DELITOS PORTUARIOS VALPARAISO",
    "BRIGADA INVESTIGADORA DE DELITOS ECONOMICOS VALPARAISO",
    "BRIGADA INVESTIGADORA DE DELITOS CONTRA EL MEDIO AMBIENTE Y PATRIMONIO CULTURAL VALPARAISO",
    "BRIGADA DE HOMICIDIOS VALPARAISO",
    "BRIGADA ANTINARCOTICOS CONTRA EL CRIMEN ORGANIZADO VALPARAISO",
    "BRIGADA INVESTIGADORA DEL CIBERCRIMEN",
    "DEPARTAMENTO DE MIGRACIONES Y POLICIA INTERNACIONAL VALPARAISO",
    # Prefectura Viña del Mar
    "BRIGADA DE INVESTIGACION CRIMINAL VIÑA DEL MAR",
    "BRIGADA DE INVESTIGACION CRIMINAL VILLA ALEMANA",
    "BRIGADA DE INVESTIGACION CRIMINAL QUILPUE",
    "BRIGADA DE INVESTIGACION CRIMINAL LIMACHE",
    "BRIGADA DE INVESTIGACION CRIMINAL QUILLOTA",
    "BRIGADA DE INVESTIGACION CRIMINAL CALERA",
    "BRIGADA ANTINARCOTICOS CONTRA EL CRIMEN ORGANIZADO CALERA",
    "BRIGADA DE INVESTIGACION CRIMINAL QUINTERO",
    "BRIGADA DE ROBOS CON-CON",
    "DEPARTAMENTO DE MIGRACIONES Y POLICIA INTERNACIONAL VIÑA DEL MAR",
    # Prefectura Provincial San Antonio
    "BRIGADA DE INVESTIGACION DE DELITOS SEXUALES SAN ANTONIO",
    "BRIGADA INVESTIGADORA DE DELITOS ECONOMICOS SAN ANTONIO",
    "BRIGADA DE HOMICIDIOS SAN ANTONIO",
    "BRIGADA DE ROBOS SAN ANTONIO",
    "BRIGADA DE INVESTIGACION CRIMINAL SAN ANTONIO",
    "BRIGADA ANTINARCOTICOS CONTRA EL CRIMEN ORGANIZADO SAN ANTONIO",
    "DEPARTAMENTO DE MIGRACIONES Y POLICIA INTERNACIONAL SAN ANTONIO",
    # Prefectura Provincial Los Andes
    "BRIGADA DE INVESTIGACION DE DELITOS SEXUALES LOS ANDES",
    "BRIGADA INVESTIGADORA DE DELITOS ECONOMICOS LOS ANDES",
    "BRIGADA DE HOMICIDIOS LOS ANDES",
    "BRIGADA DE ROBOS LOS ANDES",
    "BRIGADA DE INVESTIGACION CRIMINAL LOS ANDES",
    "BRIGADA DE INVESTIGACION CRIMINAL SAN FELIPE",
    "BRIGADA DE INVESTIGACION CRIMINAL LA LIGUA",
    "BRIGADA DE INVESTIGACION CRIMINAL COSTA NORTE",
    "BRIGADA ANTINARCOTICOS CONTRA EL CRIMEN ORGANIZADO LOS ANDES",
    "DEPARTAMENTO DE MIGRACIONES Y POLICIA INTERNACIONAL LOS ANDES",
    # Prefectura Provincial Isla de Pascua
    "BRIGADA DE INVESTIGACION CRIMINAL ISLA DE PASCUA",
    "DEPARTAMENTO DE MIGRACIONES Y POLICIA INTERNACIONAL ISLA DE PASCUA",
]

GRUPOS_RECUADRO = ["", "Grupo MT-0"]
