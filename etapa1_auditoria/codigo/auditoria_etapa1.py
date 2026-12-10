# -*- coding: utf-8 -*-
"""
Etapa 1 - Auditoría y diagnóstico preliminar de la base
"Conductas de autocuidado de salud de las mujeres runners..."

Este script es reproducible: lee la base ORIGINAL (sin modificarla) y genera
  1) una copia de trabajo en Excel con columnas agregadas (nunca se pisan las originales),
  2) el registro de transformaciones,
  3) las tablas de verificación de los análisis anteriores.

Uso:
    python auditoria_etapa1.py "<ruta a Encuesta (respuestas) (1).xlsx>" "<carpeta de salida>"

Requiere: pandas, openpyxl, scipy.
Criterio general: NO se eliminan filas, NO se imputan valores y NO se redefinen
variables. Las decisiones que requieren criterio del equipo quedan marcadas como
"pendiente" en la hoja Pendientes.
"""
import sys, os, re, json
import numpy as np
import pandas as pd
from scipy import stats

RUTA = sys.argv[1] if len(sys.argv) > 1 else "Encuesta (respuestas) (1).xlsx"
SALIDA = sys.argv[2] if len(sys.argv) > 2 else "."
os.makedirs(SALIDA, exist_ok=True)

orig = pd.read_excel(RUTA)
N_ORIG = len(orig)
COLS_ORIG = list(orig.columns)

# ---------------------------------------------------------------------------
# 1. Nombres cortos (solo para trabajar; el nombre original queda en el diccionario)
# ---------------------------------------------------------------------------
CORTOS = [
    "marca_temporal",
    "F_edad_v1", "F_fin_v1", "F_tipo_v1", "F_dist_v1", "F_km_v1",
    "F_antiguedad",
    "estado_civil", "nivel_educativo", "ocupacion", "residencia", "ingresos",
    "P01_tabaco", "P01_ex_tabaquista", "P01_alcohol_frecuente", "P01_alcohol_ocasional",
    "P01_hta", "P01_diabetes_ir", "P01_coronaria", "P01_cerebrovascular", "P01_dislipemia",
    "imc", "apto_fisico",
    "P02_planifica", "P03_dist_habitual", "P04_modalidad", "P05_tecnologias",
    "P06_entren_progresivo", "P07_entren_integral", "P08_otro_deporte", "P09_motivaciones",
    "P10_acompanamiento", "P11_prof_acomp", "P12_seguridad",
    "P13_kinesiologo", "P13_psicologo", "P13_nutricionista", "P13_psiquiatria",
    "P13_medico", "P13_prof_ef", "P13_otro", "P13_ninguno",
    "P14_lesion", "P15_modifico", "P16_medidas", "P17_medidas_cuales",
    "P18_fuente_info", "P19_trabaja_con", "P20_salud_mental", "P21_con_quien",
    "P22_motivo_psico", "P23_medicacion",
    "P24_hidratacion", "P24_alimentacion", "P24_suplementos",
    "P25_suplementos_cuales", "P26_indicado_por", "P27_estrategias_texto",
    "F_edad_v23", "F_fin_v23", "F_tipo_v23", "F_dist_v23", "F_km_v23",
    "puntuacion_forms", "columna_vacia",
]
assert len(CORTOS) == len(COLS_ORIG), "La base cambió de estructura"
d = orig.copy()
d.columns = CORTOS
d.insert(0, "ID", [f"R{i+2:04d}" for i in range(len(d))])  # ID = fila de Excel original

registro = []  # registro de transformaciones
def log(paso, variable, accion, casos, tipo, justificacion):
    registro.append(dict(paso=len(registro) + 1, etapa=paso, variable=variable, accion=accion,
                         casos_afectados=int(casos), tipo=tipo, justificacion=justificacion))

log("Identificación", "ID", "Se agrega un identificador R#### igual al número de fila del Excel original", len(d),
    "Objetiva", "Permite rastrear cada registro hasta la base original sin usar datos personales.")

def norm(s):
    if pd.isna(s):
        return np.nan
    s = str(s).strip()
    return s if s != "" else np.nan

# ---------------------------------------------------------------------------
# 2. Versión del formulario (el formulario cambió durante la recolección)
# ---------------------------------------------------------------------------
V2_EDADES = {"25 a 33 años", "34 a 41 años", "42 a 50 años"}
def version(r):
    if pd.notna(r.F_edad_v1):
        return "V1 (27/05-09/06)"
    if r.F_edad_v23 in V2_EDADES:
        return "V2 (11/06-18/06)"
    if pd.notna(r.F_edad_v23):
        return "V3 (19/06-01/10)"
    return "Sin dato"
d["version_form"] = d.apply(version, axis=1)
log("Estructura", "version_form", "Se identifica la versión del formulario según las categorías de respuesta del filtro",
    len(d), "Objetiva",
    "El filtro inicial cambió de categorías dos veces (edad, finalidad, tipo de carrera); "
    "las respuestas de cada versión quedaron en columnas distintas.")

# ---------------------------------------------------------------------------
# 3. Unificación de las preguntas de filtro (se crean columnas nuevas)
# ---------------------------------------------------------------------------
MAP_TIPO = {"Carreras trail": "Carreras de trail", "Carreras trial": "Carreras de trail"}
MAP_DIST = {"15km a 21 km": "15km a 21km", "5km a 15 km": "5km a 15km"}
MAP_FIN = {"Si, entreno pensando en anotarme en competencias": "Compite (entrena para carreras)",
           "Entreno para participar en carreras": "Compite (entrena para carreras)",
           "No, entreno running pero no me anoto a competencias": "No compite",
           "Entreno pero no participo en carreras": "No compite"}
d["U_edad"] = d.F_edad_v1.fillna(d.F_edad_v23).map(norm)
d["U_fin"] = d.F_fin_v1.fillna(d.F_fin_v23).map(norm).replace(MAP_FIN)
d["U_tipo"] = d.F_tipo_v1.fillna(d.F_tipo_v23).map(norm)
n = d.U_tipo.isin(MAP_TIPO).sum(); d["U_tipo"] = d.U_tipo.replace(MAP_TIPO)
log("Unificación", "U_tipo", "Se unifican 'Carreras trail'/'Carreras trial' como 'Carreras de trail'", n, "Objetiva",
    "Diferencias de escritura entre versiones del formulario para la misma opción.")
d["U_dist_rango"] = d.F_dist_v1.fillna(d.F_dist_v23).map(norm)
n = d.U_dist_rango.isin(MAP_DIST).sum(); d["U_dist_rango"] = d.U_dist_rango.replace(MAP_DIST)
log("Unificación", "U_dist_rango", "Se unifican '15km a 21 km' y '5km a 15 km' (espacio sobrante)", n, "Objetiva",
    "Misma categoría escrita de dos formas.")
d["U_km_semana"] = d.F_km_v1.fillna(d.F_km_v23).map(norm)
d["U_antiguedad"] = d.F_antiguedad.map(norm)
log("Unificación", "U_edad, U_fin, U_tipo, U_dist_rango, U_km_semana",
    "Se combinan en una sola columna las preguntas de filtro de V1 y V2/V3 (columnas originales intactas)",
    d.U_edad.notna().sum(), "Objetiva",
    "Cada participante respondió solo una de las dos versiones; no hay superposición (verificado).")
assert not (d.F_edad_v1.notna() & d.F_edad_v23.notna()).any()

d["completo_seccion_principal"] = d.P03_dist_habitual.notna()

# ---------------------------------------------------------------------------
# 4. Criterios de inclusión/exclusión del protocolo (marcas, no eliminación)
# ---------------------------------------------------------------------------
EDAD_OK = {"25 a 33 años", "34 a 41 años", "42 a 50 años", "25 a 50 años", "25 a 34 años", "35 a 44 años"}
EDAD_INDET = {"45 a 54 años"}           # parte del rango (51-54) queda fuera de 25-50
EDAD_FUERA = {"55 a 60 años", "51 años en adelante", "18 a 25 años"}
def crit_edad(v):
    if v in EDAD_OK: return "Cumple"
    if v in EDAD_INDET: return "No verificable (45-54)"
    if v in EDAD_FUERA: return "No cumple"
    return "Sin dato"
d["C_edad"] = d.U_edad.map(crit_edad)
# 18 a 25: incluye 25 años pero la mayor parte queda fuera; se marca como no cumple con nota en Pendientes
d["C_compite"] = np.where(d.U_fin.eq("Compite (entrena para carreras)"), "Cumple",
                          np.where(d.U_fin.isna(), "Sin dato", "No cumple"))
d["C_calle"] = d.U_tipo.map(lambda v: "Cumple" if v == "Carreras de calle" else
                            ("No cumple (solo trail)" if v == "Carreras de trail" else
                             ("Revisar (calle y trail)" if v == "Ambas" else
                              ("Sin dato" if pd.isna(v) else "No cumple"))))
d["C_distancia"] = d.U_dist_rango.map(lambda v: "Cumple" if v in ("5km a 15km", "15km a 21km") else
                                      ("Sin dato" if pd.isna(v) else "No cumple"))
d["C_km_semana"] = d.U_km_semana.map(lambda v: "Cumple" if v in ("12km a 25km semanales", "25km a 40km semanales") else
                                     ("Sin dato" if pd.isna(v) else "No cumple"))
ANT_OK = {"Entre 1 a 5 años", "Más de 5 años", "Entre 6 meses a 1 año", "Hace más de un año", "Entre 6 meses y un año"}
d["C_antiguedad"] = d.U_antiguedad.map(lambda v: "Cumple" if v in ANT_OK else ("Sin dato" if pd.isna(v) else "No cumple"))
d["C_nacionalidad"] = "No verificable (no se preguntó)"

# Muestra usada en análisis anteriores (205): V3 + sección principal completa
d["M205_analisis_previo"] = d.version_form.str.startswith("V3") & d.completo_seccion_principal
crit_cols = ["C_compite", "C_calle", "C_distancia", "C_km_semana", "C_antiguedad"]
d["cumple_filtros_excepto_edad"] = d[crit_cols].eq("Cumple").all(axis=1)
d["M_candidatas_excluidas"] = (~d.M205_analisis_previo) & d.completo_seccion_principal & d.cumple_filtros_excepto_edad
log("Criterios", "C_* y M205_analisis_previo",
    "Se marcan los criterios de inclusión de cada registro y la muestra de 205 usada antes", len(d), "Objetiva",
    "Permite ver qué criterio cumple o no cada participante sin eliminar a nadie.")

# ---------------------------------------------------------------------------
# 5. Normalizaciones menores de texto (columnas U_ nuevas; original intacto)
# ---------------------------------------------------------------------------
def sino(v):
    v = norm(v)
    if pd.isna(v): return np.nan
    t = v.upper().replace("Í", "I")
    if t == "SI": return "Sí"
    if t == "NO": return "No"
    return v  # p. ej. 'Sí, No' queda tal cual para revisión
SINO = ["apto_fisico", "P06_entren_progresivo", "P07_entren_integral", "P08_otro_deporte", "P10_acompanamiento",
        "P12_seguridad", "P14_lesion", "P16_medidas", "P20_salud_mental", "P23_medicacion",
        "P24_hidratacion", "P24_alimentacion", "P24_suplementos"] + [c for c in d.columns if c.startswith("P01_")]
cambiados = 0
for c in SINO:
    nuevo = d[c].map(sino)
    cambiados += int(((nuevo != d[c]) & d[c].notna()).sum())
    d["U_" + c] = nuevo
log("Normalización", "U_ (preguntas Sí/No)", "Se uniforma 'Si'/'SÍ'/'Sí' como 'Sí'", cambiados, "Objetiva",
    "Diferencia solo de tilde/mayúsculas; no cambia el significado.")

# Preguntas que no correspondía responder (falta de salto lógico en el formulario).
# Se crea una columna nueva con "No corresponde"; la respuesta original queda intacta.
d["U_P15_modifico"] = d.P15_modifico.map(norm)
m15 = d.U_P14_lesion.eq("No") & d.U_P15_modifico.notna()
d.loc[m15, "U_P15_modifico"] = "No corresponde (sin lesión en P14)"
d.loc[d.U_P14_lesion.eq("No") & d.U_P15_modifico.isna(), "U_P15_modifico"] = "No corresponde (sin lesión en P14)"
log("No corresponde", "U_P15_modifico", "Si P14 = 'No' (sin lesión), P15 se marca 'No corresponde'", int(m15.sum()), "Objetiva",
    "El formulario no tenía salto lógico: quien no tuvo lesión igual respondió si 'esa lesión' modificó su actividad. "
    "Esas respuestas no describen una lesión real.")
d["U_P12_seguridad"] = d.U_P12_seguridad.where(~d.U_P10_acompanamiento.eq("No"), "No corresponde (sin acompañamiento en P10)")
m12 = d.U_P10_acompanamiento.eq("No") & d.P12_seguridad.notna()
log("No corresponde", "U_P12_seguridad", "Si P10 = 'No', P12 se marca 'No corresponde'", int(m12.sum()), "Objetiva",
    "P12 pregunta por el resultado de consultas con 'estos profesionales'; sin acompañamiento no corresponde.")

MAP_P26 = {"Entrenador": "Entrenador/a", "Running Team": "Compañeros del Running Team"}
p26 = d.P26_indicado_por.map(norm)
n = p26.isin(MAP_P26).sum()
d["U_P26_indicado_por"] = p26.replace(MAP_P26)
log("Normalización", "U_P26_indicado_por", "'Entrenador'→'Entrenador/a'; 'Running Team'→'Compañeros del Running Team'",
    n, "Objetiva (verificar)", "Texto libre en 'Otro' que coincide con una opción existente. Las demás respuestas "
    "libres (p. ej. 'MEDICO, PROFESOR', 'Traumatólogo - Nutricionista') quedan sin recodificar: pendiente.")

# ---------------------------------------------------------------------------
# 6. Preguntas de selección múltiple -> columnas 0/1
#    NA = la participante no respondió la pregunta (no se asume 0)
# ---------------------------------------------------------------------------
MULTI = {
    "P05_tecnologias": {"redes": "Redes (TikTok, Instagram, Facebook, etc.)",
                        "app": "App que registra tu entrenamiento (Ej: Strava, AdidasRunning, Nike Run Club)",
                        "smartwatch": "SmartWatch (ej: Garmin o similar)", "ia": "IA (ChatGPT, Gemini, etc.)",
                        "ninguna": "Ninguna de las anteriores"},
    "P09_motivaciones": {"indicacion_medica": "Indicación médica", "disfrute": "Disfrute",
                         "competitivos": ["Objetivos competitivos", "Objetivos Competitivos"],
                         "estetica": ["Estética", "Estetica"], "peso": "Disminución de peso",
                         "socializacion": "Socialización", "moda": "Por moda",
                         "autosuperacion": "Por autosuperación y empoderamiento"},
    "P11_prof_acomp": {"kinesiologo": "Kinesiólogo", "psicologo": "Psicólogo", "nutricionista": "Nutricionista",
                       "psiquiatra": "Psiquiatra", "medico": "Médico deportólogo/traumatólogo/clínico",
                       "prof_ef": "Profesor de Educación Física especialista en running", "otros": "Otros"},
    "P17_medidas_cuales": {"entrada_calor": "Entrada en calor", "fortalecimiento": "Fortalecimiento",
                           "elongacion": "Elongación", "calzado": "Calzado", "alimentacion": "Alimentación",
                           "salud_mental": "Cuidado de la salud mental", "descanso": "Descanso planificado"},
    "P18_fuente_info": {"medico": "Médico", "kinesiologo": "Kinesiólogo", "psicologo": "Psicólogo",
                        "nutricionista": "Nutricionista", "prof_ef": "Profesor de educación física",
                        "coach": "Coach", "running_team": "Running team", "internet": "Páginas de internet",
                        "chatgpt": "Chat GPT"},
    "P19_trabaja_con": {"kinesiologo": "Kinesiólogo", "psicologo": "Psicólogo", "nutricionista": "Nutricionista",
                        "psiquiatra": "Psiquiatra", "medico": "Médico deportólogo/traumatólogo/clínico",
                        "prof_ef": "Profesor de Educación Física especialista en running", "otro": "Otro",
                        "ninguno": "Ninguno"},
    "P21_con_quien": {"psicologo_clinico": "Psicológo", "psicologo_deporte": "Psicólogo especializado en deporte",
                      "coach_mental": "Coach mental/Mentoría", "entrenador": "Entrenador"},
    "P22_motivo_psico": {"prevencion": "Prevención", "ansiedad": "Ansiedad pre competitiva",
                         "objetivo_carrera": "Objetivo específico de la carrera", "lesiones": "Lesiones",
                         "recursos": "Aprendizaje de recursos psicológicos para optimizar el rendimiento",
                         "otros": "Otros motivos"},
    "P25_suplementos_cuales": {"sodio": "Cápsulas de sodio/electrolitos", "proteina": "Proteína",
                               "creatina": "Creatina", "cafeina": "Cafeína", "geles": "Geles deportivos",
                               "vitaminas": "Vitaminas", "minerales": "Minerales"},
}
def expandir(col, opciones):
    out = {k: [] for k in opciones}; libre = []
    for v in d[col]:
        if pd.isna(v) or str(v).strip() == "":
            for k in opciones: out[k].append(np.nan)
            libre.append(np.nan); continue
        resto = str(v)
        # se buscan primero las opciones más largas (algunas contienen comas)
        pares = sorted([(k, o) for k, os_ in opciones.items() for o in (os_ if isinstance(os_, list) else [os_])],
                       key=lambda x: -len(x[1]))
        marc = {k: 0 for k in opciones}
        for k, o in pares:
            patron = r"(^|,\s*)" + re.escape(o) + r"(?=\s*(,|$))"
            if re.search(patron, resto):
                marc[k] = 1
                resto = re.sub(patron, ",", resto, count=1)
        for k in opciones: out[k].append(marc[k])
        resto = re.sub(r"^[\s,]+|[\s,]+$", "", re.sub(r"(,\s*)+", ", ", resto))
        libre.append(resto if resto else np.nan)
    for k in opciones:
        d[f"{col.split('_')[0]}_{k}"] = out[k]
    d[f"{col.split('_')[0]}_texto_libre"] = libre
    return sum(1 for x in libre if isinstance(x, str))
for col, ops in MULTI.items():
    nl = expandir(col, ops)
    log("Selección múltiple", col, f"Se separa en columnas 0/1 ({len(ops)} opciones) y se aparta el texto libre "
        f"('Otros') en {col.split('_')[0]}_texto_libre", d[col].notna().sum(), "Objetiva",
        f"Google Forms guarda todas las opciones marcadas en una celda. Vacío = no respondió (no se asume 0). "
        f"Registros con texto libre: {nl} (sin recodificar, pendiente).")

# P13 (grilla): una columna 0/1 de prevención y otra de rehabilitación por profesional
P13 = ["kinesiologo", "psicologo", "nutricionista", "psiquiatria", "medico", "prof_ef", "otro", "ninguno"]
for p in P13:
    s = d[f"P13_{p}"].fillna("")
    d[f"P13_{p}_prev"] = s.str.contains("Prevención").astype(int)
    d[f"P13_{p}_rehab"] = s.str.contains("Rehabilitación").astype(int)
d["P13_respondio_algo"] = d[[f"P13_{p}" for p in P13]].notna().any(axis=1)
for p in P13:
    for k in ("prev", "rehab"):
        d.loc[~d.P13_respondio_algo, f"P13_{p}_{k}"] = np.nan
log("Selección múltiple", "P13 (grilla)", "Se crean columnas 0/1 de prevención y de rehabilitación por profesional",
    d.P13_respondio_algo.sum(), "Objetiva",
    "Una misma fila de la grilla puede tener ambas marcas. Si la participante no marcó nada en toda la grilla queda vacío.")

# ---------------------------------------------------------------------------
# 7. Controles de consistencia (marcas para revisión; no se corrige nada)
# ---------------------------------------------------------------------------
M = d.M205_analisis_previo
def has(c): return d[c].notna()
checks = {
    "I01_P10no_con_P11": (d.U_P10_acompanamiento.eq("No") & has("P11_prof_acomp"),
        "Dice no tener acompañamiento (P10) pero indica profesionales (P11)"),
    "I02_P10si_sin_P11": (d.U_P10_acompanamiento.eq("Sí") & ~has("P11_prof_acomp"),
        "Dice tener acompañamiento (P10) pero no indica cuáles (P11)"),
    "I03_P10no_con_P12": (d.U_P10_acompanamiento.eq("No") & has("P12_seguridad"),
        "Responde P12 (resultado de las consultas) sin tener acompañamiento"),
    "I04_P14_si_y_no": (d.P14_lesion.eq("Sí, No"), "Marcó 'Sí' y 'No' a la vez en lesión (P14)"),
    "I05_P14no_con_P15": (d.U_P14_lesion.eq("No") & has("P15_modifico"),
        "Dice no haber tenido lesión (P14) pero responde si la lesión modificó su actividad (P15)"),
    "I06_P14si_sin_P15": (d.U_P14_lesion.eq("Sí") & ~has("P15_modifico"), "Tuvo lesión pero no responde P15"),
    "I07_P16no_con_P17": (d.U_P16_medidas.eq("No") & has("P17_medidas_cuales"),
        "Dice no tomar medidas preventivas (P16) pero indica cuáles (P17)"),
    "I08_P16si_sin_P17": (d.U_P16_medidas.eq("Sí") & ~has("P17_medidas_cuales"),
        "Dice tomar medidas preventivas (P16) pero no indica cuáles (P17)"),
    "I09_P20no_con_P21": (d.U_P20_salud_mental.eq("No") & has("P21_con_quien"),
        "Dice no trabajar su salud mental (P20) pero indica con quién (P21)"),
    "I10_P20no_con_P22": (d.U_P20_salud_mental.eq("No") & has("P22_motivo_psico"),
        "Dice no trabajar su salud mental (P20) pero indica motivo de consulta psicológica (P22)"),
    "I11_P20si_sin_P21": (d.U_P20_salud_mental.eq("Sí") & ~has("P21_con_quien"),
        "Trabaja su salud mental pero no indica con quién (P21)"),
    "I12_P24supl_no_con_P25": (d.U_P24_suplementos.eq("No") & has("P25_suplementos_cuales"),
        "No planifica suplementos (P24) pero indica cuáles consume (P25)"),
    "I13_P24supl_no_con_P26": (d.U_P24_suplementos.eq("No") & has("P26_indicado_por"),
        "No planifica suplementos (P24) pero indica quién se los indicó (P26)"),
    "I14_sin_entrenador_con_P06_P07": (d.P04_modalidad.eq("Solo, sin entrenador") &
        (has("P06_entren_progresivo") | has("P07_entren_integral")),
        "Entrena sola sin entrenador (P04) pero evalúa a su entrenador (P06/P07)"),
    "I15_P13_ninguno_y_profesional": (d.P13_ninguno.notna() &
        d[[f"P13_{p}" for p in P13 if p not in ("ninguno",)]].notna().any(axis=1),
        "En P13 marca 'Ninguno' y también algún profesional"),
    "I16_P13_ninguno_marcado": (d.P13_ninguno.notna(),
        "Marcó prevención/rehabilitación en la fila 'Ninguno' de P13 (respuesta ambigua por diseño de la grilla)"),
    "I17_P19_ninguno_y_profesional": (d.P19_ninguno.eq(1) &
        d[[f"P19_{p}" for p in ["kinesiologo", "psicologo", "nutricionista", "psiquiatra", "medico", "prof_ef", "otro"]]].eq(1).any(axis=1),
        "En P19 marca 'Ninguno' y también algún profesional"),
    "I18_P05_ninguna_y_otra": (d.P05_ninguna.eq(1) & d[["P05_redes", "P05_app", "P05_smartwatch", "P05_ia"]].eq(1).any(axis=1),
        "En P05 marca 'Ninguna de las anteriores' y también otra opción"),
    "I19_P10si_P19ninguno": (d.U_P10_acompanamiento.eq("Sí") & d.P19_ninguno.eq(1),
        "Dice tener acompañamiento (P10) pero en P19 dice no trabajar con ningún profesional"),
    "I20_P10no_P19profesional": (d.U_P10_acompanamiento.eq("No") &
        d[[f"P19_{p}" for p in ["kinesiologo", "psicologo", "nutricionista", "psiquiatra", "medico"]]].eq(1).any(axis=1),
        "Dice no tener acompañamiento (P10) pero en P19 indica trabajar con un profesional de la salud"),
    "I21_P01_alcohol_si_y_no": (d.P01_alcohol_ocasional.eq("SÍ, No"), "Marcó 'Sí' y 'No' en consumo ocasional de alcohol"),
    "I22_P24_alim_vacia": (d.completo_seccion_principal & ~has("P24_alimentacion"), "P24 alimentación sin responder"),
    "I23_P13_vacia": (d.completo_seccion_principal & ~d.P13_respondio_algo, "No marcó nada en toda la grilla P13"),
    "I24_P18_vacia": (d.completo_seccion_principal & ~has("P18_fuente_info"), "No respondió P18 (fuentes de información)"),
}
for k, (mask, _) in checks.items():
    d[k] = mask.astype(int)
d["n_inconsistencias"] = d[[k for k in checks if k not in ("I22_P24_alim_vacia", "I23_P13_vacia", "I24_P18_vacia", "I16_P13_ninguno_marcado")]].sum(axis=1)
log("Consistencia", "I01...I24", "Se agregan marcas 0/1 de posibles inconsistencias lógicas entre preguntas",
    int((d.n_inconsistencias > 0).sum()), "Marca (sin corrección)",
    "Las inconsistencias no se corrigen: se dejan visibles para que el equipo decida cómo tratarlas.")

# Duplicados exactos (todas las respuestas iguales, sin contar fecha/hora ni la columna de puntaje de Forms)
resp_cols = [c for c in CORTOS if c not in ("marca_temporal", "puntuacion_forms", "columna_vacia")]
dup_all = d.duplicated(subset=resp_cols, keep=False)
dup_main = d.completo_seccion_principal & d.duplicated(subset=resp_cols, keep=False)
d["posible_duplicado"] = dup_main.astype(int)

# ---------------------------------------------------------------------------
# 8. Indicadores auxiliares (SOLO para verificar análisis anteriores; no son el índice definitivo)
# ---------------------------------------------------------------------------
P17K = ["entrada_calor", "fortalecimiento", "elongacion", "calzado", "alimentacion", "salud_mental", "descanso"]
d["aux_P17_n_medidas"] = d[[f"P17_{k}" for k in P17K]].sum(axis=1, min_count=1)
d.loc[d.U_P16_medidas.eq("No"), "aux_P17_n_medidas"] = 0   # no toma medidas -> 0 medidas
d["aux_dist_km"] = d.P03_dist_habitual.str.replace("km", "").astype(float)

# ---------------------------------------------------------------------------
# 9. Resúmenes
# ---------------------------------------------------------------------------
res = {}
res["n_registros"] = N_ORIG
res["filas_vacias"] = int(orig.drop(columns=[COLS_ORIG[0]]).isna().all(axis=1).sum())
res["por_version"] = d.version_form.value_counts().to_dict()
res["seccion_principal_por_version"] = d[d.completo_seccion_principal].version_form.value_counts().to_dict()
res["duplicados_exactos_todos"] = int(dup_all.sum())
res["duplicados_exactos_seccion_principal"] = int(dup_main.sum())
res["M205"] = int(M.sum())
res["candidatas_excluidas"] = d[d.M_candidatas_excluidas][["ID", "version_form", "U_edad", "C_edad"]].to_dict("records")
res["edad_en_205"] = d[M].U_edad.value_counts().to_dict()
res["C_edad_en_205"] = d[M].C_edad.value_counts().to_dict()
res["residencia_en_205"] = d[M].residencia.value_counts(dropna=False).to_dict()
res["inconsistencias_205"] = {k: int(d.loc[M, k].sum()) for k in checks}
res["inconsistencias_228"] = {k: int(d.loc[d.completo_seccion_principal, k].sum()) for k in checks}
res["n_con_alguna_inconsistencia_205"] = int((d.loc[M, "n_inconsistencias"] > 0).sum())
falt = {}
for c in CORTOS[1:63]:
    falt[c] = int(d.loc[M, c].isna().sum())
res["faltantes_205"] = falt

# Flujo de la muestra (versión V3, que define los 205)
v3 = d.version_form.str.startswith("V3")
flujo = []
x = d[v3]
flujo.append(("Respuestas registradas en V3 (desde 19/06)", len(x)))
x1 = x[x.C_compite == "Cumple"]; flujo.append(("…entrenan para competir", len(x1)))
x2 = x1[x1.C_calle == "Cumple"]; flujo.append(("…carreras de calle (no solo trail)", len(x2)))
x3 = x2[x2.C_distancia == "Cumple"]; flujo.append(("…distancias 5-21 km (no 'Mayor a 21km')", len(x3)))
x4 = x3[x3.C_km_semana == "Cumple"]; flujo.append(("…12-40 km semanales", len(x4)))
x5 = x4[x4.C_antiguedad == "Cumple"]; flujo.append(("…6 meses o más corriendo", len(x5)))
x6 = x5[x5.completo_seccion_principal]; flujo.append(("…completaron la sección principal (= 205)", len(x6)))
x7 = x6[x6.C_edad == "Cumple"]; flujo.append(("…edad verificablemente dentro de 25-50 años", len(x7)))
res["flujo_V3"] = flujo
flujo_all = []
for ver in sorted(d.version_form.unique()):
    y = d[d.version_form == ver]
    flujo_all.append(dict(version=ver, registros=len(y), seccion_principal=int(y.completo_seccion_principal.sum()),
                          cumplen_filtros_y_completaron=int((y.completo_seccion_principal & y.cumple_filtros_excepto_edad).sum())))
res["flujo_por_version"] = flujo_all

# ---------------------------------------------------------------------------
# 10. Verificación de análisis anteriores (sobre los 205)
# ---------------------------------------------------------------------------
w = d[M].copy()
ver = []
def add(doc, resultado, informado, recalculado, coincide, comentario=""):
    ver.append(dict(documento=doc, resultado=resultado, valor_informado=informado,
                    valor_recalculado=recalculado, coincide=coincide, comentario=comentario))
def holm(ps):
    ps = np.asarray(ps, float); o = np.argsort(ps); m = len(ps); adj = np.empty(m); run = 0
    for i, j in enumerate(o):
        run = max(run, (m - i) * ps[j]); adj[j] = min(1, run)
    return adj

# Puntaje 0-11 (réplica del análisis anterior). Para replicar sus cifras hay que asumir que,
# si P16 = 'No', las medidas marcadas en P17 NO se cuentan (3 casos). Esa regla no estaba documentada.
w["p17_contable"] = w[[f"P17_{k}" for k in P17K]].sum(axis=1) * (~w.U_P16_medidas.eq("No")).astype(int)
w["s11"] = (w["p17_contable"] + w.U_apto_fisico.eq("Sí").astype(int)
            + w.P02_planifica.eq("Regularmente").astype(int) + w.U_P24_hidratacion.eq("Sí").astype(int)
            + w.U_P24_alimentacion.eq("Sí").astype(int))
falta_p17 = w.U_P16_medidas.eq("Sí") & w.P17_medidas_cuales.isna()
w.loc[falta_p17, "s11"] = np.nan
res["P16si_sin_P17_en_205"] = int(falta_p17.sum())
g = w.groupby("P03_dist_habitual")
tab = pd.DataFrame({"n": g.size(), "n_puntaje": g.s11.count(), "media_s11": g.s11.mean().round(2),
                    "acomp_si": g.U_P10_acompanamiento.apply(lambda s: (s == "Sí").sum())})
res["tabla_s11"] = tab.to_dict()
ok = w.s11.notna()
rho, p = stats.spearmanr(w.loc[ok, "aux_dist_km"], w.loc[ok, "s11"])
add("Análisis IA (1)", "Puntaje 0-11: medias 5/10/15/21 km", "7,95 / 8,13 / 8,54 / 8,83",
    " / ".join(f"{tab.loc[k,'media_s11']:.2f}".replace(".", ",") for k in ["5km", "10km", "15km", "21km"]),
    "Sí" if np.allclose(tab.loc[["5km","10km","15km","21km"],"media_s11"].values,[7.95,8.13,8.54,8.83],atol=0.006) else "No",
    f"Coincide solo si se anulan las medidas de P17 en las 3 participantes que respondieron 'No' en P16 "
    f"(regla no documentada). Queda excluida {int(falta_p17.sum())} participante (P16 'Sí' sin P17).")
add("Análisis IA (1)", "Spearman puntaje 0-11 vs distancia habitual", "ρ = 0,14; p = 0,041", f"ρ = {rho:.3f}; p = {p:.3f}",
    "Sí" if abs(rho-0.14)<0.006 and abs(p-0.041)<0.002 else "Revisar")
res["n_s11"] = int(ok.sum())
w["s7"] = w["p17_contable"].astype(float); w.loc[falta_p17, "s7"] = np.nan
ok7 = w.s7.notna(); r7, p7 = stats.spearmanr(w.loc[ok7, "aux_dist_km"], w.loc[ok7, "s7"])
add("Análisis IA (1)", "Spearman solo 7 medidas preventivas", "ρ = 0,11; p = 0,107", f"ρ = {r7:.3f}; p = {p7:.3f}",
    "Sí" if abs(r7-0.11)<0.006 and abs(p7-0.107)<0.002 else "Revisar")
w["rango_largo"] = (w.U_dist_rango == "15km a 21km").astype(int)
mr = w.groupby("U_dist_rango").s11.mean()
u = stats.mannwhitneyu(w.loc[ok & (w.rango_largo == 1), "s11"], w.loc[ok & (w.rango_largo == 0), "s11"])
add("Análisis IA (1)", "Puntaje 0-11 por rango declarado (15-21 vs 5-15)", "8,49 vs 8,04; p = 0,093",
    f"{mr['15km a 21km']:.2f} vs {mr['5km a 15km']:.2f}; p = {u.pvalue:.3f} (Mann-Whitney)",
    "Sí" if abs(mr['15km a 21km']-8.49)<0.006 and abs(u.pvalue-0.093)<0.003 else "Revisar")
n52 = int(((w.U_dist_rango == "15km a 21km") & (w.P03_dist_habitual == "10km")).sum())
add("Análisis IA (1)", "Rango 15-21 km que compiten habitualmente en 10 km", "52", str(n52), "Sí" if n52 == 52 else "No")
ct = pd.crosstab(w.P03_dist_habitual, w.U_dist_rango)
res["cruce_dist_habitual_rango"] = ct.to_dict()

# H2: acompañamiento
ra, pa = stats.spearmanr(w.aux_dist_km, w.U_P10_acompanamiento.eq("Sí").astype(int))
add("Análisis IA (1)", "Acompañamiento (P10) por distancia habitual",
    "15/22; 87/110; 26/38; 29/35", "; ".join(f"{tab.loc[k,'acomp_si']}/{tab.loc[k,'n']}" for k in ["5km","10km","15km","21km"]),
    "Sí" if list(tab.loc[["5km","10km","15km","21km"],"acomp_si"]) == [15,87,26,29] else "No")
add("Análisis IA (1)", "Spearman acompañamiento vs distancia habitual", "ρ = 0,03; p = 0,682", f"ρ = {ra:.3f}; p = {pa:.3f}",
    "Sí" if abs(pa-0.682)<0.003 else "Revisar")
ac = pd.crosstab(w.U_dist_rango, w.U_P10_acompanamiento)
fa = stats.fisher_exact([[ac.loc["15km a 21km","Sí"], ac.loc["15km a 21km","No"]],[ac.loc["5km a 15km","Sí"], ac.loc["5km a 15km","No"]]])
add("Análisis IA (1 y 27/11)", "Acompañamiento por rango: 15-21 vs 5-15 km", "101/122 (82,8 %) vs 56/83 (67,5 %); p = 0,011-0,012",
    f"{ac.loc['15km a 21km','Sí']}/{ac.loc['15km a 21km'].sum()} vs {ac.loc['5km a 15km','Sí']}/{ac.loc['5km a 15km'].sum()}; p = {fa.pvalue:.3f} (Fisher)",
    "Sí" if ac.loc['15km a 21km','Sí'] == 101 else "No",
    "El mismo resultado figura con p = 0,011 en un análisis y 0,012 en el otro (diferencia de prueba o redondeo).")

# H3: combinaciones participante-profesional en P13 (5 categorías sanitarias)
SAN = ["kinesiologo", "psicologo", "nutricionista", "psiquiatria", "medico"]
solo_p = sum(int(((w[f"P13_{p}_prev"] == 1) & (w[f"P13_{p}_rehab"] == 0)).sum()) for p in SAN)
solo_r = sum(int(((w[f"P13_{p}_prev"] == 0) & (w[f"P13_{p}_rehab"] == 1)).sum()) for p in SAN)
ambos = sum(int(((w[f"P13_{p}_prev"] == 1) & (w[f"P13_{p}_rehab"] == 1)).sum()) for p in SAN)
tot = solo_p + solo_r + ambos
add("Análisis IA (1)", "P13: combinaciones participante-profesional (5 categorías sanitarias)",
    "308: 172 solo prevención, 101 solo rehabilitación, 35 ambos", f"{tot}: {solo_p} / {solo_r} / {ambos}",
    "Sí" if (tot, solo_p, solo_r, ambos) == (308, 172, 101, 35) else "No",
    "Son menciones (pares participante-profesional), no consultas ni personas.")
part_p13 = int(w[[f"P13_{p}" for p in SAN]].notna().any(axis=1).sum())
res["P13_participantes_con_algun_sanitario"] = part_p13
kr = int((w.P13_kinesiologo_rehab == 1).sum()); kp = int((w.P13_kinesiologo_prev == 1).sum())
add("Variables e hipótesis", "Kinesiólogo: marcas de rehabilitación vs prevención", "90 vs 61", f"{kr} vs {kp}",
    "Sí" if (kr, kp) == (90, 61) else "No", "Las 23 respuestas 'ambas' se cuentan en los dos lados.")

# Tablas P13 por distancia (Variables e hipótesis)
p13tab = {}
for p in ["kinesiologo", "psicologo", "nutricionista", "psiquiatria", "medico", "prof_ef", "ninguno"]:
    p13tab[p] = pd.crosstab(w.P03_dist_habitual, w[f"P13_{p}"]).to_dict()
res["P13_por_distancia"] = p13tab

# H4: fuentes de información
resp18 = w.P18_fuente_info.notna()
rt_coach = (w.P18_running_team.eq(1) | w.P18_coach.eq(1)) & resp18
P18K = ["medico", "kinesiologo", "psicologo", "nutricionista", "prof_ef", "coach", "running_team", "internet", "chatgpt"]
menc = int(w.loc[resp18, [f"P18_{k}" for k in P18K]].sum().sum()) + int(w.P18_texto_libre.notna().sum())
menc_sin_libre = int(w.loc[resp18, [f"P18_{k}" for k in P18K]].sum().sum())
rtc_menc = int(w.P18_running_team.sum() + w.P18_coach.sum())
add("Análisis IA (1)", "P18: participantes que mencionan running team y/o coach", "121 de 196 (61,7 %)",
    f"{int(rt_coach.sum())} de {int(resp18.sum())} ({rt_coach.sum()/resp18.sum()*100:.1f} %)",
    "Sí" if (int(rt_coach.sum()), int(resp18.sum())) == (121, 196) else "No")
add("Análisis IA (1)", "P18: menciones de equipo + coach sobre total de menciones", "146 de 524 (27,9 %)",
    f"{rtc_menc} de {menc_sin_libre} opciones predefinidas (+{int(w.P18_texto_libre.notna().sum())} con texto libre 'Otro')",
    "Parcial", "El denominador 524 se obtiene separando por comas también las respuestas libres (fragmentos de texto). "
    "Con opciones predefinidas: 146/505 (28,9 %). La conclusión no cambia.")
res["P18_menciones"] = {"predef": menc_sin_libre, "con_libre": menc, "rt_coach": rtc_menc}
p26 = w.U_P26_indicado_por.value_counts()
res["P26_en_205"] = w.P26_indicado_por.value_counts().to_dict()
nut = int((w.P26_indicado_por.map(norm) == "Nutricionista").sum())
ent = int(w.P26_indicado_por.map(norm).isin(["Entrenador/a", "Compañeros del Running Team"]).sum())
add("Análisis IA (1)", "P26: suplementos indicados por nutricionista vs entrenador+compañeros", "89 vs 44",
    f"{nut} vs {ent}", "Sí" if (nut, ent) == (89, 44) else "No")

# P11 por distancia (tabla rotulada 'PREGUNTA 18' en Variables e hipótesis)
p11 = {k: int(w[f"P11_{k}"].sum()) for k in ["nutricionista", "prof_ef", "kinesiologo", "medico", "psicologo", "otros", "psiquiatra"]}
p18 = {k: int(w[f"P18_{k}"].sum()) for k in P18K}
res["P11_totales_205"] = p11; res["P18_totales_205"] = p18
add("Variables e hipótesis", "Tabla 'PREGUNTA 18 RESULTADOS' (Nutricionista 101, Prof. EF 92, Kinesiólogo 56, Médico 50, Psicólogo 35, Otros 17, Psiquiatra 4)",
    "101 / 92 / 56 / 50 / 35 / 17 / 4",
    "P11: " + " / ".join(str(p11[k]) for k in ["nutricionista", "prof_ef", "kinesiologo", "medico", "psicologo", "otros", "psiquiatra"])
    + " | P18: Nutric. " + str(p18["nutricionista"]) + ", Prof. EF " + str(p18["prof_ef"]) + ", Kinesiól. " + str(p18["kinesiologo"]),
    "Coincide con P11, no con P18",
    "La tabla está rotulada como P18 (fuentes de información) pero sus categorías y cifras corresponden a P11 "
    "(profesionales que acompañan).")

# Análisis nuevo 27/11: puntaje ampliado (máx. 28)
w["p11pts"] = w[[f"P11_{k}" for k in ["kinesiologo", "psicologo", "nutricionista", "psiquiatra", "medico", "prof_ef"]]].fillna(0).sum(axis=1)
w["p18pts"] = w[[f"P18_{k}" for k in ["medico", "kinesiologo", "psicologo", "nutricionista", "prof_ef"]]].fillna(0).sum(axis=1)
w["p21pts"] = w[["P21_psicologo_clinico", "P21_psicologo_deporte"]].fillna(0).sum(axis=1)
w["p22pts"] = w[["P22_ansiedad", "P22_objetivo_carrera", "P22_lesiones", "P22_recursos"]].fillna(0).sum(axis=1)
w["s17"] = w.s11 + w.p11pts
w["s28"] = w.s11 + w.p11pts + w.p18pts + w.p21pts + w.p22pts
g2 = w.groupby("P03_dist_habitual")
m28 = g2.s28.mean(); n28 = g2.s28.count()
add("Análisis IA (27/11)", "Puntaje ampliado (máx. 28): medias 5/10/15/21 km", "11,32 / 11,80 / 12,19 / 13,46 (n 22/110/37/35)",
    " / ".join(f"{m28[k]:.2f}" for k in ["5km","10km","15km","21km"]) + " (n " + "/".join(str(n28[k]) for k in ["5km","10km","15km","21km"]) + ")",
    "Sí" if np.allclose(m28[["5km","10km","15km","21km"]].values, [11.32,11.80,12.19,13.46], atol=0.006) else "Revisar")
ok28 = w.s28.notna()
r28, pp28 = stats.spearmanr(w.loc[ok28, "aux_dist_km"], w.loc[ok28, "s28"])
r17, pp17 = stats.spearmanr(w.loc[ok28, "aux_dist_km"], w.loc[ok28, "s17"])
rr28, pr28 = stats.spearmanr(w.loc[ok28, "rango_largo"], w.loc[ok28, "s28"])
add("Análisis IA (27/11)", "Spearman puntaje 0-11 + P11 vs distancia habitual", "ρ = 0,131; p = 0,062", f"ρ = {r17:.3f}; p = {pp17:.3f}",
    "Sí" if abs(r17-0.131)<0.002 else "Revisar")
add("Análisis IA (27/11)", "Spearman puntaje ampliado vs distancia habitual", "ρ = 0,149; p = 0,034", f"ρ = {r28:.3f}; p = {pp28:.3f}",
    "Sí" if abs(r28-0.149)<0.002 else "Revisar")
md = w.loc[ok28 & (w.rango_largo == 1), "s28"].mean() - w.loc[ok28 & (w.rango_largo == 0), "s28"].mean()
add("Análisis IA (27/11)", "Spearman puntaje ampliado vs rango declarado; diferencia de medias", "ρ = 0,179; p = 0,010; +1,43 puntos",
    f"ρ = {rr28:.3f}; p = {pr28:.3f}; +{md:.2f} puntos", "Sí" if abs(rr28-0.179)<0.002 else "Revisar")
h2 = holm([pp28, pr28])
# p del ranking de las 4 pruebas mencionadas (s17 y s28 x 2 medidas de distancia)
rr17, pr17 = stats.spearmanr(w.loc[ok28, "rango_largo"], w.loc[ok28, "s17"])
h4 = holm([pp17, pp28, pr17, pr28])
add("Análisis IA (27/11)", "Ajuste de Holm (la tabla muestra 2 pruebas)", "p ajustados 0,096 y 0,041",
    f"Holm sobre 2 pruebas: {h2[0]:.3f} y {h2[1]:.3f}. Holm sobre 4 pruebas: {h4[1]:.3f} y {h4[3]:.3f}",
    "Coincide con Holm sobre 4 pruebas",
    "Los valores informados corresponden a un ajuste sobre 4 pruebas, aunque el texto y la tabla describen 2. "
    "Además, la elección del rango declarado se hizo después de ver los resultados.")
res["holm"] = dict(p_s17_dist=pp17, p_s28_dist=pp28, p_s17_rango=pr17, p_s28_rango=pr28, holm2=list(h2), holm4=list(h4))

# H2 nueva (27/11)
sub = w[w.U_P10_acompanamiento.eq("Sí") & w.P11_prof_acomp.notna()]
mm = sub.groupby("U_dist_rango").p11pts.agg(["mean", "count"])
u11 = stats.mannwhitneyu(sub.loc[sub.rango_largo == 1, "p11pts"], sub.loc[sub.rango_largo == 0, "p11pts"])
add("Análisis IA (27/11)", "P11: n.º medio de tipos de profesionales (sin 'Otros') entre quienes dicen Sí en P10",
    "2,11 (n=55) vs 2,17 (n=101); p = 0,604",
    f"{mm.loc['5km a 15km','mean']:.2f} (n={mm.loc['5km a 15km','count']}) vs {mm.loc['15km a 21km','mean']:.2f} (n={mm.loc['15km a 21km','count']}); p = {u11.pvalue:.3f}",
    "Sí" if abs(mm.loc['5km a 15km','mean']-2.11)<0.006 else "Revisar",
    "Se cuentan tipos de profesionales, no cantidad de consultas.")
w["solo_prev"] = 0
for p in ["kinesiologo", "psicologo", "nutricionista", "psiquiatria", "medico", "prof_ef", "otro"]:
    w["solo_prev"] |= ((w[f"P13_{p}_prev"] == 1) & (w[f"P13_{p}_rehab"] == 0)).astype(int)
sp = pd.crosstab(w.U_dist_rango, w.solo_prev)
add("Análisis IA (27/11)", "P13: marcó solo 'Prevención' para al menos un profesional", "53/83 vs 87/122",
    f"{sp.loc['5km a 15km',1]}/{sp.loc['5km a 15km'].sum()} vs {sp.loc['15km a 21km',1]}/{sp.loc['15km a 21km'].sum()}",
    "Sí" if (sp.loc['5km a 15km',1], sp.loc['15km a 21km',1]) == (53, 87) else "Revisar",
    "Incluye 'Profesor de EF' y 'Otro' como profesionales: decisión no explicitada.")
n_i01 = int(w.I01_P10no_con_P11.sum()); n_i02 = int(w.I02_P10si_sin_P11.sum())
add("Análisis IA (27/11)", "P10 'No' con P11 respondida / P10 'Sí' con P11 vacía", "10 / 1", f"{n_i01} / {n_i02}",
    "Sí" if (n_i01, n_i02) == (10, 1) else "No")
res["dist_habitual_205"] = w.P03_dist_habitual.value_counts().to_dict()
res["s28_componentes"] = {k: float(w[k].mean()) for k in ["s11", "p11pts", "p18pts", "p21pts", "p22pts"]}
res["correl_componentes"] = w[["s7", "p11pts", "p18pts", "p21pts", "p22pts"]].corr(method="spearman").round(2).to_dict()
# doble conteo del psicólogo
psi_multi = int(((w.P11_psicologo == 1).astype(int) + (w.P18_psicologo == 1).astype(int) + (w.p21pts > 0).astype(int) + (w.p22pts > 0).astype(int) >= 2).sum())
res["psicologo_contado_2omas"] = psi_multi
nut_multi = int(((w.P11_nutricionista == 1) & (w.P18_nutricionista == 1)).sum())
res["nutricionista_P11_y_P18"] = nut_multi
kin_multi = int(((w.P11_kinesiologo == 1) & (w.P18_kinesiologo == 1)).sum())
res["kinesiologo_P11_y_P18"] = kin_multi
res["P10si_por_tipo"] = {"solo_prof_ef_u_otros": int((w.U_P10_acompanamiento.eq("Sí") & w.P11_prof_acomp.notna() &
                         w[[f"P11_{k}" for k in ["kinesiologo","psicologo","nutricionista","psiquiatra","medico"]]].sum(axis=1).eq(0)).sum())}
res["P21_entrenador"] = int(w.P21_entrenador.fillna(0).sum())
res["P22_otros_motivos"] = int(w.P22_otros.fillna(0).sum())
res["P22_respondieron"] = int(w.P22_motivo_psico.notna().sum())
res["P14_lesion_205"] = w.P14_lesion.value_counts(dropna=False).to_dict()
res["P15_205"] = w.P15_modifico.value_counts(dropna=False).to_dict()
res["P04_205"] = w.P04_modalidad.value_counts(dropna=False).to_dict()
res["P10_205"] = w.U_P10_acompanamiento.value_counts(dropna=False).to_dict()
res["P13_nada_205"] = int((~w.P13_respondio_algo).sum())
res["P26_205_total"] = int(w.P26_indicado_por.notna().sum())
res["P24supl_205"] = w.U_P24_suplementos.value_counts(dropna=False).to_dict()

# ---------------------------------------------------------------------------
# 11. Escritura de la copia de trabajo
# ---------------------------------------------------------------------------
pd.DataFrame(registro).to_csv(os.path.join(SALIDA, "registro_transformaciones.csv"), index=False, encoding="utf-8-sig")
pd.DataFrame(ver).to_csv(os.path.join(SALIDA, "verificacion_analisis_previos.csv"), index=False, encoding="utf-8-sig")
with open(os.path.join(SALIDA, "resumen_auditoria.json"), "w", encoding="utf-8") as fh:
    json.dump(res, fh, ensure_ascii=False, indent=1, default=lambda o: o.item() if hasattr(o, "item") else str(o))
CHECKS = {k: v[1] for k, v in checks.items()}
print("OK", len(d), "registros;", int(M.sum()), "en la muestra de 205")

# ===========================================================================
# 12. Diccionario preliminar de variables
# ===========================================================================
# (variable corta, tipo, observaciones, hipótesis relacionada)
DIC = {
 "marca_temporal": ("Fecha y hora", "Generada por Google Forms. Permite identificar la versión del formulario.", "-"),
 "F_edad_v1": ("Cualitativa ordinal (filtro)", "Versión 1 (27/05-09/06, 14 registros). Categorías distintas a V2/V3. Unificada en U_edad.", "Criterio de inclusión"),
 "F_fin_v1": ("Cualitativa nominal (filtro)", "Versión 1. Unificada en U_fin.", "Criterio de inclusión"),
 "F_tipo_v1": ("Cualitativa nominal (filtro)", "Versión 1. Unificada en U_tipo.", "Criterio de inclusión"),
 "F_dist_v1": ("Cualitativa ordinal (filtro)", "Versión 1 (incluía '21km a 42km'). Unificada en U_dist_rango.", "Criterio de inclusión"),
 "F_km_v1": ("Cualitativa ordinal (filtro)", "Versión 1. Unificada en U_km_semana.", "Criterio de inclusión"),
 "F_antiguedad": ("Cualitativa ordinal (filtro)", "Solo la responden quienes pasaron los filtros anteriores. Escritura variable entre versiones.", "Criterio de inclusión"),
 "estado_civil": ("Cualitativa nominal", "Respondida antes del filtro: hay datos de personas luego excluidas.", "Descriptiva"),
 "nivel_educativo": ("Cualitativa ordinal", "", "Descriptiva"),
 "ocupacion": ("Cualitativa nominal (dicotómica)", "", "Descriptiva"),
 "residencia": ("Cualitativa nominal", "Única aproximación a la nacionalidad (no se preguntó nacionalidad). Variantes de escritura de CABA.", "Criterio de inclusión (indirecto)"),
 "ingresos": ("Cualitativa ordinal", "Autopercibido. Solo 4 respuestas 'Alto' en toda la base.", "Descriptiva"),
 "P01_tabaco": ("Dicotómica (Sí/No)", "Grilla de factores de riesgo (P01, 9 ítems). Mayúsculas variables ('SÍ').", "Descriptiva"),
 "P01_ex_tabaquista": ("Dicotómica", "Ítem de P01.", "Descriptiva"),
 "P01_alcohol_frecuente": ("Dicotómica", "Ítem de P01.", "Descriptiva"),
 "P01_alcohol_ocasional": ("Dicotómica", "Ítem de P01. 1 registro marcó 'SÍ, No'.", "Descriptiva"),
 "P01_hta": ("Dicotómica", "Ítem de P01.", "Descriptiva"),
 "P01_diabetes_ir": ("Dicotómica", "Ítem de P01.", "Descriptiva"),
 "P01_coronaria": ("Dicotómica", "Ítem de P01.", "Descriptiva"),
 "P01_cerebrovascular": ("Dicotómica", "Ítem de P01.", "Descriptiva"),
 "P01_dislipemia": ("Dicotómica", "Ítem de P01.", "Descriptiva"),
 "imc": ("Cualitativa ordinal (rangos de IMC)", "Autodeclarado por rangos; no hay peso ni talla.", "Descriptiva"),
 "apto_fisico": ("Dicotómica", "Conducta de autocuidado medible directamente.", "H1"),
 "P02_planifica": ("Dicotómica (Regularmente/Ocasionalmente)", "No existe la opción 'No planifico': quien no planifica no tiene respuesta adecuada.", "H1"),
 "P03_dist_habitual": ("Cualitativa ordinal (4 categorías)", "Distancia competitiva habitual. Respuesta única, aunque una corredora puede competir en varias distancias. Grupo de 5 km pequeño (22).", "H1, H2"),
 "P04_modalidad": ("Cualitativa nominal", "Running team / sola con entrenador / sola sin entrenador.", "H4 (contexto)"),
 "P05_tecnologias": ("Selección múltiple", "Separada en P05_*. 3 registros marcan 'Ninguna' junto con otra opción.", "Descriptiva (recursos)"),
 "P06_entren_progresivo": ("Dicotómica", "Debería responderse solo con entrenador; 18 de quienes entrenan solas sin entrenador la responden.", "H4 (contexto)"),
 "P07_entren_integral": ("Dicotómica", "Igual que P06.", "H4"),
 "P08_otro_deporte": ("Dicotómica", "", "Descriptiva"),
 "P09_motivaciones": ("Selección múltiple", "Separada en P09_*. Variantes de escritura ('Estetica', 'Objetivos Competitivos').", "Descriptiva"),
 "P10_acompanamiento": ("Dicotómica", "'Profesionales de la salud' según el texto, pero en P11 la opción más elegida incluye al profesor de EF: 14 'Sí' se apoyan solo en el profesor de EF.", "H2, H1"),
 "P11_prof_acomp": ("Selección múltiple (filtrada por P10 = Sí)", "Separada en P11_*. Cuenta TIPOS de profesionales, no cantidad de consultas. 10 la responden con P10 = No; 1 la omite con P10 = Sí.", "H2, H1"),
 "P12_seguridad": ("Dicotómica (filtrada)", "13 la responden sin tener acompañamiento.", "Descriptiva"),
 "P13_kinesiologo": ("Grilla: casillas Prevención / Rehabilitación", "Celda vacía = no marcó (no distingue 'no consulta' de 'omitió'). Separada en _prev / _rehab.", "H3"),
 "P13_psicologo": ("Grilla", "Ídem.", "H3"),
 "P13_nutricionista": ("Grilla", "Ídem.", "H3"),
 "P13_psiquiatria": ("Grilla", "Ídem. Muy pocas marcas (5).", "H3"),
 "P13_medico": ("Grilla", "Ídem.", "H3"),
 "P13_prof_ef": ("Grilla", "Profesor de EF: ¿se considera profesional de la salud? (decisión pendiente).", "H3"),
 "P13_otro": ("Grilla", "Sin texto: no se sabe qué profesional es.", "H3"),
 "P13_ninguno": ("Grilla", "Fila 'Ninguno' con casillas de prevención/rehabilitación: respuesta ambigua por diseño (24 casos).", "H3"),
 "P14_lesion": ("Dicotómica", "2 registros marcaron 'Sí' y 'No' a la vez.", "H3"),
 "P15_modifico": ("Cualitativa nominal", "Sin salto lógico: 57 participantes sin lesión la respondieron. Analizar solo entre quienes tuvieron lesión.", "H3 (contexto)"),
 "P16_medidas": ("Dicotómica", "Pregunta filtro de P17.", "H1"),
 "P17_medidas_cuales": ("Selección múltiple (7 opciones + texto libre)", "Separada en P17_*. 3 la responden con P16 = No; 1 la omite con P16 = Sí. 5 textos libres.", "H1"),
 "P18_fuente_info": ("Selección múltiple (9 opciones + texto libre)", "Separada en P18_*. Fuente de información sobre PREVENCIÓN DE LESIONES (no sobre autocuidado en general). Es una fuente, no una conducta.", "H4"),
 "P19_trabaja_con": ("Selección múltiple", "Separada en P19_*. Casi idéntica a P11 pero sin filtro; resultados no siempre coherentes con P10 (16 + 12 casos).", "H2"),
 "P20_salud_mental": ("Dicotómica", "", "H1"),
 "P21_con_quien": ("Selección múltiple (filtrada por P20)", "Separada en P21_*. 'Psicológo' (con error de tipeo) = psicólogo/a clínico. 'Entrenador' aparece 31 veces.", "H1, H4"),
 "P22_motivo_psico": ("Selección múltiple", "Separada en P22_*. 'Otros motivos' es la opción más frecuente (69 de 117). 9 la responden con P20 = No.", "H1"),
 "P23_medicacion": ("Dicotómica", "Dato sensible de salud.", "Descriptiva"),
 "P24_hidratacion": ("Dicotómica (ítem de grilla)", "", "H1"),
 "P24_alimentacion": ("Dicotómica (ítem de grilla)", "", "H1"),
 "P24_suplementos": ("Dicotómica (ítem de grilla)", "Funciona como filtro de P25/P26; 8 responden P25/P26 con 'No'.", "H1 (dudosa), H4"),
 "P25_suplementos_cuales": ("Selección múltiple", "Separada en P25_*.", "Descriptiva"),
 "P26_indicado_por": ("Cualitativa nominal (una opción + 'Otro')", "Una sola respuesta: no capta si varias personas lo indicaron. Textos libres a recodificar.", "H4"),
 "P27_estrategias_texto": ("Texto abierto", "Requiere codificación cualitativa. No usar para el puntaje sin un criterio previo.", "H1 (cualitativa)"),
 "F_edad_v23": ("Cualitativa ordinal (filtro)", "V2: 25-33/34-41/42-50. V3: 25-34/35-44/45-54/55-60 (no coinciden con el criterio 25-50).", "Criterio de inclusión"),
 "F_fin_v23": ("Cualitativa nominal (filtro)", "Redacción cambia entre V2 y V3.", "Criterio de inclusión"),
 "F_tipo_v23": ("Cualitativa nominal (filtro)", "V2 tenía 'Ambas'; V3 solo calle/trail.", "Criterio de inclusión"),
 "F_dist_v23": ("Cualitativa ordinal (filtro)", "Rangos superpuestos en 15 km. No equivale a la distancia habitual (P03).", "Criterio de inclusión, H2 (usada en análisis previos)"),
 "F_km_v23": ("Cualitativa ordinal (filtro)", "", "Criterio de inclusión"),
 "puntuacion_forms": ("Numérica", "Artefacto de Google Forms (modo cuestionario). Sin significado. No usar.", "-"),
 "columna_vacia": ("-", "Columna vacía. No usar.", "-"),
}
dic_rows = []
for corto, original in zip(CORTOS, COLS_ORIG):
    tipo, obs, hip = DIC[corto]
    serie = orig[original]
    if corto in MULTI:
        cats = "; ".join(o if isinstance(o, str) else o[0] for o in MULTI[corto].values()) + " (+ texto libre)"
    elif corto.startswith("P13_"):
        cats = "Prevención; Rehabilitación; ambas; vacío"
    elif corto in ("marca_temporal", "P27_estrategias_texto", "columna_vacia", "puntuacion_forms"):
        cats = "-"
    else:
        vc = serie.dropna().astype(str).str.strip().value_counts()
        cats = "; ".join(f"{k} ({v})" for k, v in vc.items())
    dic_rows.append({"Variable original (encabezado del Excel)": original.replace("\n", " "),
                     "Nombre corto (copia de trabajo)": corto,
                     "Pregunta de la encuesta": original.replace("\n", " ").strip(),
                     "Tipo de variable": tipo, "Categorías (frecuencia en toda la base)": cats,
                     "Respuestas no vacías (base completa / 205)": f"{int(serie.notna().sum())} / {int(d.loc[M, corto].notna().sum())}",
                     "Observaciones": obs, "Hipótesis relacionada": hip})
dic = pd.DataFrame(dic_rows)
dic.to_csv(os.path.join(SALIDA, "diccionario_variables.csv"), index=False, encoding="utf-8-sig")

# ===========================================================================
# 13. Pendientes caso por caso (NO aplicados)
# ===========================================================================
pend = []
def pen(mask, problema, propuesta, quien):
    for i in d.index[mask]:
        pend.append({"ID": d.at[i, "ID"], "En muestra de 205": "Sí" if d.at[i, "M205_analisis_previo"] else "No",
                     "Problema": problema, "Tratamiento propuesto (no aplicado)": propuesta,
                     "Decide": quien, "Decisión del equipo": ""})
pen(M & d.C_edad.eq("No cumple"), "Edad 55-60 años: fuera del criterio de inclusión (25-50)",
    "Excluir del análisis principal o redefinir la población (y corregir el protocolo)", "Equipo (conceptual)")
pen(M & d.C_edad.eq("No verificable (45-54)"), "Edad 45-54 años: no se puede saber si tiene 50 o menos",
    "Decidir: incluir con nota, excluir o hacer análisis de sensibilidad con y sin este grupo", "Equipo + estadística")
pen(d.M_candidatas_excluidas, "Cumple los filtros y completó la encuesta, pero quedó fuera de las 205 (versión anterior del formulario)",
    "Confirmar si era prueba piloto; si no, considerar su inclusión", "Equipo")
reglas = {
    "I01_P10no_con_P11": ("Mantener P10 como dato principal; no contar P11 en estos casos (o revisar caso a caso)", "Estadística (criterio a validar)"),
    "I02_P10si_sin_P11": ("Dejar P11 como faltante (no imputar)", "Estadística"),
    "I03_P10no_con_P12": ("APLICADO en U_P12_seguridad ('No corresponde'); la columna original queda intacta", "Objetiva (aplicada)"),
    "I04_P14_si_y_no": ("Dejar como dato inválido/faltante en P14; usar P15 como apoyo solo si el equipo lo acepta", "Equipo"),
    "I05_P14no_con_P15": ("APLICADO en U_P15_modifico ('No corresponde'); la columna original queda intacta", "Objetiva (aplicada)"),
    "I07_P16no_con_P17": ("Decidir si cuentan las medidas declaradas (el análisis previo las anuló sin documentarlo)", "Equipo"),
    "I08_P16si_sin_P17": ("Dejar como faltante (no imputar)", "Estadística"),
    "I09_P20no_con_P21": ("Decidir qué pesa más: P20 o P21", "Equipo"),
    "I10_P20no_con_P22": ("Ídem P21", "Equipo"),
    "I11_P20si_sin_P21": ("Dejar como faltante", "Estadística"),
    "I12_P24supl_no_con_P25": ("P24 pregunta si PLANIFICA, no si consume: puede no ser contradicción. Mantener ambas", "Equipo"),
    "I13_P24supl_no_con_P26": ("Ídem", "Equipo"),
    "I14_sin_entrenador_con_P06_P07": ("Tratar P06/P07 como 'no corresponde' o revisar si tienen entrenador eventual", "Equipo"),
    "I15_P13_ninguno_y_profesional": ("Revisar el caso; priorizar las marcas de profesionales", "Equipo"),
    "I16_P13_ninguno_marcado": ("Interpretar 'Ninguno' marcado como 'no consulta a ningún profesional' (a validar)", "Equipo"),
    "I17_P19_ninguno_y_profesional": ("Revisar el caso", "Estadística"),
    "I18_P05_ninguna_y_otra": ("Priorizar las opciones concretas marcadas", "Estadística"),
    "I19_P10si_P19ninguno": ("Revisar redacción de P10 vs P19 y decidir qué pregunta mide 'acompañamiento'", "Equipo"),
    "I20_P10no_P19profesional": ("Ídem", "Equipo"),
    "I21_P01_alcohol_si_y_no": ("Dejar como faltante", "Estadística"),
}
for k, (prop, quien) in reglas.items():
    pen(d.completo_seccion_principal & d[k].eq(1), CHECKS[k], prop, quien)
pend = pd.DataFrame(pend)
pend.to_csv(os.path.join(SALIDA, "pendientes_caso_por_caso.csv"), index=False, encoding="utf-8-sig")

# ===========================================================================
# 14. Excel de trabajo
# ===========================================================================
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

xlsx = os.path.join(SALIDA, "Base_trabajo_Etapa1.xlsx")
added = [c for c in d.columns if c not in CORTOS]
# encabezados: originales con su texto completo; agregados con nombre corto
hdr = []
for c in d.columns:
    if c in CORTOS:  # columna original: se conserva su encabezado completo
        hdr.append(COLS_ORIG[CORTOS.index(c)].replace("\n", " "))
    else:
        hdr.append(c)
datos = d.copy(); datos.columns = hdr
for c in datos.columns:
    if datos[c].dtype == bool:
        datos[c] = datos[c].map({True: "Sí", False: "No"})

# Base 205 codificada (nombres cortos, lista para Jamovi)
cols205 = (["ID", "version_form", "C_edad", "U_edad", "U_dist_rango", "U_km_semana", "U_antiguedad"] +
           [c for c in CORTOS[7:58]] + [c for c in added if c.startswith(("U_P", "U_apto", "P05_", "P09_", "P11_", "P13_", "P17_", "P18_", "P19_", "P21_", "P22_", "P25_", "I"))] +
           ["n_inconsistencias"])
seen = set(); cols205 = [c for c in cols205 if not (c in seen or seen.add(c))]
b205 = d.loc[M, cols205].copy()
for c in b205.columns:
    if b205[c].dtype == bool:
        b205[c] = b205[c].map({True: "Sí", False: "No"})

flujo_df = pd.DataFrame(res["flujo_V3"], columns=["Paso (versión 3 del formulario)", "Registros"])
fv = pd.DataFrame(res["flujo_por_version"]).rename(columns={"version": "Versión del formulario", "registros": "Registros",
     "seccion_principal": "Completaron la sección principal", "cumplen_filtros_y_completaron": "Cumplen filtros (excepto edad) y completaron"})
inc = pd.DataFrame([{"Código": k, "Descripción": CHECKS[k], "Casos en los 205": res["inconsistencias_205"][k],
                     "Casos en los 228 que completaron": res["inconsistencias_228"][k]} for k in CHECKS])
reg = pd.DataFrame(registro)
verdf = pd.DataFrame(ver)
leeme = pd.DataFrame({"Contenido": [
    "COPIA DE TRABAJO - Etapa 1 (auditoría). La base original 'Encuesta (respuestas) (1).xlsx' NO fue modificada.",
    "Generada por el script codigo/auditoria_etapa1.py a partir de la base original. Volver a ejecutarlo reproduce todo.",
    "Datos_trabajo: los 815 registros. Columnas originales intactas (encabezado original) + columnas agregadas (encabezado corto, en verde).",
    "  ID = número de fila en el Excel original. version_form = versión del formulario. U_* = respuesta unificada/normalizada.",
    "  C_* = cumplimiento de cada criterio de inclusión. M205_analisis_previo = muestra usada en análisis anteriores.",
    "  P05_*, P09_*, P11_*, P17_*, P18_*, P19_*, P21_*, P22_*, P25_* = selección múltiple separada en 1 (marcó) / 0 (no marcó) / vacío (no respondió la pregunta).",
    "  P13_*_prev / P13_*_rehab = grilla de prevención/rehabilitación separada.  I01-I24 = marcas de posibles inconsistencias (1 = sí).",
    "Base_205_codificada: solo las 205 participantes usadas en los análisis anteriores, con nombres cortos (útil para Jamovi).",
    "  ¡Atención! Incluye 25 participantes de 55-60 años y 59 de 45-54 años: ver hoja Pendientes antes de analizar.",
    "Flujo_muestra: cómo se llega a las 205 observaciones.",
    "Inconsistencias: cantidad de casos por tipo de inconsistencia.",
    "Pendientes: lista caso por caso de decisiones NO aplicadas. Columna 'Decisión del equipo' para completar.",
    "Registro_transformaciones: todo lo que se hizo, con su justificación.",
    "Verificacion_previos: resultados de los documentos anteriores vs. recálculo sobre la base.",
    "Diccionario: diccionario preliminar de variables.",
    "Criterio: no se eliminaron filas, no se imputaron valores y no se redefinieron variables. Nada de esto es definitivo.",
]})
hojas = [("LEEME", leeme), ("Datos_trabajo", datos), ("Base_205_codificada", b205), ("Flujo_muestra", flujo_df),
         ("Inconsistencias", inc), ("Pendientes", pend), ("Registro_transformaciones", reg),
         ("Verificacion_previos", verdf), ("Diccionario", dic)]
with pd.ExcelWriter(xlsx, engine="openpyxl") as xw:
    for nombre, df in hojas:
        df.to_excel(xw, sheet_name=nombre, index=False)
        if nombre == "Flujo_muestra":
            fv.to_excel(xw, sheet_name=nombre, index=False, startrow=len(df) + 3)
    wb = xw.book
    verde = PatternFill("solid", fgColor="D9EAD3"); gris = PatternFill("solid", fgColor="EEEEEE")
    for nombre, df in hojas:
        ws = wb[nombre]
        ws.freeze_panes = "B2" if nombre in ("Datos_trabajo", "Base_205_codificada") else "A2"
        for j, cell in enumerate(ws[1], start=1):
            cell.font = Font(bold=True)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            if nombre == "Datos_trabajo":
                cell.fill = gris if cell.value in [h.replace("\n", " ") for h in COLS_ORIG] else verde
            ancho = 60 if nombre in ("LEEME",) else (18 if nombre in ("Datos_trabajo", "Base_205_codificada") else 28)
            if nombre in ("Diccionario", "Pendientes", "Verificacion_previos", "Registro_transformaciones", "Inconsistencias"):
                ancho = 40
            ws.column_dimensions[get_column_letter(j)].width = ancho if nombre != "LEEME" else 140
        if nombre in ("Diccionario", "Pendientes", "Verificacion_previos", "Registro_transformaciones", "Inconsistencias"):
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
        if nombre in ("Datos_trabajo", "Base_205_codificada", "Pendientes"):
            ws.auto_filter.ref = ws.dimensions
print("Excel:", xlsx)
