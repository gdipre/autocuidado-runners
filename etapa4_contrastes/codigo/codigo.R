# =============================================================================
# Limpieza_base_runners.R
# Limpieza, transformación y visualización inicial de la base en R
# Estudio "Conductas de autocuidado de salud de las mujeres runners asociadas a su
# práctica deportiva desde un enfoque interdisciplinario".
#
# Script reproducible con el procesamiento completo. Contiene exactamente el mismo
# código que Limpieza_base_runners.Rmd; las explicaciones de cada bloque (qué, por
# qué, funciones, resultado esperado, verificación y diferencias con Python) están
# en el .Rmd y en su versión HTML.
#
# USO: abrir R o RStudio con la carpeta de trabajo en etapa_R/ y ejecutar
#      source("Limpieza_base_runners.R", encoding = "UTF-8")
#      o, desde una terminal ubicada en etapa_R/:  Rscript Limpieza_base_runners.R
# La base original solo se lee; todos los archivos se escriben dentro de etapa_R/.
# Criterios: no se elimina ninguna fila ni columna, no se imputa, no se corrigen
# contradicciones y no se hacen pruebas de hipótesis.
# =============================================================================

if (!interactive()) pdf(NULL)   # al ejecutar con Rscript, los gráficos solo se guardan como PNG

# =============================================================================
# CONFIGURACIÓN DEL ENTORNO
# =============================================================================
# Paquetes --------------------------------------------------------------
# ---- paquetes ----
paquetes <- c("readxl", "dplyr", "tidyr", "stringr", "ggplot2", "writexl", "readr")
faltan <- paquetes[!paquetes %in% rownames(installed.packages())]
if (length(faltan) > 0) install.packages(faltan)

library(readxl)   # leer el Excel original
library(dplyr)    # manipular tablas (mutate, filter, count, case_when...)
library(tidyr)    # reorganizar tablas (pivot_longer)
library(stringr)  # trabajar con textos (str_trim, str_detect...)
library(ggplot2)  # gráficos
library(writexl)  # escribir el Excel de salida
library(readr)    # leer/escribir CSV conservando el texto tal cual
library(stringr)  # str_trim, str_detect, str_replace, str_replace_all, str_extract


# Ruta del archivo y carpetas de salida ----------------------------------

RUTA_PROYECTO <- path.expand("~/Documents/Proyectos/Nutricion/investigacion")
RUTA_BASE <- file.path(RUTA_PROYECTO, "Base_trabajo_R.xlsx")
SALIDA <- file.path(RUTA_PROYECTO, "etapa_R")

if (!file.exists(RUTA_BASE)) {
  stop("No se encuentra el archivo Excel en ", RUTA_BASE, call. = FALSE)
}

# Cargar las hojas del Excel ---------------------------------------------

leer_hoja <- function(hoja) {
  readxl::read_excel(
    RUTA_BASE,
    sheet = hoja,
    .name_repair = "minimal",
    trim_ws = FALSE
  )
}

base              <- leer_hoja("Base_completa")
muestra_analitica <- leer_hoja("Muestra_analitica")
diccionario       <- leer_hoja("Diccionario")
control_calidad   <- leer_hoja("Control_calidad")
flujo_muestra     <- leer_hoja("Flujo_muestra")

# Crear las carpetas de salida -------------------------------------------

for (sub in c("datos", "tablas", "graficos")) {
  carpeta <- file.path(SALIDA, sub)
  if (!dir.exists(carpeta) &&
      !dir.create(carpeta, recursive = TRUE, showWarnings = FALSE)) {
    stop("No se pudo crear la carpeta ", carpeta, call. = FALSE)
  }
}

# Seleccionar las 65 columnas de la encuesta ------------------------------

nombres_dic <- diccionario[["Nombre"]]
columnas_encuesta <- seq.int(
  match("marca_temporal", nombres_dic),
  match("columna_vacia", nombres_dic)
)

CORTOS <- nombres_dic[columnas_encuesta]
COLS_ORIG <- diccionario[["Encabezado_en_Base_completa"]][columnas_encuesta]

stopifnot(
  length(CORTOS) == 65L,
  anyDuplicated(CORTOS) == 0L,
  anyDuplicated(COLS_ORIG) == 0L,
  all(c("ID", COLS_ORIG) %in% names(base))
)

orig <- base[, COLS_ORIG]

# Mantener el tipo numérico del bloque original para la columna vacía
orig[["Columna 63"]] <- as.numeric(orig[["Columna 63"]])

N_ORIG <- nrow(orig)
id <- base[["ID"]]

stopifnot(
  N_ORIG == 815L,
  !anyNA(id),
  anyDuplicated(id) == 0L
)

# Armar la base de trabajo con los nombres cortos y el ID existente --------

d <- data.frame(ID = id, orig, check.names = FALSE, stringsAsFactors = FALSE)
names(d) <- c("ID", CORTOS)

# Funciones auxiliares --------------------------------------------------
# ---- auxiliares ----

# Quita espacios al principio y al final y convierte textos vacíos en NA.
norm_txt <- function(x) {
  x <- stringr::str_trim(as.character(x))
  x[!is.na(x) & x == ""] <- NA_character_
  x
}

# Compara con un valor. Los datos faltantes devuelven FALSE.
es <- function(x, valor) {
  !is.na(x) & x == valor
}

# Convierte una condición a 1 o 0. Si valido es FALSE, devuelve NA.
b <- function(cond, valido = NULL) {
  out <- as.numeric(cond)
  if (!is.null(valido)) {
    out[!valido] <- NA_real_
  }
  out
}

# Indica si al menos una de las columnas seleccionadas vale 1 en cada fila.
alguno_1 <- function(datos, cols) {
  rowSums(datos[, cols, drop = FALSE] == 1, na.rm = TRUE) > 0
}

# Recodifica con un vector nombrado, por ejemplo c("valor viejo" = "valor nuevo").
recodificar <- function(x, mapa) {
  i <- !is.na(x) & x %in% names(mapa)
  x[i] <- unname(mapa[x[i]])
  x
}

# Agrega una columna a d y se detiene si el nombre ya existe.
nueva <- function(nombre, valores) {
  if (nombre %in% names(d)) {
    stop("La columna ", nombre, " ya existe", call. = FALSE)
  }
  d[[nombre]] <<- valores
}

# Registro de transformaciones -------------------------------------------

REG <- list()

registrar <- function(seccion, variables, accion, justificacion, casos, tipo,
                      diferencia_python = "Ninguna") {
  paso <- length(REG) + 1L
  
  REG[[paso]] <<- data.frame(
    paso = paso,
    seccion = seccion,
    variables = variables,
    accion = accion,
    justificacion = justificacion,
    casos_afectados = as.integer(casos),
    tipo_decision = tipo,
    diferencia_con_python = diferencia_python,
    stringsAsFactors = FALSE
  )
}

registrar(
  seccion = "Identificación",
  variables = "ID",
  accion = "Se conserva el identificador R#### de la hoja Base_completa.",
  justificacion = "El identificador corresponde al número de fila del Excel original.",
  casos = N_ORIG,
  tipo = "Objetiva"
)



# =============================================================================
# INSPECCIÓN INICIAL DE LA BASE
# =============================================================================

# Dimensiones, primeras observaciones y estructura -----------------------

dim(d)  # 815 filas y 66 columnas al terminar la importación

head(d[, c(
  "ID", "marca_temporal", "F_edad_v23", "F_fin_v23",
  "P03_dist_habitual", "P10_acompanamiento"
)], 5)

dplyr::glimpse(d[, 1:12])  # Estructura de las primeras 12 columnas
table(vapply(d, function(x) class(x)[1L], character(1)))

# Nombres de las variables -----------------------------------------------

nombres <- data.frame(
  nombre_corto = CORTOS,
  encabezado_original = stringr::str_trunc(
    stringr::str_replace_all(COLS_ORIG, "[\r\n]+", " "),
    width = 90
  )
)

nombres

# Categorías de respuesta ------------------------------------------------

excluir_categorias <- c(
  "marca_temporal", "P27_estrategias_texto", "puntuacion_forms", "columna_vacia"
)
variables_categoricas <- setdiff(CORTOS, excluir_categorias)

categorias <- data.frame(
  variable = variables_categoricas,
  n_categorias = vapply(variables_categoricas, function(v) {
    length(unique(na.omit(d[[v]])))
  }, integer(1)),
  principales = vapply(variables_categoricas, function(v) {
    frecuencias <- head(sort(table(d[[v]]), decreasing = TRUE), 3L)
    if (length(frecuencias) == 0L) {
      return(NA_character_)
    }
    
    etiquetas <- stringr::str_trunc(names(frecuencias), width = 40)
    paste0(etiquetas, " (", as.integer(frecuencias), ")", collapse = " | ")
  }, character(1)),
  row.names = NULL
)

categorias

# Variantes de respuesta en la pregunta sobre consumo de tabaco
table(d[["P01_tabaco"]], useNA = "ifany")


# Datos faltantes -------------------------------------------------------
# ---- inspeccion-faltantes ----

es_faltante <- is.na(d[CORTOS])

faltantes <- data.frame(
  variable = CORTOS,
  respondidas = colSums(!es_faltante),
  vacias = colSums(es_faltante),
  row.names = NULL
)

faltantes$pct_vacias <- round(100 * faltantes$vacias / nrow(d), 1)
faltantes

# Filas sin respuestas a las preguntas de la encuesta
cols_resp <- setdiff(
  CORTOS,
  c("marca_temporal", "puntuacion_forms", "columna_vacia")
)

respuestas <- d[cols_resp]
sin_respuestas <- rowSums(!is.na(respuestas)) == 0L
sum(sin_respuestas)

# Posibles duplicados ---------------------------------------------------
# ---- inspeccion-duplicados ----

# Marca todos los miembros de cada grupo con respuestas idénticas.
# Excluye las filas que no tienen ninguna respuesta.
dup_todos <- !sin_respuestas & (
  duplicated(respuestas) | duplicated(respuestas, fromLast = TRUE)
)

sum(dup_todos)


# =============================================================================
# LIMPIEZA Y TRANSFORMACIÓN (REPRODUCE LA ETAPA 1)
# =============================================================================

# Versión del formulario ------------------------------------------------
# ---- version ----

V2_EDADES <- c("25 a 33 años", "34 a 41 años", "42 a 50 años")

d$version_form <- dplyr::case_when(
  !is.na(d$F_edad_v1)         ~ "V1 (27/05-09/06)",
  d$F_edad_v23 %in% V2_EDADES ~ "V2 (11/06-18/06)",
  !is.na(d$F_edad_v23)        ~ "V3 (19/06-01/10)",
  TRUE                       ~ "Sin dato"
)

table(d$version_form)

registrar(
  seccion = "Estructura",
  variables = "version_form",
  accion = "Se identifica la versión del formulario a partir de las respuestas de edad.",
  justificacion = paste(
    "V1 tiene una columna de edad propia.",
    "V2 y V3 comparten otra columna y se distinguen por las categorías de edad."
  ),
  casos = N_ORIG,
  tipo = "Objetiva"
)

# Unificación de las preguntas de filtro --------------------------------
# ---- unificacion ----

MAP_TIPO <- c(
  "Carreras trail" = "Carreras de trail",
  "Carreras trial" = "Carreras de trail"
)

MAP_DIST <- c(
  "15km a 21 km" = "15km a 21km",
  "5km a 15 km"  = "5km a 15km"
)

MAP_FIN <- c(
  "Si, entreno pensando en anotarme en competencias"    = "Compite (entrena para carreras)",
  "Entreno para participar en carreras"                 = "Compite (entrena para carreras)",
  "No, entreno running pero no me anoto a competencias" = "No compite",
  "Entreno pero no participo en carreras"                = "No compite"
)

# Verifica que ninguna fila tenga respuestas en ambas columnas de edad.
stopifnot(!any(!is.na(d$F_edad_v1) & !is.na(d$F_edad_v23)))

d$U_edad <- norm_txt(dplyr::coalesce(d$F_edad_v1, d$F_edad_v23))

fin_tmp <- norm_txt(dplyr::coalesce(d$F_fin_v1, d$F_fin_v23))
d$U_fin <- recodificar(fin_tmp, MAP_FIN)

tipo_tmp <- norm_txt(dplyr::coalesce(d$F_tipo_v1, d$F_tipo_v23))
n_tipo <- sum(tipo_tmp %in% names(MAP_TIPO))
d$U_tipo <- recodificar(tipo_tmp, MAP_TIPO)

dist_tmp <- norm_txt(dplyr::coalesce(d$F_dist_v1, d$F_dist_v23))
n_dist <- sum(dist_tmp %in% names(MAP_DIST))
d$U_dist_rango <- recodificar(dist_tmp, MAP_DIST)

d$U_km_semana <- norm_txt(dplyr::coalesce(d$F_km_v1, d$F_km_v23))
d$U_antiguedad <- norm_txt(d$F_antiguedad)

# Usa la presencia de una respuesta en P03 como indicador de la sección.
d$completo_seccion_principal <- !is.na(d$P03_dist_habitual)

registrar(
  seccion = "Unificación",
  variables = "U_tipo",
  accion = "Se unifican 'Carreras trail' y 'Carreras trial' como 'Carreras de trail'.",
  justificacion = "Las tres etiquetas corresponden al mismo tipo de carrera.",
  casos = n_tipo,
  tipo = "Objetiva"
)

registrar(
  seccion = "Unificación",
  variables = "U_dist_rango",
  accion = "Se unifica la escritura de los rangos '15km a 21km' y '5km a 15km'.",
  justificacion = "Las variantes se diferencian por un espacio antes de 'km'.",
  casos = n_dist,
  tipo = "Objetiva"
)

registrar(
  seccion = "Unificación",
  variables = "U_edad, U_fin, U_tipo, U_dist_rango, U_km_semana, U_antiguedad",
  accion = "Se crean las variables unificadas del filtro a partir de las respuestas originales.",
  justificacion = "Se verificó que cada fila tiene como máximo una de las dos columnas de edad respondida.",
  casos = sum(!is.na(d$U_edad)),
  tipo = "Objetiva"
)

table(d$U_edad, useNA = "ifany")



# Criterios de inclusión de la Etapa 1 ----------------------------------
# ---- criterios-e1 ----

EDAD_OK <- c(
  "25 a 33 años", "34 a 41 años", "42 a 50 años",
  "25 a 50 años", "25 a 34 años", "35 a 44 años"
)
EDAD_INDET <- "45 a 54 años"
EDAD_FUERA <- c("55 a 60 años", "51 años en adelante", "18 a 25 años")

ANT_OK <- c(
  "Entre 1 a 5 años", "Más de 5 años", "Entre 6 meses a 1 año",
  "Hace más de un año", "Entre 6 meses y un año"
)

d$C_edad <- dplyr::case_when(
  d$U_edad %in% EDAD_OK    ~ "Cumple",
  d$U_edad %in% EDAD_INDET ~ "No verificable (45-54)",
  d$U_edad %in% EDAD_FUERA ~ "No cumple",
  TRUE                    ~ "Sin dato"
)

d$C_compite <- dplyr::case_when(
  es(d$U_fin, "Compite (entrena para carreras)") ~ "Cumple",
  is.na(d$U_fin)                                ~ "Sin dato",
  TRUE                                         ~ "No cumple"
)

d$C_calle <- dplyr::case_when(
  es(d$U_tipo, "Carreras de calle") ~ "Cumple",
  es(d$U_tipo, "Carreras de trail") ~ "No cumple (solo trail)",
  es(d$U_tipo, "Ambas")             ~ "Revisar (calle y trail)",
  is.na(d$U_tipo)                  ~ "Sin dato",
  TRUE                             ~ "No cumple"
)

d$C_distancia <- dplyr::case_when(
  d$U_dist_rango %in% c("5km a 15km", "15km a 21km") ~ "Cumple",
  is.na(d$U_dist_rango)                             ~ "Sin dato",
  TRUE                                             ~ "No cumple"
)

d$C_km_semana <- dplyr::case_when(
  d$U_km_semana %in% c("12km a 25km semanales", "25km a 40km semanales") ~ "Cumple",
  is.na(d$U_km_semana)                                               ~ "Sin dato",
  TRUE                                                               ~ "No cumple"
)

d$C_antiguedad <- dplyr::case_when(
  d$U_antiguedad %in% ANT_OK ~ "Cumple",
  is.na(d$U_antiguedad)     ~ "Sin dato",
  TRUE                      ~ "No cumple"
)

d$C_nacionalidad <- "No verificable (no se preguntó)"

d$M205_analisis_previo <- startsWith(d$version_form, "V3") &
  d$completo_seccion_principal

crit_cols <- c(
  "C_compite", "C_calle", "C_distancia", "C_km_semana", "C_antiguedad"
)

d$cumple_filtros_excepto_edad <-
  rowSums(d[crit_cols] == "Cumple") == length(crit_cols)

d$M_candidatas_excluidas <- !d$M205_analisis_previo &
  d$completo_seccion_principal &
  d$cumple_filtros_excepto_edad

registrar(
  seccion = "Criterios",
  variables = paste(
    "C_*, M205_analisis_previo, cumple_filtros_excepto_edad,",
    "M_candidatas_excluidas"
  ),
  accion = "Se crean las marcas de inclusión y se identifica el grupo del análisis previo.",
  justificacion = "Las marcas permiten revisar cada criterio y conservar todos los registros.",
  casos = N_ORIG,
  tipo = "Objetiva"
)

c(
  M205 = sum(d$M205_analisis_previo),
  candidatas_excluidas = sum(d$M_candidatas_excluidas)
)

# Normalización de Sí/No ------------------------------------------------
# ---- normalizacion-sino ----

sino <- function(x) {
  v <- norm_txt(x)
  t <- stringr::str_replace_all(stringr::str_to_upper(v), "Í", "I")
  v[es(t, "SI")] <- "Sí"
  v[es(t, "NO")] <- "No"
  v  # Conserva respuestas combinadas como "Sí, No" para revisión.
}

SINO <- c(
  "apto_fisico", "P06_entren_progresivo", "P07_entren_integral",
  "P08_otro_deporte", "P10_acompanamiento", "P12_seguridad",
  "P14_lesion", "P16_medidas", "P20_salud_mental", "P23_medicacion",
  "P24_hidratacion", "P24_alimentacion", "P24_suplementos",
  grep("^P01_", CORTOS, value = TRUE)
)

cambiados <- 0L

for (v in SINO) {
  nuevo <- sino(d[[v]])
  cambiados <- cambiados + sum(!is.na(d[[v]]) & nuevo != d[[v]], na.rm = TRUE)
  d[[paste0("U_", v)]] <- nuevo
}

registrar(
  seccion = "Normalización",
  variables = "U_ (preguntas Sí/No)",
  accion = "Se uniforma la escritura de las respuestas individuales «Sí» y «No».",
  justificacion = "Las variantes de espacios, mayúsculas y tilde expresan la misma respuesta.",
  casos = cambiados,
  tipo = "Objetiva"
)

# Preguntas que no correspondían ----------------------------------------

d$U_P15_modifico <- norm_txt(d$P15_modifico)
sin_lesion <- es(d$U_P14_lesion, "No")
m15 <- sin_lesion & !is.na(d$U_P15_modifico)

d$U_P15_modifico[sin_lesion] <- "No corresponde (sin lesión en P14)"

registrar(
  seccion = "No corresponde",
  variables = "U_P15_modifico",
  accion = "Si P14 es «No», P15 se marca como «No corresponde».",
  justificacion = "P15 pregunta si una lesión llevó a modificar la actividad deportiva.",
  casos = sum(m15),
  tipo = "Objetiva"
)

sin_acompanamiento <- es(d$U_P10_acompanamiento, "No")
m12 <- sin_acompanamiento & !is.na(d$P12_seguridad)

d$U_P12_seguridad[sin_acompanamiento] <-
  "No corresponde (sin acompañamiento en P10)"

registrar(
  seccion = "No corresponde",
  variables = "U_P12_seguridad",
  accion = "Si P10 es «No», P12 se marca como «No corresponde».",
  justificacion = "P12 pregunta por el resultado de las consultas con esos profesionales.",
  casos = sum(m12),
  tipo = "Objetiva"
)

# Unificación de respuestas de P26 -------------------------------------

MAP_P26 <- c(
  "Entrenador"   = "Entrenador/a",
  "Running Team" = "Compañeros del Running Team"
)

p26_tmp <- norm_txt(d$P26_indicado_por)
d$U_P26_indicado_por <- recodificar(p26_tmp, MAP_P26)

registrar(
  seccion = "Normalización",
  variables = "U_P26_indicado_por",
  accion = "Se recodifica «Entrenador» como «Entrenador/a» y «Running Team» como «Compañeros del Running Team».",
  justificacion = "Son respuestas de texto libre que se agrupan con opciones existentes.",
  casos = sum(p26_tmp %in% names(MAP_P26)),
  tipo = "Objetiva (verificar)"
)

table(d$U_P01_tabaco, useNA = "ifany")


# Preguntas de selección múltiple ---------------------------------------
# ---- seleccion-multiple ----
MULTI <- list(
  P05_tecnologias = list(redes = "Redes (TikTok, Instagram, Facebook, etc.)",
                         app = "App que registra tu entrenamiento (Ej: Strava, AdidasRunning, Nike Run Club)",
                         smartwatch = "SmartWatch (ej: Garmin o similar)", ia = "IA (ChatGPT, Gemini, etc.)",
                         ninguna = "Ninguna de las anteriores"),
  P09_motivaciones = list(indicacion_medica = "Indicación médica", disfrute = "Disfrute",
                          competitivos = c("Objetivos competitivos", "Objetivos Competitivos"), estetica = c("Estética", "Estetica"),
                          peso = "Disminución de peso", socializacion = "Socialización", moda = "Por moda",
                          autosuperacion = "Por autosuperación y empoderamiento"),
  P11_prof_acomp = list(kinesiologo = "Kinesiólogo", psicologo = "Psicólogo", nutricionista = "Nutricionista",
                        psiquiatra = "Psiquiatra", medico = "Médico deportólogo/traumatólogo/clínico",
                        prof_ef = "Profesor de Educación Física especialista en running", otros = "Otros"),
  P17_medidas_cuales = list(entrada_calor = "Entrada en calor", fortalecimiento = "Fortalecimiento",
                            elongacion = "Elongación", calzado = "Calzado", alimentacion = "Alimentación",
                            salud_mental = "Cuidado de la salud mental", descanso = "Descanso planificado"),
  P18_fuente_info = list(medico = "Médico", kinesiologo = "Kinesiólogo", psicologo = "Psicólogo",
                         nutricionista = "Nutricionista", prof_ef = "Profesor de educación física", coach = "Coach",
                         running_team = "Running team", internet = "Páginas de internet", chatgpt = "Chat GPT"),
  P19_trabaja_con = list(kinesiologo = "Kinesiólogo", psicologo = "Psicólogo", nutricionista = "Nutricionista",
                         psiquiatra = "Psiquiatra", medico = "Médico deportólogo/traumatólogo/clínico",
                         prof_ef = "Profesor de Educación Física especialista en running", otro = "Otro", ninguno = "Ninguno"),
  P21_con_quien = list(psicologo_clinico = "Psicológo", psicologo_deporte = "Psicólogo especializado en deporte",
                       coach_mental = "Coach mental/Mentoría", entrenador = "Entrenador"),
  P22_motivo_psico = list(prevencion = "Prevención", ansiedad = "Ansiedad pre competitiva",
                          objetivo_carrera = "Objetivo específico de la carrera", lesiones = "Lesiones",
                          recursos = "Aprendizaje de recursos psicológicos para optimizar el rendimiento", otros = "Otros motivos"),
  P25_suplementos_cuales = list(sodio = "Cápsulas de sodio/electrolitos", proteina = "Proteína",
                                creatina = "Creatina", cafeina = "Cafeína", geles = "Geles deportivos", vitaminas = "Vitaminas",
                                minerales = "Minerales"))

expandir <- function(col, opciones) {
  x <- d[[col]]
  sin_resp <- is.na(x) | str_trim(x) == ""
  # pares (clave, texto de la opción), ordenados de la opción más larga a la más corta
  pares <- data.frame(clave = rep(names(opciones), lengths(opciones)), texto = unlist(opciones, use.names = FALSE))
  pares <- pares[order(-nchar(pares$texto)), ]
  marcas <- sapply(names(opciones), function(k) rep(0, length(x)), simplify = FALSE)
  resto <- ifelse(sin_resp, NA, x)
  for (i in seq_len(nrow(pares))) {
    # la opción completa, al inicio o tras una coma, y seguida de coma o fin del texto
    patron <- paste0("(^|,\\s*)\\Q", pares$texto[i], "\\E(?=\\s*(,|$))")
    hit <- !is.na(resto) & str_detect(resto, patron)
    marcas[[pares$clave[i]]][hit] <- 1
    resto[hit] <- str_replace(resto[hit], patron, ",")
  }
  resto <- str_replace_all(resto, "(,\\s*)+", ", ")
  resto <- str_replace_all(resto, "^[\\s,]+|[\\s,]+$", "")
  resto[!is.na(resto) & resto == ""] <- NA
  pref <- str_extract(col, "^[^_]+")
  for (k in names(opciones)) {
    v <- marcas[[k]]; v[sin_resp] <- NA
    d[[paste0(pref, "_", k)]] <<- v
  }
  d[[paste0(pref, "_texto_libre")]] <<- resto
  sum(!is.na(resto))
}
for (col in names(MULTI)) {
  n_libre <- expandir(col, MULTI[[col]])
  registrar("Selección múltiple", col,
            sprintf("Se separa en columnas 0/1 (%d opciones) y se aparta el texto libre en %s_texto_libre.",
                    length(MULTI[[col]]), str_extract(col, "^[^_]+")),
            sprintf("Forms guarda todas las opciones en una celda. Vacío = no respondió (no se asume 0). Registros con texto libre: %d (sin recodificar).", n_libre),
            sum(!is.na(d[[col]])), "Objetiva",
            "Mismo resultado; se procesa por opción en lugar de por fila")
}
table(P11_nutricionista = d$P11_nutricionista, useNA = "ifany")

# · Grilla P13 (prevención / rehabilitación por profesional) --------------
# ---- grilla-p13 ----
P13 <- c("kinesiologo", "psicologo", "nutricionista", "psiquiatria", "medico", "prof_ef", "otro", "ninguno")
for (p in P13) {
  s <- coalesce(d[[paste0("P13_", p)]], "")
  d[[paste0("P13_", p, "_prev")]]  <- as.numeric(str_detect(s, "Prevención"))
  d[[paste0("P13_", p, "_rehab")]] <- as.numeric(str_detect(s, "Rehabilitación"))
}
d$P13_respondio_algo <- rowSums(!is.na(d[paste0("P13_", P13)])) > 0
for (p in P13) for (k in c("prev", "rehab")) d[[paste0("P13_", p, "_", k)]][!d$P13_respondio_algo] <- NA
registrar("Selección múltiple", "P13 (grilla)", "Se crean columnas 0/1 de prevención y rehabilitación por profesional.",
          "Una fila puede tener ambas marcas. Sin ninguna marca en toda la grilla queda vacío.",
          sum(d$P13_respondio_algo), "Objetiva")

# Controles de consistencia (marcas I01 a I24) --------------------------
# ---- consistencia ----
no_vacio <- function(v) !is.na(d[[v]])
p13_sin_ninguno <- paste0("P13_", setdiff(P13, "ninguno"))
CHECKS <- list(
  I01_P10no_con_P11 = list(es(d$U_P10_acompanamiento, "No") & no_vacio("P11_prof_acomp"),
                           "Dice no tener acompañamiento (P10) pero indica profesionales (P11)"),
  I02_P10si_sin_P11 = list(es(d$U_P10_acompanamiento, "Sí") & !no_vacio("P11_prof_acomp"),
                           "Dice tener acompañamiento (P10) pero no indica cuáles (P11)"),
  I03_P10no_con_P12 = list(es(d$U_P10_acompanamiento, "No") & no_vacio("P12_seguridad"),
                           "Responde P12 (resultado de las consultas) sin tener acompañamiento"),
  I04_P14_si_y_no = list(es(d$P14_lesion, "Sí, No"), "Marcó 'Sí' y 'No' a la vez en lesión (P14)"),
  I05_P14no_con_P15 = list(es(d$U_P14_lesion, "No") & no_vacio("P15_modifico"),
                           "Dice no haber tenido lesión (P14) pero responde si la lesión modificó su actividad (P15)"),
  I06_P14si_sin_P15 = list(es(d$U_P14_lesion, "Sí") & !no_vacio("P15_modifico"), "Tuvo lesión pero no responde P15"),
  I07_P16no_con_P17 = list(es(d$U_P16_medidas, "No") & no_vacio("P17_medidas_cuales"),
                           "Dice no tomar medidas preventivas (P16) pero indica cuáles (P17)"),
  I08_P16si_sin_P17 = list(es(d$U_P16_medidas, "Sí") & !no_vacio("P17_medidas_cuales"),
                           "Dice tomar medidas preventivas (P16) pero no indica cuáles (P17)"),
  I09_P20no_con_P21 = list(es(d$U_P20_salud_mental, "No") & no_vacio("P21_con_quien"),
                           "Dice no trabajar su salud mental (P20) pero indica con quién (P21)"),
  I10_P20no_con_P22 = list(es(d$U_P20_salud_mental, "No") & no_vacio("P22_motivo_psico"),
                           "Dice no trabajar su salud mental (P20) pero indica motivo de consulta psicológica (P22)"),
  I11_P20si_sin_P21 = list(es(d$U_P20_salud_mental, "Sí") & !no_vacio("P21_con_quien"),
                           "Trabaja su salud mental pero no indica con quién (P21)"),
  I12_P24supl_no_con_P25 = list(es(d$U_P24_suplementos, "No") & no_vacio("P25_suplementos_cuales"),
                                "No planifica suplementos (P24) pero indica cuáles consume (P25)"),
  I13_P24supl_no_con_P26 = list(es(d$U_P24_suplementos, "No") & no_vacio("P26_indicado_por"),
                                "No planifica suplementos (P24) pero indica quién se los indicó (P26)"),
  I14_sin_entrenador_con_P06_P07 = list(es(d$P04_modalidad, "Solo, sin entrenador") &
                                          (no_vacio("P06_entren_progresivo") | no_vacio("P07_entren_integral")),
                                        "Entrena sola sin entrenador (P04) pero evalúa a su entrenador (P06/P07)"),
  I15_P13_ninguno_y_profesional = list(no_vacio("P13_ninguno") & rowSums(!is.na(d[p13_sin_ninguno])) > 0,
                                       "En P13 marca 'Ninguno' y también algún profesional"),
  I16_P13_ninguno_marcado = list(no_vacio("P13_ninguno"),
                                 "Marcó prevención/rehabilitación en la fila 'Ninguno' de P13 (respuesta ambigua por diseño de la grilla)"),
  I17_P19_ninguno_y_profesional = list(es(d$P19_ninguno, 1) &
                                         alguno_1(d, paste0("P19_", c("kinesiologo", "psicologo", "nutricionista", "psiquiatra", "medico", "prof_ef", "otro"))),
                                       "En P19 marca 'Ninguno' y también algún profesional"),
  I18_P05_ninguna_y_otra = list(es(d$P05_ninguna, 1) & alguno_1(d, c("P05_redes", "P05_app", "P05_smartwatch", "P05_ia")),
                                "En P05 marca 'Ninguna de las anteriores' y también otra opción"),
  I19_P10si_P19ninguno = list(es(d$U_P10_acompanamiento, "Sí") & es(d$P19_ninguno, 1),
                              "Dice tener acompañamiento (P10) pero en P19 dice no trabajar con ningún profesional"),
  I20_P10no_P19profesional = list(es(d$U_P10_acompanamiento, "No") &
                                    alguno_1(d, paste0("P19_", c("kinesiologo", "psicologo", "nutricionista", "psiquiatra", "medico"))),
                                  "Dice no tener acompañamiento (P10) pero en P19 indica trabajar con un profesional de la salud"),
  I21_P01_alcohol_si_y_no = list(es(d$P01_alcohol_ocasional, "SÍ, No"), "Marcó 'Sí' y 'No' en consumo ocasional de alcohol"),
  I22_P24_alim_vacia = list(d$completo_seccion_principal & !no_vacio("P24_alimentacion"), "P24 alimentación sin responder"),
  I23_P13_vacia = list(d$completo_seccion_principal & !d$P13_respondio_algo, "No marcó nada en toda la grilla P13"),
  I24_P18_vacia = list(d$completo_seccion_principal & !no_vacio("P18_fuente_info"), "No respondió P18 (fuentes de información)"))
for (k in names(CHECKS)) d[[k]] <- as.integer(CHECKS[[k]][[1]])
DESC_CHECKS <- sapply(CHECKS, `[[`, 2)
no_suman <- c("I22_P24_alim_vacia", "I23_P13_vacia", "I24_P18_vacia", "I16_P13_ninguno_marcado")
d$n_inconsistencias <- rowSums(d[setdiff(names(CHECKS), no_suman)])
registrar("Consistencia", "I01...I24", "Se agregan marcas 0/1 de posibles inconsistencias lógicas entre preguntas.",
          "No se corrigen: quedan visibles para que el equipo decida.", sum(d$n_inconsistencias > 0), "Marca (sin corrección)")

# Duplicados exactos entre quienes completaron la sección principal
d$posible_duplicado <- as.integer(d$completo_seccion_principal & dup_todos)

# Auxiliares de la Etapa 1 (solo para verificar análisis previos; no son el índice)
P17K <- c("entrada_calor", "fortalecimiento", "elongacion", "calzado", "alimentacion", "salud_mental", "descanso")
p17cols <- paste0("P17_", P17K)
d$aux_P17_n_medidas <- ifelse(rowSums(!is.na(d[p17cols])) > 0, rowSums(d[p17cols], na.rm = TRUE), NA)
d$aux_P17_n_medidas[es(d$U_P16_medidas, "No")] <- 0
d$aux_dist_km <- as.numeric(str_replace(d$P03_dist_habitual, "km", ""))
COLS_E1 <- names(d)          # columnas al terminar la Etapa 1 (para controlar que no se modifiquen)
d_E1_copia <- d
length(COLS_E1)







# =============================================================================
# CONSTRUCCIÓN DE VARIABLES ANALÍTICAS (REPRODUCE LA ETAPA 3)
# =============================================================================

# Indicadores de selección de la muestra --------------------------------
# ---- seleccion ----

FECHA_CORTE_PILOTO <- as.POSIXct("2026-06-19 00:00:00", tz = "UTC")

nueva("SEL_piloto", b(d$marca_temporal < FECHA_CORTE_PILOTO))

# Verifica que el corte por fecha coincida con la clasificación por versión.
stopifnot(all((d$SEL_piloto == 1) == !startsWith(d$version_form, "V3")))

nueva("SEL_version_cod", as.integer(substr(d$version_form, 2, 2)))

registrar(
  seccion = "Selección",
  variables = "SEL_piloto, SEL_version_cod",
  accion = "Se marca como piloto toda respuesta anterior al 19/06/2026.",
  justificacion = "La decisión aprobada excluye el piloto del análisis principal mediante un indicador.",
  casos = sum(d$SEL_piloto),
  tipo = "Decisión aprobada"
)

# Filtros de inclusión --------------------------------------------------

crit <- function(s) {
  ifelse(s == "Cumple", 1, ifelse(startsWith(s, "No cumple"), 0, NA_real_))
}

FILTROS <- c(
  SEL_f_compite = "C_compite",
  SEL_f_calle = "C_calle",
  SEL_f_distancia = "C_distancia",
  SEL_f_km_semana = "C_km_semana",
  SEL_f_antiguedad = "C_antiguedad"
)

for (k in names(FILTROS)) {
  nueva(k, crit(d[[FILTROS[[k]]]]))
}

filtros_ok <- rowSums(d[names(FILTROS)] == 1, na.rm = TRUE) == length(FILTROS)

nueva("SEL_filtros_ok", b(filtros_ok))
nueva("SEL_completo", b(d$completo_seccion_principal))

# Criterios de edad -----------------------------------------------------

E2550 <- c(
  "25 a 33 años" = "Cumple",
  "34 a 41 años" = "Cumple",
  "42 a 50 años" = "Cumple",
  "25 a 50 años" = "Cumple",
  "25 a 34 años" = "Cumple",
  "35 a 44 años" = "Cumple",
  "45 a 54 años" = "No verificable",
  "18 a 25 años" = "No verificable",
  "55 a 60 años" = "No cumple",
  "51 años en adelante" = "No cumple"
)

E2560 <- c(
  "25 a 33 años" = "Cumple",
  "34 a 41 años" = "Cumple",
  "42 a 50 años" = "Cumple",
  "25 a 50 años" = "Cumple",
  "25 a 34 años" = "Cumple",
  "35 a 44 años" = "Cumple",
  "45 a 54 años" = "Cumple",
  "55 a 60 años" = "Cumple",
  "18 a 25 años" = "No verificable",
  "51 años en adelante" = "No verificable"
)

nueva("SEL_edad_25_50", dplyr::coalesce(unname(E2550[d$U_edad]), "Sin dato"))
nueva("SEL_edad_25_60", dplyr::coalesce(unname(E2560[d$U_edad]), "Sin dato"))

registrar(
  seccion = "Selección",
  variables = "SEL_edad_25_50, SEL_edad_25_60",
  accion = "Se crean los indicadores de edad para los criterios de 25 a 50 y de 25 a 60 años.",
  justificacion = "El criterio aprobado de 25 a 60 años se usa para la muestra principal. El criterio de 25 a 50 años se usa para sensibilidad.",
  casos = sum(d$SEL_edad_25_60 == "Cumple"),
  tipo = "Decisión aprobada",
  diferencia_python = "Ninguna. Al igual que en Python, «18 a 25 años» se marca como «No verificable»."
)

# Muestra principal y submuestras de sensibilidad -----------------------

muestra <- d$SEL_piloto == 0 &
  filtros_ok &
  d$completo_seccion_principal &
  d$SEL_edad_25_60 == "Cumple"

nueva("SEL_muestra_analitica", b(muestra))
nueva("SEL_sens_25_50_estricta", b(muestra & d$SEL_edad_25_50 == "Cumple"))
nueva(
  "SEL_sens_25_50_amplia",
  b(muestra & d$SEL_edad_25_50 %in% c("Cumple", "No verificable"))
)
nueva(
  "SEL_elegible_piloto",
  b(d$SEL_piloto == 1 & filtros_ok & d$completo_seccion_principal)
)

# Motivos de no inclusión en el orden del flujo -------------------------

f <- d[names(FILTROS)]

partes <- cbind(
  ifelse(d$SEL_piloto == 1, "Piloto (antes del 19/06/2026)", NA_character_),
  ifelse(es(f$SEL_f_compite, 0), "No entrena para competir", NA_character_),
  ifelse(es(f$SEL_f_calle, 0), "No corre carreras de calle", NA_character_),
  ifelse(es(f$SEL_f_distancia, 0), "Distancia fuera de 5-21 km", NA_character_),
  ifelse(es(f$SEL_f_km_semana, 0), "Km semanales fuera de 12-40", NA_character_),
  ifelse(es(f$SEL_f_antiguedad, 0), "Antigüedad menor a 6 meses", NA_character_),
  ifelse(
    rowSums(is.na(f)) > 0 & rowSums(f == 0, na.rm = TRUE) == 0,
    "Filtro sin dato o indeterminado",
    NA_character_
  ),
  ifelse(d$SEL_completo == 0, "No completó la sección principal", NA_character_),
  ifelse(
    d$SEL_edad_25_60 != "Cumple",
    "Edad 25-60 no verificable o sin dato",
    NA_character_
  )
)

motivos <- apply(partes, 1, function(r) paste(na.omit(r), collapse = "; "))
motivos[muestra] <- NA_character_

nueva("SEL_motivos_no_inclusion", motivos)
nueva(
  "SEL_motivo_principal",
  dplyr::na_if(stringr::str_split_fixed(motivos, "; ", 2)[, 1], "")
)

registrar(
  seccion = "Selección",
  variables = paste(
    "SEL_muestra_analitica, SEL_sens_25_50_*,",
    "SEL_elegible_piloto, SEL_motivos_*"
  ),
  accion = "Se define la muestra analítica y se marcan las dos submuestras de sensibilidad por edad.",
  justificacion = "Los indicadores conservan todos los registros y permiten aplicar los criterios aprobados.",
  casos = sum(muestra),
  tipo = "Decisión aprobada"
)

# Verificación de la muestra y recuentos --------------------------------

M <- d$SEL_muestra_analitica == 1
stopifnot(all(M == d$M205_analisis_previo))

c(
  piloto = sum(d$SEL_piloto),
  muestra = sum(M),
  estricta = sum(d$SEL_sens_25_50_estricta),
  amplia = sum(d$SEL_sens_25_50_amplia),
  elegibles_piloto = sum(d$SEL_elegible_piloto)
)


# Edad y distancia competitiva habitual ---------------------------------
# ---- edad-distancia ----
ORD_EDAD <- c("25 a 34 años" = 1, "35 a 44 años" = 2, "45 a 54 años" = 3, "55 a 60 años" = 4)
nueva("EDAD_rango_V3_ord", unname(ORD_EDAD[d$U_edad]))
nueva("EDAD_45_o_mas", ifelse(is.na(d$EDAD_rango_V3_ord), NA, as.numeric(d$EDAD_rango_V3_ord >= 3)))
KM <- c("5km" = 5, "10km" = 10, "15km" = 15, "21km" = 21)
nueva("DIST_P03_km", unname(KM[d$P03_dist_habitual]))
nueva("DIST_P03_ord", unname(c("5" = 1, "10" = 2, "15" = 3, "21" = 4)[as.character(d$DIST_P03_km)]))
nueva("DIST_P03_grupo", case_when(d$DIST_P03_km %in% c(5, 10) ~ "Corta (5-10 km)",
                                  d$DIST_P03_km %in% c(15, 21) ~ "Larga (15-21 km)", TRUE ~ NA_character_))
registrar("Distancia", "EDAD_rango_V3_ord, EDAD_45_o_mas, DIST_P03_km, DIST_P03_ord, DIST_P03_grupo",
          "Edad ordenada y marca de 45+. P03 en km, en orden 1-4 y en dos grupos (5-10 / 15-21 km).",
          "P03 es la única medida de distancia sin superposiciones. Ninguna representación se elige por resultados.",
          sum(!is.na(d$DIST_P03_km)), "Objetiva (la principal de cada hipótesis queda pendiente)")
table(P03 = d$P03_dist_habitual[M], grupo = d$DIST_P03_grupo[M])

# Indicador exploratorio de autocuidado ---------------------------------
# ---- indicador ----
sino01 <- function(x) unname(c("Sí" = 1, "No" = 0)[x])   # cualquier otro valor ('Sí, No') queda NA
AUTC <- c("AUT_C1_apto_fisico", "AUT_C2_P02_planifica_entren", "AUT_C3_P16_prevencion_lesiones",
          "AUT_C4_P24_hidratacion", "AUT_C5_P24_alimentacion", "AUT_C6_P20_salud_mental")
nueva("AUT_C1_apto_fisico", sino01(d$U_apto_fisico))
nueva("AUT_C2_P02_planifica_entren", unname(c("Regularmente" = 1, "Ocasionalmente" = 0)[d$P02_planifica]))
nueva("AUT_C3_P16_prevencion_lesiones", sino01(d$U_P16_medidas))
nueva("AUT_C4_P24_hidratacion", sino01(d$U_P24_hidratacion))
nueva("AUT_C5_P24_alimentacion", sino01(d$U_P24_alimentacion))
nueva("AUT_C6_P20_salud_mental", sino01(d$U_P20_salud_mental))
nueva("AUT_n_componentes_validos", as.numeric(rowSums(!is.na(d[AUTC]))))
# Sin datos parciales: si falta un componente, el indicador queda vacío (rowSums sin na.rm devuelve NA)
nueva("AUT_indice_exploratorio", rowSums(d[AUTC]))
# Descriptiva, fuera del indicador: cantidad de medidas de P17 solo donde P16 = Sí
n17 <- ifelse(rowSums(!is.na(d[p17cols])) > 0, rowSums(d[p17cols], na.rm = TRUE), NA)
nueva("AUT_desc_P17_n_medidas", ifelse(es(d$U_P16_medidas, "Sí"), n17, NA))
registrar("Autocuidado", "AUT_C1...AUT_C6, AUT_indice_exploratorio, AUT_n_componentes_validos, AUT_desc_P17_n_medidas",
          "Indicador provisional de 0 a 6: suma de seis conductas (1 punto cada una).",
          "Una conducta por dimensión, aplicable a todas; sin fuentes ni consulta profesional (H2). Peso igual. Solo con los seis componentes.",
          sum(!is.na(d$AUT_indice_exploratorio)), "Decisión aprobada (construir); componentes NO aprobados")
table(indice = d$AUT_indice_exploratorio[M], useNA = "ifany")

# · Versiones históricas del indicador (`HIST_`) --------------------------
# ---- historicos ----
comp <- d$completo_seccion_principal
p17_cont <- rowSums(d[p17cols], na.rm = TRUE) * !es(d$U_P16_medidas, "No")
falta17 <- es(d$U_P16_medidas, "Sí") & is.na(d$P17_medidas_cuales)
s11 <- p17_cont + es(d$U_apto_fisico, "Sí") + es(d$P02_planifica, "Regularmente") +
  es(d$U_P24_hidratacion, "Sí") + es(d$U_P24_alimentacion, "Sí")
s11[falta17 | !comp] <- NA
s7 <- p17_cont; s7[falta17 | !comp] <- NA
suma1 <- function(cols) rowSums(d[cols], na.rm = TRUE)
p11pts <- suma1(paste0("P11_", c("kinesiologo", "psicologo", "nutricionista", "psiquiatra", "medico", "prof_ef")))
p18pts <- suma1(paste0("P18_", c("medico", "kinesiologo", "psicologo", "nutricionista", "prof_ef")))
p21pts <- suma1(c("P21_psicologo_clinico", "P21_psicologo_deporte"))
p22pts <- suma1(c("P22_ansiedad", "P22_objetivo_carrera", "P22_lesiones", "P22_recursos"))
s9 <- es(d$P02_planifica, "Regularmente") + es(d$U_apto_fisico, "Sí") + es(d$U_P10_acompanamiento, "Sí") +
  (suma1(p17cols) > 0) + (suma1(paste0("P18_", c("medico", "kinesiologo", "psicologo", "nutricionista"))) > 0) +
  (p21pts > 0) + es(d$U_P24_hidratacion, "Sí") + es(d$U_P24_alimentacion, "Sí") +
  str_detect(coalesce(d$P26_indicado_por, ""), "Nutric|M[eé]dic|MEDICO|Deport|Trauma")
s9 <- as.numeric(s9); s9[!comp] <- NA
nueva("HIST_AUT_s7_P17", as.numeric(s7))
nueva("HIST_AUT_s11", as.numeric(s11))
nueva("HIST_AUT_s17", as.numeric(s11 + p11pts))
nueva("HIST_AUT_s28", as.numeric(s11 + p11pts + p18pts + p21pts + p22pts))
nueva("HIST_AUT_s9", s9)
registrar("Autocuidado (histórico)", "HIST_AUT_s7_P17, HIST_AUT_s11, HIST_AUT_s17, HIST_AUT_s28, HIST_AUT_s9",
          "Se reconstruyen las cinco versiones anteriores del puntaje (7, 11, 17, 28 y 9 puntos). No usar.",
          "No perder procesamientos históricos. Se usan exactamente las reglas que reproducían los resultados anteriores.",
          sum(comp), "Respaldo histórico",
          "Python verificaba con medias por distancia; R compara celda por celda con la columna de Python (sin cruzar con la distancia)")

# Acompañamiento profesional (P10, P11, P19) ----------------------------
# ---- acompanamiento-p11 ----
SAN11 <- c("kinesiologo", "psicologo", "nutricionista", "psiquiatra", "medico")
stopifnot(all(d$U_P10_acompanamiento %in% c("Sí", "No", NA)))   # control agregado en R
nueva("ACP_P10_autorreporte", sino01(d$U_P10_acompanamiento))

clasificar_P11 <- function(p10, resp, n_s, pef, otr) {
  NA_ <- NA_real_
  # Devuelve: general, salud, n tipos general, n tipos salud, estado (texto que explica el caso)
  if (is.na(p10)) return(list(NA_, NA_, NA_, NA_, "Sin respuesta en P10"))
  if (p10 == "Sí") {
    if (!resp) return(list(NA_, NA_, NA_, NA_, "P10 Sí, P11 vacía: sin información suficiente"))
    if (n_s > 0) return(list(1, 1, n_s + pef, n_s, paste0("P10 Sí, identifica profesional de la salud",
                                                          if (otr) " (también marca 'Otros': conteo mínimo)" else "")))
    if (pef) return(list(1, if (otr) NA_ else 0, 1, if (otr) NA_ else 0,
                         paste0("P10 Sí, solo profesor de EF", if (otr) " + 'Otros' (salud indeterminada)" else "")))
    if (otr) return(list(NA_, NA_, NA_, NA_, "P10 Sí, solo 'Otros': indeterminado"))
    return(list(NA_, NA_, NA_, NA_, "P10 Sí, P11 sin opciones reconocibles"))
  }
  # P10 = No
  if (!resp) return(list(0, 0, 0, 0, "P10 No, P11 vacía: consistente"))
  if (n_s > 0) return(list(NA_, NA_, NA_, NA_, "Contradicción: P10 No y P11 con profesional de la salud"))
  if (pef && !otr) return(list(1, 0, 1, 0, "P10 No, P11 solo profesor de EF: compatible (P10 pregunta por profesionales de la salud)"))
  if (otr && !pef) return(list(NA_, 0, NA_, 0, "P10 No, P11 solo 'Otros': salud = 0 por P10; general indeterminado"))
  list(NA_, 0, NA_, 0, "P10 No, P11 profesor de EF + 'Otros': salud = 0 por P10; general con conteo indeterminado")
}
resp11 <- !is.na(d$P11_prof_acomp)
ns11   <- ifelse(resp11, rowSums(d[paste0("P11_", SAN11)] == 1, na.rm = TRUE), 0)
pef11  <- resp11 & es(d$P11_prof_ef, 1)
otr11  <- resp11 & es(d$P11_otros, 1)
a_tabla <- function(lista) {
  data.frame(g = sapply(lista, `[[`, 1), s = sapply(lista, `[[`, 2), ng = sapply(lista, `[[`, 3),
             ns = sapply(lista, `[[`, 4), e = sapply(lista, `[[`, 5), stringsAsFactors = FALSE)
}
res11 <- a_tabla(lapply(seq_len(N_ORIG), function(i)
  clasificar_P11(d$U_P10_acompanamiento[i], resp11[i], ns11[i], pef11[i], otr11[i])))
res11[!comp, ] <- NA       # solo tiene sentido para quienes completaron la sección principal

tipo_acp <- function(g, s, ng, ns) {
  if (is.na(g) && is.na(s)) return("No determinable")
  if (!is.na(s) && s == 1 && !is.na(ng) && !is.na(ns) && ng > ns) return("Salud y profesor de EF")
  if (!is.na(s) && s == 1) return("Solo profesionales de la salud")
  if (!is.na(g) && !is.na(s) && g == 1 && s == 0) return("Solo profesor de EF")
  if (!is.na(g) && !is.na(s) && g == 0 && s == 0) return("Ninguno")
  if (!is.na(s) && s == 0 && is.na(g)) return("Sin profesionales de la salud (general indeterminado)")
  if (!is.na(g) && g == 1 && is.na(s)) return("Profesor de EF (salud indeterminada)")
  "No determinable"
}
tipos_de <- function(res) ifelse(comp, mapply(tipo_acp, res$g, res$s, res$ng, res$ns), NA)

nueva("ACP_general_P11", res11$g)
nueva("ACP_salud_P11", res11$s)
nueva("ACP_n_tipos_general_P11", res11$ng)
nueva("ACP_n_tipos_salud_P11", res11$ns)
nueva("ACP_estado_P11", res11$e)
nueva("ACP_tipo_P11", tipos_de(res11))
nueva("ACP_P11_marca_otros", b(es(d$P11_otros, 1), comp & resp11))
registrar("Acompañamiento", "ACP_P10_autorreporte, ACP_*_P11, ACP_estado_P11, ACP_tipo_P11, ACP_P11_marca_otros",
          "Se separa el acompañamiento autorreportado (P10) del identificado por profesiones (P11), general (con profesor de EF) y sanitario.",
          "Decisión aprobada: profesor de EF en la categoría general; acompañamiento sanitario aparte. 'Otros' = indeterminado; P10 No + sanitario = contradicción (vacío).",
          sum(comp & !is.na(res11$e)), "Decisión aprobada", "Misma lógica; R agrega el control de valores válidos de P10")
table(d$ACP_tipo_P11[M], useNA = "ifany")

# ---- acompanamiento-p19 ----
clasificar_P19 <- function(resp, n_s, pef, otr, nin) {
  NA_ <- NA_real_
  if (!resp) return(list(NA_, NA_, NA_, NA_, "Sin respuesta en P19"))
  if (nin && (n_s > 0 || pef || otr)) return(list(NA_, NA_, NA_, NA_, "Contradicción: 'Ninguno' junto con profesionales"))
  if (nin) return(list(0, 0, 0, 0, "Ninguno"))
  if (n_s > 0) return(list(1, 1, n_s + pef, n_s, paste0("Identifica profesional de la salud",
                                                        if (otr) " (también 'Otro': conteo mínimo)" else "")))
  if (pef) return(list(1, if (otr) NA_ else 0, 1, if (otr) NA_ else 0,
                       paste0("Solo profesor de EF", if (otr) " + 'Otro' (salud indeterminada)" else "")))
  if (otr) return(list(NA_, NA_, NA_, NA_, "Solo 'Otro': indeterminado"))
  list(NA_, NA_, NA_, NA_, "Sin opciones reconocibles")
}
resp19 <- !is.na(d$P19_trabaja_con)
res19 <- a_tabla(lapply(seq_len(N_ORIG), function(i) clasificar_P19(
  resp19[i], sum(d[i, paste0("P19_", SAN11)] == 1, na.rm = TRUE),
  es(d$P19_prof_ef[i], 1), es(d$P19_otro[i], 1), es(d$P19_ninguno[i], 1))))
res19[!comp, ] <- NA
nueva("ACP_general_P19", res19$g)
nueva("ACP_salud_P19", res19$s)
nueva("ACP_n_tipos_general_P19", res19$ng)
nueva("ACP_n_tipos_salud_P19", res19$ns)
nueva("ACP_estado_P19", res19$e)
nueva("ACP_tipo_P19", tipos_de(res19))
disc <- case_when(
  es(d$U_P10_acompanamiento, "Sí") & es(res19$s, 0) & es(res19$g, 0) ~ "P10 Sí y P19 Ninguno",
  es(d$U_P10_acompanamiento, "No") & es(res19$s, 1)                 ~ "P10 No y P19 con profesional de la salud",
  !is.na(res11$s) & !is.na(res19$s) & res11$s != res19$s           ~ "P11 y P19 difieren en salud",
  TRUE ~ "Sin discrepancia")
disc[!comp] <- NA
nueva("INC_ACP_P10_P11_P19", disc)
registrar("Acompañamiento", "ACP_*_P19, INC_ACP_P10_P11_P19",
          "Mismas variables con P19 (preguntada a todas, con opción 'Ninguno'), como alternativa de sensibilidad.",
          "P19 no depende de P10 pero no coincide con P11: sirve como sensibilidad, no como corrección. Ninguna pregunta prevalece.",
          sum(!is.na(disc) & disc != "Sin discrepancia"), "Estadística (sensibilidad)")
table(d$INC_ACP_P10_P11_P19[M])


# Prevención, rehabilitación y lesión (P13, P14, P15) -------------------
# ---- prevencion-lesion ----
SAN13 <- c("kinesiologo", "psicologo", "nutricionista", "psiquiatria", "medico")
grid  <- d$P13_respondio_algo
nin13 <- !is.na(d$P13_ninguno)
any13  <- function(lista, k) rowSums(d[paste0("P13_", lista, "_", k)], na.rm = TRUE) > 0
marc13 <- function(lista) rowSums(!is.na(d[paste0("P13_", lista)])) > 0
pyr <- function(lista, nombre_grupo) {
  pv <- any13(lista, "prev"); rh <- any13(lista, "rehab")
  hay <- marc13(lista); otro <- !is.na(d$P13_otro)
  tipo <- case_when(pv & rh ~ "Prevención y rehabilitación", pv ~ "Solo prevención", rh ~ "Solo rehabilitación",
                    TRUE ~ paste0("Ningún profesional (", nombre_grupo, ")"))
  valido <- comp & grid & !(nin13 & (hay | otro))     # grilla respondida y sin 'Ninguno' contradictorio
  indet  <- valido & !hay & otro                      # solo 'Otro': no se sabe si es de este grupo
  tipo[!valido] <- NA
  tipo[indet] <- "Indeterminado (solo 'Otro')"
  v <- valido & !indet
  list(prev = b(pv, v), rehab = b(rh, v), tipo = tipo, v = v)
}
ps <- pyr(SAN13, "salud")
pg <- pyr(c(SAN13, "prof_ef"), "salud ni profesor de EF")
nueva("PYR_salud_prevencion", ps$prev)
nueva("PYR_salud_rehabilitacion", ps$rehab)
nueva("PYR_salud_tipo", ps$tipo)
nueva("PYR_general_prevencion", pg$prev)
nueva("PYR_general_rehabilitacion", pg$rehab)
nueva("PYR_general_tipo", pg$tipo)
nueva("PYR_n_prof_salud", ifelse(ps$v, rowSums(!is.na(d[paste0("P13_", SAN13)])), NA))
est13 <- case_when(!comp ~ NA_character_,
                   !grid ~ "Grilla vacía (sin respuesta)",
                   nin13 & (marc13(c(SAN13, "prof_ef")) | !is.na(d$P13_otro)) ~ "Contradicción: 'Ninguno' junto con profesionales",
                   nin13 ~ "Solo fila 'Ninguno' (se interpreta como ningún profesional)",
                   !marc13(c(SAN13, "prof_ef")) & !is.na(d$P13_otro) ~ "Solo fila 'Otro' (indeterminado)",
                   TRUE ~ "Profesionales identificados")
nueva("PYR_estado_P13", est13)
nueva("PYR_marca_otro", b(!is.na(d$P13_otro), comp & grid))
registrar("Prevención y rehabilitación", "PYR_*",
          "Se resume P13 por participante: prevención, rehabilitación y combinación, para salud y para salud + profesor de EF.",
          "Contar personas y no menciones. 'Ninguno' solo = ningún profesional; con profesionales = contradicción (vacío); solo 'Otro' = indeterminado.",
          sum(comp & ps$v), "Estadística (a validar)")

les <- unname(c("Sí" = 1, "No" = 0)[d$U_P14_lesion])
nueva("LES_P14_lesion", ifelse(comp, les, NA))
p15 <- str_trim(d$P15_modifico)
p15p <- case_when(es(les, 1) ~ p15,
                  es(les, 0) ~ "No corresponde (sin lesión)",
                  !is.na(d$U_P14_lesion) ~ "Indeterminado (P14 ambigua)",
                  TRUE ~ NA_character_)
nueva("LES_P15_modifico_proc", ifelse(comp, p15p, NA))
nueva("LES_modifico_actividad", ifelse(comp, unname(c("Sí" = 1, "Suspendí temporalmente la actividad" = 1, "No" = 0)[p15p]), NA))
rehab_any <- any13(c(SAN13, "prof_ef", "otro"), "rehab")
nueva("INC_rehab_sin_lesion", b(rehab_any & es(les, 0), comp & grid & !is.na(les)))
registrar("Lesión", "LES_P14_lesion, LES_P15_modifico_proc, LES_modifico_actividad, INC_rehab_sin_lesion",
          "P14 se codifica 1/0; P15 solo si hubo lesión; el resto 'No corresponde'. 'Sí, No' en P14 no se resuelve.",
          "P15 no tenía salto lógico. 'Suspendí temporalmente' se cuenta como modificación de la actividad.",
          sum(comp), "Objetiva / estadística")
table(d$PYR_salud_tipo[M], useNA = "ifany")

# Running team y fuentes de información (P04, P06, P07, P18, P21, P26) ---
# ---- fuentes ----
nueva("RT_P04_pertenece", b(es(d$P04_modalidad, "En un Running Team"), comp & !is.na(d$P04_modalidad)))
nueva("RT_P04_modalidad_cod", ifelse(comp, unname(c("En un Running Team" = 1, "Solo con entrenador personal" = 2,
                                                    "Solo, sin entrenador" = 3)[d$P04_modalidad]), NA))
for (q in c("P06_entren_progresivo", "P07_entren_integral")) {
  s <- d[[paste0("U_", q)]]
  s[es(d$P04_modalidad, "Solo, sin entrenador")] <- "No corresponde (sin entrenador en P04)"
  nueva(paste0("APL_", q), ifelse(comp, s, NA))
}
registrar("Running team", "RT_P04_pertenece, RT_P04_modalidad_cod, APL_P06_entren_progresivo, APL_P07_entren_integral",
          "Pertenencia a running team y P06/P07 'No corresponde' si entrena sin entrenador.",
          "P06 y P07 preguntan por 'tu entrenador'. Se asume que el running team tiene entrenador (no se preguntó).",
          sum(comp), "Estadística (a validar)")

r18 <- comp & !is.na(d$P18_fuente_info)
nueva("FUE_P18_rt_o_coach", b(es(d$P18_running_team, 1) | es(d$P18_coach, 1), r18))
nueva("FUE_P18_salud", b(alguno_1(d, c("P18_medico", "P18_kinesiologo", "P18_psicologo", "P18_nutricionista")), r18))
nueva("FUE_P18_otras", b(es(d$P18_internet, 1) | es(d$P18_chatgpt, 1) | !is.na(d$P18_texto_libre), r18))
registrar("Fuentes", "FUE_P18_rt_o_coach, FUE_P18_salud, FUE_P18_otras",
          "Se resume P18 por participante. Las menciones individuales (P18_*) ya existían.",
          "Contar personas. El profesor de EF de P18 no se asume igual al entrenador. Denominador: quienes respondieron P18.",
          sum(r18), "Estadística (a validar)")

apl21  <- comp & es(d$U_P20_salud_mental, "Sí") & !is.na(d$P21_con_quien)
tl21   <- coalesce(d$P21_texto_libre, "")
salud21 <- es(d$P21_psicologo_clinico, 1) | es(d$P21_psicologo_deporte, 1) | str_detect(tl21, "Psiquiatra")
otras21 <- str_trim(tl21) != "" & !str_detect(tl21, "Psiquiatra")
nueva("FUE_P21_aplica", ifelse(!comp, NA, as.numeric(es(d$U_P20_salud_mental, "Sí"))))
nueva("FUE_P21_entrenador", b(es(d$P21_entrenador, 1), apl21))
nueva("FUE_P21_salud", b(salud21, apl21))
nueva("FUE_P21_coach_mental", b(es(d$P21_coach_mental, 1), apl21))
nueva("FUE_P21_otras", b(otras21, apl21))
registrar("Fuentes", "FUE_P21_*", "P21 se procesa solo entre quienes respondieron Sí en P20 (pregunta filtro).",
          "P21 dice 'Si tu respuesta es afirmativa'. 'Psiquiatra' escrito en Otros cuenta como profesional de la salud.",
          sum(apl21), "Estadística (a validar)")



# P26: fuentes de indicación de suplementos -----------------------------
# Orden del mapa: entrenador, compañeros del RT, salud, otra persona, categoría.

P26_MAPA <- list(
  "Nutricionista"               = list(0, 0, 1, 0, "Nutricionista"),
  "Médico"                      = list(0, 0, 1, 0, "Médico"),
  "Entrenador/a"                = list(1, 0, 0, 0, "Entrenador/a"),
  "Compañeros del Running Team" = list(0, 1, 0, 0, "Compañeros del running team"),
  "MEDICO, PROFESOR"            = list(NA, 0, 1, 0, "Médico + 'profesor' (no se sabe si es el entrenador)"),
  "Deportologo"                 = list(0, 0, 1, 0, "Médico (deportólogo, escrito en Otro)"),
  "Traumatólogo - Nutricionista" = list(0, 0, 1, 0, "Médico y nutricionista (escrito en Otro)"),
  "Amiga que tambien consume"   = list(0, 0, 0, 1, "Otra persona (amiga)"),
  "Marido"                      = list(0, 0, 0, 1, "Otra persona (familiar)"),
  "No lo fue"                   = list(0, 0, 0, 0, "Nadie (sin indicación)")
)

p26 <- stringr::str_trim(d$U_P26_indicado_por)
desconocidos <- setdiff(unique(na.omit(p26[comp])), names(P26_MAPA))

if (length(desconocidos) > 0L) {
  stop(
    "Textos de P26 sin regla: ", paste(desconocidos, collapse = " | "),
    call. = FALSE
  )
}

r26 <- comp & !is.na(p26)

m26 <- function(i) {
  v <- sapply(p26, function(x) {
    if (!is.na(x) && x %in% names(P26_MAPA)) {
      P26_MAPA[[x]][[i]]
    } else {
      NA
    }
  })
  v <- unname(v)
  v[!r26] <- NA
  v
}

nueva("FUE_P26_cat", as.character(m26(5)))
nueva("FUE_P26_entrenador", as.numeric(m26(1)))
nueva("FUE_P26_companeros_rt", as.numeric(m26(2)))

e26 <- d$FUE_P26_entrenador
c26 <- d$FUE_P26_companeros_rt
rt26 <- ifelse(
  es(e26, 1) | es(c26, 1),
  1,
  ifelse(es(e26, 0) & es(c26, 0), 0, NA_real_)
)
rt26[!r26] <- NA_real_

nueva("FUE_P26_rt_o_entrenador", rt26)
nueva("FUE_P26_salud", as.numeric(m26(3)))

registrar(
  seccion = "Fuentes",
  variables = "FUE_P26_*",
  accion = paste(
    "Recodificación de P26:",
    paste0(
      "'", names(P26_MAPA), "' → ", sapply(P26_MAPA, `[[`, 5),
      collapse = "; "
    )
  ),
  justificacion = paste(
    "La lista cerrada clasifica las respuestas reconocidas.",
    "La mención «PROFESOR» deja indeterminada la marca de entrenador.",
    "El denominador incluye a quienes respondieron P26."
  ),
  casos = sum(r26),
  tipo = "Estadística (a validar)"
)

c(
  P18_rt_coach = sum(d$FUE_P18_rt_o_coach[M], na.rm = TRUE),
  P18_respondieron = sum(!is.na(d$FUE_P18_rt_o_coach[M])),
  P21_entrenador = sum(d$FUE_P21_entrenador[M], na.rm = TRUE),
  P21_denominador = sum(!is.na(d$FUE_P21_entrenador[M]))
)




# Tipología de inconsistencias ------------------------------------------
# ---- inconsistencias ----

TIPO_INC <- list(
  INC_n_contradicciones = c(
    "I04_P14_si_y_no", "INC_P10no_P11_salud", "I07_P16no_con_P17",
    "I09_P20no_con_P21", "I15_P13_ninguno_y_profesional",
    "I17_P19_ninguno_y_profesional", "I18_P05_ninguna_y_otra",
    "I19_P10si_P19ninguno", "I20_P10no_P19profesional",
    "I21_P01_alcohol_si_y_no"
  ),
  INC_n_no_corresponde = c(
    "I03_P10no_con_P12", "I05_P14no_con_P15",
    "I14_sin_entrenador_con_P06_P07", "I10_P20no_con_P22"
  ),
  INC_n_omisiones = c(
    "I02_P10si_sin_P11", "I06_P14si_sin_P15",
    "I08_P16si_sin_P17", "I11_P20si_sin_P21"
  ),
  INC_n_ambiguas = c(
    "INC_P10no_P11_otros_o_ef", "I12_P24supl_no_con_P25",
    "I13_P24supl_no_con_P26", "I16_P13_ninguno_marcado",
    "INC_rehab_sin_lesion"
  ),
  INC_n_faltantes = c(
    "I22_P24_alim_vacia", "I23_P13_vacia", "I24_P18_vacia"
  )
)

NOMBRE_TIPO <- c(
  INC_n_contradicciones = "Contradicción real",
  INC_n_no_corresponde = "Respuesta a pregunta que no correspondía",
  INC_n_omisiones = "Omisión en pregunta de seguimiento",
  INC_n_ambiguas = "Ambigua o compatible",
  INC_n_faltantes = "Dato faltante"
)


# Revisar las columnas necesarias ---------------------------------------

marcas_p11 <- c("INC_P10no_P11_salud", "INC_P10no_P11_otros_o_ef")
columnas_tipo <- unique(unlist(TIPO_INC, use.names = FALSE))

reconstruir_rehab <- !"INC_rehab_sin_lesion" %in% names(d)

columnas_previas <- c(
  setdiff(columnas_tipo, marcas_p11),
  "U_P10_acompanamiento",
  "P11_prof_acomp",
  paste0("P11_", SAN11)
)

if (reconstruir_rehab) {
  cols_rehab <- paste0(
    "P13_",
    c(
      "kinesiologo", "psicologo", "nutricionista", "psiquiatria",
      "medico", "prof_ef", "otro"
    ),
    "_rehab"
  )
  
  columnas_previas <- c(
    setdiff(columnas_previas, "INC_rehab_sin_lesion"),
    cols_rehab,
    "P13_respondio_algo",
    "U_P14_lesion"
  )
}

faltan <- setdiff(columnas_previas, names(d))

if (length(faltan) > 0L) {
  stop(
    "Faltan columnas en d: ", paste(faltan, collapse = ", "),
    call. = FALSE
  )
}

# Reconstruir la marca de rehabilitación sin lesión si falta -------------

if (reconstruir_rehab) {
  rehab_any <- rowSums(d[cols_rehab], na.rm = TRUE) > 0L
  
  valido_rehab <- comp &
    d$P13_respondio_algo &
    (d$U_P14_lesion %in% c("Sí", "No"))
  
  d[["INC_rehab_sin_lesion"]] <- b(
    rehab_any & es(d$U_P14_lesion, "No"),
    valido_rehab
  )
}

# Distinguir si P11 identifica a un profesional de la salud -------------

p10_no <- es(d$U_P10_acompanamiento, "No")
p11_salud <- alguno_1(d, paste0("P11_", SAN11))
resp11 <- !is.na(d$P11_prof_acomp)

d[["INC_P10no_P11_salud"]] <- b(p10_no & p11_salud, comp)
d[["INC_P10no_P11_otros_o_ef"]] <- b(p10_no & resp11 & !p11_salud, comp)

# Recalcular los cinco conteos, incluidos los de un intento parcial ------

for (nm in names(TIPO_INC)) {
  conteo <- rowSums(d[TIPO_INC[[nm]]], na.rm = TRUE)
  d[[nm]] <- ifelse(comp, conteo, NA_real_)
}

registrar(
  seccion = "Inconsistencias",
  variables = "INC_P10no_P11_*, INC_n_*",
  accion = "Se agrupan las marcas de consistencia en cinco tipos y se divide I01 en dos.",
  justificacion = paste(
    "En la muestra analítica, 9 de los 10 casos de I01 no contradicen la redacción de P10.",
    "Entre quienes respondieron la sección principal, son 9 de 12.",
    "Se conservan las respuestas originales."
  ),
  casos = sum(comp),
  tipo = "Estadística (a validar)"
)

sapply(names(TIPO_INC), function(nm) sum(d[[nm]][M] > 0))

COLS_E3 <- setdiff(names(d), "R_AUT_indice_sin_C6")
c(columnas_hasta_etapa3 = length(COLS_E3))



# Revisión crítica del indicador de autocuidado -------------------------
# ---- indicador-alternativa ----

componentes_sin_c6 <- c(
  "AUT_C1_apto_fisico",
  "AUT_C2_P02_planifica_entren",
  "AUT_C3_P16_prevencion_lesiones",
  "AUT_C4_P24_hidratacion",
  "AUT_C5_P24_alimentacion"
)

faltan_aut <- setdiff(componentes_sin_c6, names(d))

if (length(faltan_aut) > 0L) {
  stop(
    "Faltan componentes del indicador en d: ",
    paste(faltan_aut, collapse = ", "),
    call. = FALSE
  )
}

# El puntaje queda en NA si falta alguno de los cinco componentes.
d[["R_AUT_indice_sin_C6"]] <- rowSums(
  d[componentes_sin_c6],
  na.rm = FALSE
)

casos_sin_c6 <- sum(!is.na(d$R_AUT_indice_sin_C6))

pasos_sin_c6 <- which(vapply(REG, function(paso) {
  identical(paso$seccion, "Autocuidado (R)") &&
    identical(paso$variables, "R_AUT_indice_sin_C6")
}, logical(1)))

if (length(pasos_sin_c6) == 0L) {
  registrar(
    seccion = "Autocuidado (R)",
    variables = "R_AUT_indice_sin_C6",
    accion = "Se calcula una alternativa de sensibilidad de 0 a 5 con la suma de C1 a C5.",
    justificacion = paste(
      "C6 corresponde a salud mental (P20) y está pendiente de revisión",
      "conceptual (N.º 4 de la Etapa 3). La alternativa se definió antes",
      "de cruzar el indicador con la distancia."
    ),
    casos = casos_sin_c6,
    tipo = "Propuesta (requiere validación del equipo)",
    diferencia_python = "Variable adicional de la versión en R."
  )
} else {
  for (paso in pasos_sin_c6) {
    REG[[paso]]$casos_afectados <- casos_sin_c6
  }
}

# Distribución del puntaje en la muestra analítica ----------------------

table(
  R_AUT_indice_sin_C6 = d$R_AUT_indice_sin_C6[M],
  useNA = "ifany"
)

c(columnas_finales = ncol(d))




# Revisión crítica del procesamiento de Python --------------------------
# ---- revision-critica ----

en_muestra_rev <- d[["SEL_muestra_analitica"]] %in% 1L
seccion_principal_rev <- !is.na(d[["P03_dist_habitual"]])

w <- d[en_muestra_rev, , drop = FALSE]
rev <- list()

profesiones_salud_comunes <- c(
  "kinesiologo", "psicologo", "nutricionista", "medico"
)

# 1. P10 = No y P11 respondida sin opciones reconocidas.
cols_p11_salud <- paste0(
  "P11_", c(profesiones_salud_comunes, "psiquiatra")
)
p11_con_salud <- rowSums(d[cols_p11_salud] == 1, na.rm = TRUE) > 0L

rev$p11_sin_opciones_p10no <- sum(
  seccion_principal_rev &
    (d[["U_P10_acompanamiento"]] %in% "No") &
    !is.na(d[["P11_prof_acomp"]]) &
    !p11_con_salud &
    !(d[["P11_prof_ef"]] %in% 1L) &
    !(d[["P11_otros"]] %in% 1L)
)

# 2. P13: «Ninguno» junto con profesor de EF como único profesional.
cols_p13_salud <- paste0(
  "P13_", c(profesiones_salud_comunes, "psiquiatria")
)
p13_con_salud <- rowSums(!is.na(d[cols_p13_salud])) > 0L

rev$pyr_ninguno_ef <- sum(
  seccion_principal_rev &
    !is.na(d[["P13_ninguno"]]) &
    !is.na(d[["P13_prof_ef"]]) &
    !p13_con_salud &
    is.na(d[["P13_otro"]])
)

# 3. P21: «Psiquiatra» junto con texto adicional.
aplica_p21_rev <- seccion_principal_rev &
  (d[["U_P20_salud_mental"]] %in% "Sí") &
  !is.na(d[["P21_con_quien"]])

texto_p21_rev <- dplyr::coalesce(d[["P21_texto_libre"]], "")
patron_psiq <- "\\bPsiquiatra\\b"
resto_p21 <- stringr::str_remove_all(texto_p21_rev, patron_psiq)

rev$p21_psiq_y_otro <- sum(
  aplica_p21_rev &
    stringr::str_detect(texto_p21_rev, patron_psiq) &
    stringr::str_detect(resto_p21, "[[:alnum:]]")
)

# 4. Los estados «OK» de Python se revisan en la tabla de la sección 6.

# Comparar la tipología vigente con una alternativa en la muestra.
alt_contra <- setdiff(
  TIPO_INC$INC_n_contradicciones,
  c("I09_P20no_con_P21", "I19_P10si_P19ninguno", "I20_P10no_P19profesional")
)

rev$contra_actual <- sum(w[["INC_n_contradicciones"]] > 0)
rev$contra_alternativa <- sum(rowSums(w[alt_contra], na.rm = TRUE) > 0)

rev$I09_en_muestra <- sum(w[["I09_P20no_con_P21"]])
rev$I10_en_muestra <- sum(w[["I10_P20no_con_P22"]])
rev$I19_I20_en_muestra <- sum(
  w[["I19_P10si_P19ninguno"]] | w[["I20_P10no_P19profesional"]]
)

estado_p11_solo_ef <- paste(
  "P10 No, P11 solo profesor de EF:",
  "compatible (P10 pregunta por profesionales de la salud)"
)

rev$P10no_solo_EF <- sum(w[["ACP_estado_P11"]] %in% estado_p11_solo_ef)
rev$P10si_solo_EF <- sum(
  (w[["ACP_P10_autorreporte"]] %in% 1L) &
    (w[["ACP_tipo_P11"]] %in% "Solo profesor de EF")
)

rev$con_dato_faltante <- sum(w[["INC_n_faltantes"]] > 0)

unlist(rev)








# =============================================================================
# CONTROL DE CALIDAD
# =============================================================================
# ---- control-calidad ----

QC <- list()

qc <- function(grupo, control, esperado, observado, ok = NA, comentario = "") {
  QC[[length(QC) + 1L]] <<- data.frame(
    grupo = grupo,
    control = control,
    esperado = as.character(esperado),
    observado = as.character(observado),
    resultado = if (is.na(ok)) "Informativo" else if (isTRUE(ok)) "OK" else "REVISAR",
    comentario = comentario,
    stringsAsFactors = FALSE
  )
}

w <- d[d[["SEL_muestra_analitica"]] %in% 1L, , drop = FALSE]

frec <- function(x) {
  t <- table(x, useNA = "ifany")
  paste0(names(t), ": ", as.integer(t), collapse = "; ")
}

# Conservación ----------------------------------------------------------

qc(
  "Conservación", "Registros antes y después del procesamiento",
  N_ORIG, nrow(d), nrow(d) == N_ORIG
)

id_esperado <- sprintf("R%04d", seq_len(N_ORIG) + 1L)

qc(
  "Conservación", "ID único y correspondiente a la fila del Excel original",
  paste(N_ORIG, "distintos"),
  length(unique(d[["ID"]][!is.na(d[["ID"]])])),
  identical(d[["ID"]], id_esperado)
)

RUTA_ENCUESTA_ORIGINAL <- file.path(
  RUTA_PROYECTO, "Encuesta (respuestas) (1).xlsx"
)
tipos_originales <- c("date", rep("text", 62L), "numeric", "numeric")

relectura <- readxl::read_excel(
  RUTA_ENCUESTA_ORIGINAL,
  sheet = "Respuestas de formulario 1",
  col_types = tipos_originales,
  trim_ws = FALSE,
  .name_repair = "minimal"
)

iguales <- nrow(relectura) == nrow(d) &&
  ncol(relectura) == length(CORTOS) &&
  all(mapply(identical, d[CORTOS], relectura, USE.NAMES = FALSE))

qc(
  "Conservación", "Las 65 columnas originales conservan valores, tipos y orden de filas",
  "Sí", ifelse(iguales, "Sí", "No"), iguales
)

e1_iguales <- all(mapply(
  identical, d[COLS_E1], d_E1_copia[COLS_E1], USE.NAMES = FALSE
))

qc(
  "Conservación", "Las columnas de la Etapa 1 se conservan en la Etapa 3",
  "Sí", ifelse(e1_iguales, "Sí", "No"), e1_iguales
)

nombres_repetidos <- sum(duplicated(names(d)))

qc(
  "Conservación", "Ningún nombre de columna repetido",
  0, nombres_repetidos, nombres_repetidos == 0L
)

cols_e3_qc <- setdiff(COLS_E3, "R_AUT_indice_sin_C6")

qc(
  "Conservación", "Columnas: 1 ID + 65 originales + Etapa 1 + Etapa 3 + R",
  "-",
  sprintf(
    "1 + 65 + %d + %d + %d = %d",
    length(COLS_E1) - 66L,
    length(setdiff(cols_e3_qc, COLS_E1)),
    length(setdiff(names(d), cols_e3_qc)),
    ncol(d)
  )
)

# Correspondencia entre respuestas originales y transformadas -----------

clave_sino <- function(x) {
  stringr::str_replace_all(stringr::str_to_upper(x), "Í", "I")
}

corr_sino <- all(vapply(SINO, function(v) {
  original <- norm_txt(d[[v]])
  unificada <- d[[paste0("U_", v)]]
  
  if (v == "P12_seguridad") {
    conservar <- !(d[["U_P10_acompanamiento"]] %in% "No")
    original <- original[conservar]
    unificada <- unificada[conservar]
  }
  
  identical(clave_sino(original), clave_sino(unificada))
}, logical(1)))

qc(
  "Correspondencia",
  "Cada U_* Sí/No coincide con su original salvo normalización y saltos aplicables",
  "Sí", ifelse(corr_sino, "Sí", "No"), corr_sino
)

corr_multi <- all(vapply(names(MULTI), function(col) {
  prefijo <- sub("_.*$", "", col)
  columnas_01 <- paste0(prefijo, "_", names(MULTI[[col]]))
  vacia_original <- is.na(norm_txt(d[[col]]))
  
  all(vapply(columnas_01, function(v) {
    identical(vacia_original, is.na(d[[v]]))
  }, logical(1)))
}, logical(1)))

qc(
  "Correspondencia",
  "Selección múltiple: todas las marcas 0/1 quedan vacías exactamente en las filas sin respuesta",
  "Sí", ifelse(corr_multi, "Sí", "No"), corr_multi
)

errores_p15 <- sum(
  (d[["U_P14_lesion"]] %in% "No") &
    !(d[["U_P15_modifico"]] %in% "No corresponde (sin lesión en P14)")
)

qc(
  "Correspondencia", "U_P15: con P14 = No siempre «No corresponde»",
  0, errores_p15, errores_p15 == 0L
)

km_qc <- c("5km" = 5, "10km" = 10, "15km" = 15, "21km" = 21)
dist_esperada <- unname(km_qc[w[["P03_dist_habitual"]]])
dist_observada <- w[["DIST_P03_km"]]

errores_dist <- sum(
  is.na(dist_esperada) | is.na(dist_observada) | dist_esperada != dist_observada
)

qc(
  "Correspondencia", "P03 coincide fila por fila con DIST_P03_km en la muestra",
  0, errores_dist, errores_dist == 0L
)

do.call(rbind, QC)












# Frecuencias recodificadas ---------------------------------------------

en_muestra_qc <- d[["SEL_muestra_analitica"]] %in% 1L
w <- d[en_muestra_qc, , drop = FALSE]

qc_num <- function(grupo, control, esperado, observado, comentario = "") {
  qc(grupo, control, esperado, observado, isTRUE(observado == esperado), comentario)
}

qc_niveles <- function(control, x, niveles, esperados) {
  observados <- vapply(niveles, function(nivel) {
    if (is.na(nivel)) sum(is.na(x)) else sum(x %in% nivel)
  }, integer(1))
  
  qc(
    "Frecuencias",
    control,
    paste(esperados, collapse = " / "),
    paste(observados, collapse = " / "),
    all(observados == esperados) && sum(observados) == length(x)
  )
}

qc_niveles(
  "Versión del formulario: V1 / V2 / V3",
  d[["version_form"]],
  c("V1 (27/05-09/06)", "V2 (11/06-18/06)", "V3 (19/06-01/10)"),
  c(14L, 133L, 668L)
)

qc("Frecuencias", "U_tipo (base completa)", "-", frec(d[["U_tipo"]]))
qc("Frecuencias", "U_dist_rango (base completa)", "-", frec(d[["U_dist_rango"]]))

qc_niveles(
  "U_P10_acompanamiento: Sí / No (muestra)",
  w[["U_P10_acompanamiento"]], c("Sí", "No"), c(157L, 48L)
)

qc_niveles(
  "P03 en la muestra: 5 / 10 / 15 / 21 km",
  w[["DIST_P03_km"]], c(5, 10, 15, 21), c(22L, 110L, 38L, 35L)
)

qc_niveles(
  "Distancia agrupada: corta / larga (muestra)",
  w[["DIST_P03_grupo"]],
  c("Corta (5-10 km)", "Larga (15-21 km)"),
  c(132L, 73L)
)

qc_num(
  "Frecuencias", "Pertenecen a un running team (muestra)",
  152L, sum(w[["RT_P04_pertenece"]] %in% 1L)
)

for (v in c("ACP_general_P11", "ACP_salud_P11", "ACP_general_P19", "ACP_salud_P19")) {
  s <- w[[v]]
  qc(
    "Frecuencias", paste0(v, ": 1 / 0 / vacío (muestra)"), "-",
    sprintf("%d / %d / %d", sum(s %in% 1L), sum(s %in% 0L), sum(is.na(s)))
  )
}

qc_niveles(
  "LES_P14_lesion: Sí / No / NA (muestra)",
  w[["LES_P14_lesion"]], c(1, 0, NA_real_), c(108L, 95L, 2L)
)

p18_rt_coach <- sum(w[["FUE_P18_rt_o_coach"]] %in% 1L)
p18_respondieron <- sum(!is.na(w[["FUE_P18_rt_o_coach"]]))

qc(
  "Frecuencias", "P18: nombran running team o coach / respondieron",
  "121 / 196", paste(p18_rt_coach, p18_respondieron, sep = " / "),
  p18_rt_coach == 121L && p18_respondieron == 196L
)

# Faltantes -------------------------------------------------------------

preguntas_cerradas <- setdiff(
  grep("^P[0-9]{2}_", CORTOS, value = TRUE),
  "P27_estrategias_texto"
)

qc(
  "Faltantes", "Celdas vacías en preguntas originales cerradas (muestra)",
  "-", sum(is.na(w[preguntas_cerradas]))
)

qc_num(
  "Faltantes", "Componentes del indicador sin respuesta válida (muestra)",
  0L, sum(is.na(w[AUTC]))
)

fuentes_aut <- c(
  "U_apto_fisico", "P02_planifica", "U_P16_medidas",
  "U_P24_hidratacion", "U_P24_alimentacion", "U_P20_salud_mental"
)
mapas_aut <- rep(list(c("Sí" = 1, "No" = 0)), length(fuentes_aut))
mapas_aut[[2L]] <- c("Regularmente" = 1, "Ocasionalmente" = 0)

faltantes_aut_ok <- vapply(seq_along(AUTC), function(i) {
  valor_esperado <- unname(mapas_aut[[i]][d[[fuentes_aut[i]]]])
  identical(is.na(d[[AUTC[i]]]), is.na(valor_esperado))
}, logical(1))

qc(
  "Faltantes", "Los seis componentes conservan como NA las respuestas sin valor válido",
  "Sí", ifelse(all(faltantes_aut_ok), "Sí", "No"), all(faltantes_aut_ok)
)

# Inconsistencias -------------------------------------------------------

for (nm in names(TIPO_INC)) {
  qc(
    "Inconsistencias",
    paste0("Participantes con al menos una marca: ", NOMBRE_TIPO[[nm]], " (muestra)"),
    "-", sum(w[[nm]] > 0, na.rm = TRUE),
    comentario = if (nm == "INC_n_contradicciones") {
      "La Etapa 2 informaba 51. La clasificación actual separa los casos de I01."
    } else {
      ""
    }
  )
}

qc(
  "Inconsistencias", "Registros con alguna marca incluida en n_inconsistencias",
  "-", sum(d[["n_inconsistencias"]] > 0, na.rm = TRUE)
)

# Criterios de inclusión ------------------------------------------------

qc_num(
  "Selección", "Piloto (V1 + V2, antes del 19/06)",
  147L, sum(d[["SEL_piloto"]] %in% 1L)
)

qc(
  "Selección", "La muestra analítica contiene los mismos 205 registros de la Etapa 1",
  205L, nrow(w),
  nrow(w) == 205L &&
    identical(en_muestra_qc, d[["M205_analisis_previo"]] %in% TRUE)
)

cumple_muestra <- (w[["SEL_filtros_ok"]] %in% 1L) &
  (w[["SEL_completo"]] %in% 1L) &
  (w[["SEL_edad_25_60"]] %in% "Cumple") &
  (w[["SEL_piloto"]] %in% 0L)

qc_num(
  "Selección", "Registros que cumplen todos los criterios de la muestra principal",
  205L, sum(cumple_muestra)
)

n_estricta <- sum(d[["SEL_sens_25_50_estricta"]] %in% 1L)
n_amplia <- sum(d[["SEL_sens_25_50_amplia"]] %in% 1L)

qc(
  "Selección", "Submuestras 25-50 estricta / amplia",
  "121 / 180", paste(n_estricta, n_amplia, sep = " / "),
  n_estricta == 121L && n_amplia == 180L
)

qc_num(
  "Selección", "Pilotos con los cinco filtros y la sección principal respondida",
  15L, sum(d[["SEL_elegible_piloto"]] %in% 1L),
  "Este indicador de elegibilidad del piloto se calcula sin criterio de edad."
)

motivo_vacio <- is.na(norm_txt(d[["SEL_motivos_no_inclusion"]]))
qc_num(
  "Selección", "Registros fuera de la muestra sin motivo de no inclusión",
  0L, sum(!en_muestra_qc & motivo_vacio)
)

qc(
  "Selección", "Duplicados exactos entre quienes completaron",
  0L, sum(d[["posible_duplicado"]] %in% 1L),
  comentario = "La revisión detecta coincidencias exactas en las respuestas."
)

# Indicador de autocuidado ----------------------------------------------

idx <- w[["AUT_indice_exploratorio"]]
idx_validos <- idx[!is.na(idx)]

qc_num(
  "Autocuidado", "Participantes con indicador calculable (muestra)",
  205L, length(idx_validos)
)

qc(
  "Autocuidado", "Rango teórico / observado del indicador",
  "0 a 6",
  if (length(idx_validos)) paste(range(idx_validos), collapse = " a ") else "Sin valores",
  length(idx_validos) == nrow(w) && length(idx_validos) > 0L &&
    all(idx_validos >= 0 & idx_validos <= 6)
)

suma_aut <- rowSums(w[AUTC])
errores_aut <- sum(is.na(idx) | is.na(suma_aut) | idx != suma_aut)

qc_num(
  "Autocuidado", "Diferencias entre el indicador y la suma de sus seis componentes",
  0L, errores_aut
)

componentes_binarios <- all(unlist(w[AUTC], use.names = FALSE) %in% c(0, 1))
qc(
  "Autocuidado", "Los componentes de la muestra solo valen 0 o 1",
  "Sí", ifelse(componentes_binarios, "Sí", "No"), componentes_binarios
)

n_maximo <- sum(idx %in% 6L)
comentario_techo <- if (length(idx_validos) > 0L) {
  sprintf("Puntaje máximo en %d participantes (%.0f %% de los válidos).",
          n_maximo, 100 * n_maximo / length(idx_validos))
} else {
  "Sin puntajes válidos."
}

qc(
  "Autocuidado", "Distribución del indicador (valor: n)", "-",
  frec(idx), comentario = comentario_techo
)

for (cc in AUTC) {
  valores <- w[[cc]]
  n_validos <- sum(!is.na(valores))
  n_unos <- sum(valores %in% 1L)
  
  observado <- if (n_validos > 0L) {
    sprintf("%d de %d (%.0f %%)", n_unos, n_validos, 100 * n_unos / n_validos)
  } else {
    "Sin respuestas válidas"
  }
  
  qc("Autocuidado", paste0("Frecuencia de ", cc, " = 1"), "-", observado)
}

alt <- w[["R_AUT_indice_sin_C6"]]
alt_validos <- alt[!is.na(alt)]
alt_esperado <- idx - w[["AUT_C6_P20_salud_mental"]]
errores_alt <- sum(is.na(alt) | is.na(alt_esperado) | alt != alt_esperado)

rango_alt <- if (length(alt_validos)) {
  paste(range(alt_validos), collapse = " a ")
} else {
  "Sin valores"
}

qc(
  "Autocuidado", "Indicador alternativo: rango y coherencia con el indicador menos C6",
  "0 a 5; 0 diferencias", sprintf("%s; %d diferencias", rango_alt, errores_alt),
  length(alt_validos) > 0L &&
    all(alt_validos >= 0 & alt_validos <= 5) && errores_alt == 0L
)

# Coherencias lógicas ---------------------------------------------------

errores_acp <- sum(
  (w[["ACP_salud_P11"]] %in% 1L) & !(w[["ACP_general_P11"]] %in% 1L)
) + sum(
  (w[["ACP_salud_P19"]] %in% 1L) & !(w[["ACP_general_P19"]] %in% 1L)
)

qc_num(
  "Coherencia", "Casos en que salud = 1 y general no vale 1 (P11 y P19)",
  0L, errores_acp
)

qc_num(
  "Coherencia", "Casos en que el número de tipos de salud supera al general (P11)",
  0L,
  sum(w[["ACP_n_tipos_salud_P11"]] > w[["ACP_n_tipos_general_P11"]], na.rm = TRUE)
)

qc_num(
  "Coherencia", "Casos sin lesión y con valor en LES_modifico_actividad",
  0L,
  sum((w[["LES_P14_lesion"]] %in% 0L) & !is.na(w[["LES_modifico_actividad"]]))
)

qc_num(
  "Coherencia", "P10 Sí con solo profesor de EF en P11",
  14L, rev$P10si_solo_EF, "Referencia de la Etapa 2."
)

QCDF <- do.call(rbind, QC)
table(QCDF$resultado)
QCDF






# =============================================================================
# VISUALIZACIÓN INICIAL
# =============================================================================
# ---- graficos-config ----

library(ggplot2)

AZUL <- "#257de0"
NARANJA <- "#f47230"
GRIS <- "#b8b8b8"
TEXTO2 <- "#666666"

tema <- theme_minimal(base_size = 11) +
  theme(
    panel.grid.major.y = element_blank(),
    panel.grid.minor = element_blank(),
    plot.title = element_text(face = "bold", size = 12),
    plot.subtitle = element_text(color = TEXTO2),
    plot.caption = element_text(color = TEXTO2, hjust = 0),
    plot.title.position = "plot",
    plot.caption.position = "plot"
  )

guardar <- function(g, nombre, alto = 4.8) {
  if (!is.null(g$labels$caption)) {
    g$labels$caption <- stringr::str_wrap(g$labels$caption, width = 115)
  }
  
  ggsave(
    filename = file.path(SALIDA, "graficos", paste0(nombre, ".png")),
    plot = g,
    width = 8,
    height = alto,
    units = "in",
    dpi = 150,
    bg = "white"
  )
  
  g
}

# Barras horizontales con etiquetas de frecuencia y porcentaje.
barras <- function(df, x, n, titulo, subtitulo, denom, caption = NULL, color = AZUL) {
  df$etq <- sprintf("%d (%.0f %%)", df[[n]], 100 * df[[n]] / denom)
  
  ggplot(df, aes(x = .data[[n]], y = .data[[x]])) +
    geom_col(fill = color, width = 0.7) +
    geom_text(aes(label = etq), hjust = -0.1, size = 3.3, color = "#191919") +
    scale_x_continuous(expand = expansion(mult = c(0, 0.25))) +
    labs(
      title = titulo, subtitle = subtitulo,
      x = "Participantes", y = NULL, caption = caption
    ) +
    tema
}

# Flujo de selección de participantes ------------------------------------
# ---- g-flujo ----

en_muestra_g <- d[["SEL_muestra_analitica"]] %in% 1L
w <- d[en_muestra_g, , drop = FALSE]
n_muestra_g <- nrow(w)

v3 <- d[d[["SEL_version_cod"]] %in% 3L, , drop = FALSE]

pasos <- c(
  SEL_f_compite = "Entrenan para competir",
  SEL_f_calle = "Carreras de calle",
  SEL_f_distancia = "Distancias 5-21 km (filtro)",
  SEL_f_km_semana = "12-40 km semanales",
  SEL_f_antiguedad = "6 meses o más corriendo"
)

FLUJO <- data.frame(
  Paso = c("1. Respuestas registradas", "2. Versión final (desde 19/06/2026)"),
  Quedan = c(N_ORIG, nrow(v3)),
  Salen = c(NA_integer_, sum(d[["SEL_piloto"]] %in% 1L)),
  Motivo = c(
    "-",
    sprintf(
      "Piloto: V1 (%d) y V2 (%d). Incluye %d que cumplían los filtros y respondieron la sección principal.",
      sum(d[["SEL_version_cod"]] %in% 1L),
      sum(d[["SEL_version_cod"]] %in% 2L),
      sum(d[["SEL_elegible_piloto"]] %in% 1L)
    )
  )
)

x <- v3

for (i in seq_along(pasos)) {
  antes <- nrow(x)
  x <- x[x[[names(pasos)[i]]] %in% 1L, , drop = FALSE]
  
  FLUJO <- rbind(FLUJO, data.frame(
    Paso = paste0(i + 2L, ". ", pasos[[i]]),
    Quedan = nrow(x),
    Salen = antes - nrow(x),
    Motivo = "Criterio no cumplido o indeterminado"
  ))
}

antes <- nrow(x)
x <- x[x[["SEL_completo"]] %in% 1L, , drop = FALSE]

FLUJO <- rbind(FLUJO, data.frame(
  Paso = "8. Completaron la sección principal",
  Quedan = nrow(x),
  Salen = antes - nrow(x),
  Motivo = "Sección principal incompleta"
))

antes <- nrow(x)
x <- x[x[["SEL_edad_25_60"]] %in% "Cumple", , drop = FALSE]

FLUJO <- rbind(FLUJO, data.frame(
  Paso = "9. Edad 25-60 = MUESTRA ANALÍTICA",
  Quedan = nrow(x),
  Salen = antes - nrow(x),
  Motivo = "Se aplica el criterio de edad de 25 a 60 años"
))

stopifnot(identical(x[["ID"]], w[["ID"]]))

n_estricta_g <- sum(d[["SEL_sens_25_50_estricta"]] %in% 1L)
n_amplia_g <- sum(d[["SEL_sens_25_50_amplia"]] %in% 1L)

FLUJO <- rbind(FLUJO, data.frame(
  Paso = c("Sensibilidad: edad 25-50 estricta", "Sensibilidad: edad 25-50 amplia"),
  Quedan = c(n_estricta_g, n_amplia_g),
  Salen = n_muestra_g - c(n_estricta_g, n_amplia_g),
  Motivo = c(
    "Incluye rangos de edad enteramente comprendidos entre 25 y 50 años",
    "Incluye también los rangos con límite de edad no verificable"
  )
))

# Referencia de Python ya incluida en la hoja Flujo_muestra.
orden_ref <- match(FLUJO$Paso, flujo_muestra[["Paso"]])
FLUJO$Quedan_en_Python <- flujo_muestra[["Quedan_en_Python"]][orden_ref]

FLUJO

fl <- FLUJO[seq_len(9L), , drop = FALSE]
fl$Paso <- factor(fl$Paso, levels = base::rev(fl$Paso))
fl$etq <- ifelse(
  is.na(fl$Salen),
  as.character(fl$Quedan),
  sprintf("%d (salen %d)", fl$Quedan, fl$Salen)
)

g <- ggplot(fl, aes(Quedan, Paso)) +
  geom_col(fill = AZUL, width = 0.7) +
  geom_text(aes(label = etq), hjust = -0.05, size = 3.3) +
  scale_x_continuous(expand = expansion(mult = c(0, 0.3))) +
  labs(
    title = sprintf("Flujo de selección: de %d respuestas a %d participantes", N_ORIG, n_muestra_g),
    subtitle = "Cada barra muestra cuántos registros quedan después del paso",
    x = "Registros", y = NULL,
    caption = "Los pasos 3 a 7 usan los filtros autodeclarados del formulario."
  ) +
  tema

guardar(g, "01_flujo_seleccion", alto = 5)

# Registros por versión del formulario ------------------------------------
# ---- g-version ----

ver <- dplyr::mutate(
  d,
  estado = ifelse(
    completo_seccion_principal,
    "Completó la sección principal",
    "No completó"
  )
)
ver <- dplyr::count(ver, version_form, estado)

g <- ggplot(ver, aes(n, version_form, fill = estado)) +
  geom_col(width = 0.7, color = "white", linewidth = 0.5) +
  geom_text(aes(label = n), position = position_stack(vjust = 0.5), size = 3.2) +
  scale_fill_manual(values = c(
    "Completó la sección principal" = AZUL,
    "No completó" = GRIS
  )) +
  labs(
    title = "Registros por versión del formulario",
    subtitle = sprintf("Base completa (%d registros)", N_ORIG),
    x = "Registros", y = NULL, fill = NULL,
    caption = "V1 y V2 corresponden al piloto, anterior al 19/06/2026."
  ) +
  tema +
  theme(legend.position = "top")

guardar(g, "02_registros_por_version")

# Datos faltantes por variable -------------------------------------------
# ---- g-faltantes ----

preguntas_g <- setdiff(
  grep("^P[0-9]{2}_", CORTOS, value = TRUE),
  "P27_estrategias_texto"
)

condicionadas_g <- c(
  "P06_entren_progresivo", "P07_entren_integral",
  "P11_prof_acomp", "P12_seguridad", "P15_modifico",
  "P17_medidas_cuales", "P21_con_quien", "P22_motivo_psico",
  "P25_suplementos_cuales", "P26_indicado_por"
)

falt_m <- data.frame(
  variable = preguntas_g,
  vacias = vapply(preguntas_g, function(v) sum(is.na(w[[v]])), integer(1))
)

falt_m <- dplyr::filter(falt_m, vacias > 0)
falt_m <- dplyr::arrange(falt_m, vacias)
falt_m <- dplyr::mutate(
  falt_m,
  condicionada = variable %in% condicionadas_g | startsWith(variable, "P13_"),
  variable = factor(variable, levels = variable),
  tipo = ifelse(condicionada, "Pregunta condicionada o grilla", "Otras preguntas cerradas"),
  etq = sprintf("%d (%.0f %%)", vacias, 100 * vacias / n_muestra_g)
)

g <- ggplot(falt_m, aes(vacias, variable, fill = tipo)) +
  geom_col(width = 0.7) +
  geom_text(aes(label = etq), hjust = -0.1, size = 3) +
  scale_fill_manual(values = c(
    "Pregunta condicionada o grilla" = GRIS,
    "Otras preguntas cerradas" = NARANJA
  )) +
  scale_x_continuous(expand = expansion(mult = c(0, 0.25))) +
  labs(
    title = "Respuestas vacías por pregunta",
    subtitle = sprintf("Muestra analítica (%d). Preguntas con al menos un vacío", n_muestra_g),
    x = "Participantes sin respuesta", y = NULL, fill = NULL,
    caption = paste(
      "Los porcentajes usan toda la muestra como denominador.",
      "En P13, una celda vacía puede corresponder a un profesional que no se marcó."
    )
  ) +
  tema +
  theme(legend.position = "top")

guardar(g, "03_faltantes_muestra", alto = 6)












# Inconsistencias según su tipo ------------------------------------------
# ---- g-inconsistencias ----

en_muestra_g <- d[["SEL_muestra_analitica"]] %in% 1L
seccion_principal_g <- !is.na(d[["P03_dist_habitual"]])
w <- d[en_muestra_g, , drop = FALSE]
n_muestra_g <- nrow(w)
n_base_g <- nrow(d)
subtitulo_muestra <- sprintf("Muestra analítica (%d)", n_muestra_g)

codigos_tipo <- names(TIPO_INC)
inc <- data.frame(
  tipo = unname(NOMBRE_TIPO[codigos_tipo]),
  n = vapply(codigos_tipo, function(nm) sum(w[[nm]] > 0, na.rm = TRUE), integer(1))
)
inc <- inc[order(inc$n), , drop = FALSE]
inc$tipo <- factor(inc$tipo, levels = inc$tipo)

g <- barras(
  inc, "tipo", "n", "Participantes con al menos una marca de inconsistencia",
  subtitulo_muestra, n_muestra_g,
  "Un mismo registro puede tener marcas de más de un tipo."
)
guardar(g, "04_inconsistencias_tipo")

codigos_check <- names(CHECKS)
INC_TABLA <- data.frame(
  codigo = codigos_check,
  descripcion = unname(DESC_CHECKS[codigos_check]),
  casos_muestra = vapply(codigos_check, function(k) {
    sum(w[[k]] %in% 1L)
  }, integer(1)),
  casos_completaron = vapply(codigos_check, function(k) {
    sum(d[[k]][seccion_principal_g] %in% 1L)
  }, integer(1)),
  row.names = NULL
)

INC_TABLA$tipo <- vapply(codigos_check, function(k) {
  tipos <- codigos_tipo[vapply(TIPO_INC, function(v) k %in% v, logical(1))]
  if (length(tipos) > 0L) {
    return(NOMBRE_TIPO[[tipos[1L]]])
  }
  if (k == "I01_P10no_con_P11") {
    return("Reemplazada por INC_P10no_P11_* (I01)")
  }
  "Sin tipo asignado"
}, character(1))

INC_TABLA

# Antes y después del procesamiento --------------------------------------
# ---- g-antes-despues ----

orden_estr <- c("Originales (+ ID)", "Etapa 1", "Etapa 3", "R")
columnas_iniciales <- c("ID", CORTOS)
cols_e3_g <- setdiff(COLS_E3, "R_AUT_indice_sin_C6")

estr <- data.frame(
  origen = factor(orden_estr, levels = base::rev(orden_estr)),
  columnas = c(
    length(columnas_iniciales),
    length(setdiff(COLS_E1, columnas_iniciales)),
    length(setdiff(cols_e3_g, COLS_E1)),
    length(setdiff(names(d), cols_e3_g))
  )
)

g <- ggplot(estr, aes(x = columnas, y = "Base procesada", fill = origen)) +
  geom_col(width = 0.5, color = "white", linewidth = 0.8) +
  geom_text(
    aes(label = ifelse(columnas >= 10L, columnas, "")),
    position = position_stack(vjust = 0.5), color = "white", size = 3.4
  ) +
  scale_fill_manual(
    values = c("Originales (+ ID)" = GRIS, "Etapa 1" = "#00a581",
               "Etapa 3" = AZUL, "R" = NARANJA),
    breaks = orden_estr
  ) +
  labs(
    title = sprintf("De %d columnas originales a %d columnas", length(CORTOS), ncol(d)),
    subtitle = sprintf("Base completa: %d registros al inicio y %d al cierre", N_ORIG, n_base_g),
    x = "Columnas", y = NULL, fill = NULL,
    caption = sprintf("Columnas adicionales de R: %d.", estr$columnas[estr$origen == "R"])
  ) +
  tema +
  theme(legend.position = "top")

guardar(g, "05_antes_despues", alto = 3.2)

# Incluidas y no incluidas en la muestra analítica ------------------------
# ---- g-motivos ----

motivo_g <- norm_txt(d[["SEL_motivo_principal"]])
motivo_g[is.na(motivo_g)] <- "Motivo sin registrar"
motivo_g[en_muestra_g] <- "Incluida en la muestra analítica"
mot <- dplyr::count(data.frame(m = motivo_g), m)
mot <- mot[order(mot$n), , drop = FALSE]
mot$m <- factor(mot$m, levels = mot$m)

g <- barras(
  mot, "m", "n", "Registros incluidos y motivo principal de no inclusión",
  sprintf("Base completa (%d)", n_base_g), n_base_g,
  paste(
    "El motivo principal es el primero en el orden del flujo.",
    "Los demás motivos figuran en SEL_motivos_no_inclusion."
  )
)
guardar(g, "06_inclusion_motivos")




# Perfil de la muestra ---------------------------------------------------
# ---- g-perfil ----

variables_perfil <- c(
  "Grupo de edad" = "U_edad",
  "Distancia competitiva habitual (P03)" = "P03_dist_habitual",
  "Volumen semanal de entrenamiento" = "U_km_semana",
  "Antigüedad en la práctica" = "U_antiguedad",
  "Modalidad de entrenamiento (P04)" = "P04_modalidad"
)

ord <- list(
  "Grupo de edad" = c("25 a 34 años", "35 a 44 años", "45 a 54 años", "55 a 60 años"),
  "Distancia competitiva habitual (P03)" = c("5km", "10km", "15km", "21km"),
  "Volumen semanal de entrenamiento" = c("12km a 25km semanales", "25km a 40km semanales"),
  "Antigüedad en la práctica" = c("Entre 6 meses a 1 año", "Entre 1 a 5 años", "Más de 5 años"),
  "Modalidad de entrenamiento (P04)" = c(
    "En un Running Team", "Solo con entrenador personal", "Solo, sin entrenador"
  )
)

perfil <- dplyr::bind_rows(lapply(variables_perfil, function(v) {
  data.frame(valor = dplyr::coalesce(w[[v]], "Sin respuesta"))
}), .id = "variable")
perfil <- dplyr::count(perfil, variable, valor)

niveles_perfil <- unique(c(unlist(ord, use.names = FALSE), perfil$valor))
perfil$valor <- factor(perfil$valor, levels = base::rev(niveles_perfil))
perfil$variable <- factor(perfil$variable, levels = names(variables_perfil))
perfil$etq <- sprintf("%d (%.0f %%)", perfil$n, 100 * perfil$n / n_muestra_g)

g <- ggplot(perfil, aes(n, valor)) +
  geom_col(fill = AZUL, width = 0.7) +
  geom_text(aes(label = etq), hjust = -0.1, size = 3.1) +
  facet_wrap(~variable, ncol = 1, scales = "free_y") +
  scale_x_continuous(expand = expansion(mult = c(0, 0.25))) +
  labs(
    title = "Perfil de la muestra analítica", subtitle = subtitulo_muestra,
    x = "Participantes", y = NULL,
    caption = paste(
      "La edad se registró en rangos.",
      "El volumen semanal y la antigüedad se usaron como filtros de inclusión."
    )
  ) +
  tema +
  theme(strip.text = element_text(face = "bold", hjust = 0))

guardar(g, "07_perfil_muestra", alto = 8)

# Frecuencia de cada conducta de autocuidado ------------------------------
# ---- g-conductas ----

etiquetas_aut <- c(
  AUT_C1_apto_fisico = "C1 Apto físico al día",
  AUT_C2_P02_planifica_entren = "C2 Planifica el entrenamiento regularmente (P02)",
  AUT_C3_P16_prevencion_lesiones = "C3 Toma medidas para prevenir lesiones (P16)",
  AUT_C4_P24_hidratacion = "C4 Planifica la hidratación (P24)",
  AUT_C5_P24_alimentacion = "C5 Planifica la alimentación (P24)",
  AUT_C6_P20_salud_mental = "C6 Trabaja en su salud mental (P20)"
)

cond <- data.frame(
  conducta = unname(etiquetas_aut[AUTC]),
  n = vapply(AUTC, function(cc) sum(w[[cc]] %in% 1L), integer(1))
)
cond <- cond[order(cond$n), , drop = FALSE]
cond$conducta <- factor(cond$conducta, levels = cond$conducta)

g <- barras(
  cond, "conducta", "n", "Conductas de autocuidado declaradas",
  subtitulo_muestra, n_muestra_g,
  "Los porcentajes usan la muestra completa. En C2, el 0 corresponde a «Ocasionalmente»."
)
guardar(g, "08_conductas_autocuidado")

# Distribución del indicador exploratorio de autocuidado ------------------
# ---- g-indice ----

puntajes_g <- w[["AUT_indice_exploratorio"]]
puntajes_validos_g <- puntajes_g[!is.na(puntajes_g)]
n_puntajes_g <- length(puntajes_validos_g)
di <- data.frame(valor = 0:6)
di$n <- vapply(di$valor, function(v) sum(puntajes_validos_g %in% v), integer(1))
di$etq <- if (n_puntajes_g > 0L) {
  sprintf("%d\n(%.0f %%)", di$n, 100 * di$n / n_puntajes_g)
} else {
  as.character(di$n)
}
rango_g <- if (n_puntajes_g > 0L) {
  paste(range(puntajes_validos_g), collapse = " a ")
} else {
  "sin puntajes"
}

g <- ggplot(di, aes(factor(valor), n)) +
  geom_col(fill = AZUL, width = 0.7) +
  geom_text(aes(label = etq), vjust = -0.3, size = 3.2, lineheight = 0.9) +
  scale_y_continuous(expand = expansion(mult = c(0, 0.2))) +
  labs(
    title = "Indicador exploratorio de autocuidado (0 a 6)",
    subtitle = sprintf("%d puntajes válidos de %d. Rango observado: %s",
                       n_puntajes_g, n_muestra_g, rango_g),
    x = "Cantidad de conductas declaradas", y = "Participantes",
    caption = "Indicador provisional. Componentes pendientes de aprobación por el equipo."
  ) +
  tema +
  theme(
    panel.grid.major.y = element_line(color = "#ececec"),
    panel.grid.major.x = element_blank()
  )

guardar(g, "09_indice_autocuidado")







# Acompañamiento profesional general y sanitario -------------------------
# ---- g-acompanamiento ----

medidas_acp <- c(
  "P10 autorreportado" = "ACP_P10_autorreporte",
  "General identificado (P11)" = "ACP_general_P11",
  "Sanitario identificado (P11)" = "ACP_salud_P11"
)
niveles_acp <- c("Sí", "No", "Indeterminado o sin dato")

acp <- dplyr::bind_rows(lapply(medidas_acp, function(v) {
  valor <- dplyr::case_when(
    w[[v]] %in% 1L ~ "Sí",
    w[[v]] %in% 0L ~ "No",
    TRUE ~ "Indeterminado o sin dato"
  )
  data.frame(valor = factor(valor, levels = niveles_acp))
}), .id = "medida")
acp <- dplyr::count(acp, medida, valor)
acp$medida <- factor(acp$medida, levels = base::rev(names(medidas_acp)))

g <- ggplot(acp, aes(n, medida, fill = valor)) +
  geom_col(
    width = 0.6, color = "white", linewidth = 0.6,
    position = position_stack(reverse = TRUE)
  ) +
  geom_text(
    aes(label = ifelse(n >= 8L, n, "")),
    position = position_stack(vjust = 0.5, reverse = TRUE), size = 3.3
  ) +
  scale_fill_manual(values = c(
    "Sí" = AZUL, "No" = NARANJA, "Indeterminado o sin dato" = GRIS
  )) +
  labs(
    title = "Acompañamiento profesional según tres definiciones",
    subtitle = sprintf("Cada barra representa los %d registros de la muestra", n_muestra_g),
    x = "Participantes", y = NULL, fill = NULL,
    caption = paste(
      "El acompañamiento general incluye profesiones de la salud y educación física.",
      "El sanitario incluye kinesiología, psicología, nutrición, psiquiatría y medicina."
    )
  ) +
  tema +
  theme(legend.position = "top")

guardar(g, "10_acompanamiento", alto = 3.8)








# Antecedentes de lesiones -----------------------------------------------
# ---- g-lesiones ----

w <- d[d[["SEL_muestra_analitica"]] %in% 1L, , drop = FALSE]
n_muestra_g <- nrow(w)

columnas_lesion <- c("U_P14_lesion", "P15_modifico")
faltan_lesion <- setdiff(columnas_lesion, names(w))

if (length(faltan_lesion) > 0L) {
  stop(
    "Faltan columnas para el gráfico de lesiones: ",
    paste(faltan_lesion, collapse = ", "),
    call. = FALSE
  )
}

p14_g <- w[["U_P14_lesion"]]
con_lesion_g <- p14_g %in% "Sí"
n_les <- sum(con_lesion_g)

panel_p14 <- sprintf("P14 ¿Tuvo alguna lesión? (n = %d)", n_muestra_g)
panel_p15 <- sprintf("P15 ¿Modificó la actividad? (n = %d con lesión)", n_les)

respuesta_p14 <- dplyr::case_when(
  con_lesion_g ~ "Sí",
  p14_g %in% "No" ~ "No",
  p14_g %in% "Sí, No" ~ "Marcó Sí y No (ambigua)",
  TRUE ~ "Sin respuesta válida"
)

respuesta_p15 <- norm_txt(w[["P15_modifico"]][con_lesion_g])

les_df <- dplyr::bind_rows(
  data.frame(
    panel = rep(panel_p14, n_muestra_g),
    valor = respuesta_p14,
    den = rep(n_muestra_g, n_muestra_g)
  ),
  data.frame(
    panel = rep(panel_p15, n_les),
    valor = dplyr::coalesce(respuesta_p15, "Sin respuesta"),
    den = rep(n_les, n_les)
  )
)

les_df <- dplyr::count(les_df, panel, valor, den)
les_df$panel <- factor(les_df$panel, levels = c(panel_p14, panel_p15))
les_df$etq <- sprintf("%d (%.0f %%)", les_df$n, 100 * les_df$n / les_df$den)
les_df$valor <- stats::reorder(les_df$valor, les_df$n)

g <- ggplot(les_df, aes(n, valor)) +
  geom_col(fill = AZUL, width = 0.7) +
  geom_text(aes(label = etq), hjust = -0.1, size = 3.2) +
  facet_wrap(~panel, ncol = 1, scales = "free_y") +
  scale_x_continuous(expand = expansion(mult = c(0, 0.25))) +
  labs(
    title = "Antecedentes de lesión por entrenamiento o competencia",
    subtitle = sprintf("Muestra analítica (%d)", n_muestra_g),
    x = "Participantes",
    y = NULL,
    caption = "El segundo panel usa como denominador a quienes respondieron Sí en P14."
  ) +
  tema +
  theme(strip.text = element_text(face = "bold", hjust = 0))

guardar(g, "11_lesiones", alto = 4.2)



# =============================================================================
# LIMITACIONES Y CUESTIONES METODOLÓGICAS PENDIENTES
# =============================================================================
# ---- limitaciones ----

w <- d[d[["SEL_muestra_analitica"]] %in% 1L, , drop = FALSE]
n_muestra_lim <- nrow(w)
edad_no_verificable_lim <- sum(w[["SEL_edad_25_50"]] %in% "No verificable")
n_estricta_lim <- sum(w[["SEL_sens_25_50_estricta"]] %in% 1L)
n_amplia_lim <- sum(w[["SEL_sens_25_50_amplia"]] %in% 1L)
n_piloto_elegible_lim <- sum(d[["SEL_elegible_piloto"]] %in% 1L)

indice_lim <- w[["AUT_indice_exploratorio"]]
n_indice_lim <- sum(!is.na(indice_lim))
n_tope_lim <- sum(indice_lim %in% 6L)
tope_lim <- if (n_indice_lim > 0L) {
  sprintf("%d de %d puntajes válidos (%.1f %%) alcanzan el máximo.",
          n_tope_lim, n_indice_lim, 100 * n_tope_lim / n_indice_lim)
} else {
  "La muestra carece de puntajes válidos."
}

salud_p11_lim <- w[["ACP_salud_P11"]]
salud_p19_lim <- w[["ACP_salud_P19"]]
comparable_lim <- !is.na(salud_p11_lim) & !is.na(salud_p19_lim)
n_comparables_lim <- sum(comparable_lim)
n_discrepan_lim <- sum(salud_p11_lim[comparable_lim] != salud_p19_lim[comparable_lim])
n_discrepancia_principal_lim <- sum(
  w[["INC_ACP_P10_P11_P19"]] %in% "P11 y P19 difieren en salud"
)

LIM <- as.data.frame(tibble::tribble(
  ~N, ~Tipo, ~Tema, ~Situacion, ~Recomendacion, ~Decide,
  
  1L, "Decisión aprobada con limitación", "Edad 25-60",
  sprintf(
    "El análisis usa el criterio aprobado de 25 a 60 años. El protocolo indica 25 a 50 y queda pendiente documentar la fecha y el motivo del cambio. Con el criterio de 25 a 50, la edad de %d participantes de la muestra queda como no verificable.",
    edad_no_verificable_lim
  ),
  sprintf(
    "Registrar la fecha y el motivo, actualizar el protocolo e informar las sensibilidades de 25 a 50 años: estricta (%d) y amplia (%d).",
    n_estricta_lim, n_amplia_lim
  ),
  "Equipo",
  
  2L, "Decisión aprobada con limitación", "Exclusión del piloto",
  sprintf(
    "El corte coincide con el cambio de versión del 19/06/2026. Entre los registros piloto excluidos, %d cumplían los cinco filtros y habían respondido la sección principal. Ese recuento de elegibilidad del piloto se calcula sin el criterio de edad.",
    n_piloto_elegible_lim
  ),
  "Documentar la fecha de corte y el criterio de exclusión en Métodos.",
  "Equipo",
  
  3L, "Decisión aprobada con limitación", "Profesor de EF en la categoría general",
  sprintf(
    "P10 pregunta por profesionales de la salud. Entre quienes respondieron Sí en P10, %d nombraron solo a un profesor de educación física en P11.",
    rev$P10si_solo_EF
  ),
  "Considerar ACP_salud_P11 para la hipótesis sobre profesionales de la salud y documentar el uso complementario de P10 y ACP_general_P11.",
  "Equipo",
  
  4L, "Decisión pendiente", "Componentes del indicador de autocuidado",
  paste(
    "El indicador suma seis conductas. C6 (salud mental) presenta la mayor variabilidad en la muestra. C1 y C3 tienen alta frecuencia y dos componentes corresponden a hidratación y alimentación.",
    tope_lim
  ),
  "Definir si se usará el indicador de seis conductas, R_AUT_indice_sin_C6 (0 a 5) o las conductas individuales. Registrar la decisión antes de contrastar las hipótesis.",
  "Equipo (nutrición y salud mental) + estadística",
  
  5L, "Limitación de los datos", "Efecto techo y autodeclaración",
  "Se observan valores altos en el indicador. Las conductas son autodeclaradas y pueden estar influidas por deseabilidad social. Cada dimensión se mide con un ítem. En P02, el 0 corresponde a «Ocasionalmente».",
  "Describir el efecto techo y presentar la frecuencia de cada conducta.",
  "-",
  
  6L, "Decisión pendiente", "Tipología de inconsistencias",
  sprintf(
    "I09 se clasifica como contradicción e I10 como respuesta a una pregunta que no correspondía. I19 e I20 comparan preguntas con alcances distintos. En la muestra, %d participantes tienen alguna contradicción según la tipología vigente y %d con la alternativa que excluye I09, I19 e I20 de ese grupo.",
    rev$contra_actual, rev$contra_alternativa
  ),
  "Validar la tipología y documentar el criterio usado en el recuento de revisión.",
  "Equipo + estadística",
  
  7L, "Decisión pendiente", "P11 o P19 para identificar profesionales",
  sprintf(
    "P11 y P19 difieren en la clasificación sanitaria de %d de %d casos comparables. En %d casos la variable INC_ACP_P10_P11_P19 asigna ese desacuerdo como etiqueta principal.",
    n_discrepan_lim, n_comparables_lim, n_discrepancia_principal_lim
  ),
  "Definir una variable principal y otra de sensibilidad antes de contrastar las hipótesis.",
  "Equipo + estadística",
  
  8L, "Decisión pendiente", "Variable principal de cada hipótesis y reformulaciones de H2-H4",
  "La base incluye alternativas en DIST_*, ACP_*, PYR_* y FUE_*. Las reformulaciones de H2 a H4 están pendientes de aprobación.",
  "Registrar por escrito la variable principal y las sensibilidades de cada hipótesis, con fecha.",
  "Equipo + estadística",
  
  9L, "Limitación de los datos", "H3: momento de la consulta",
  "P13 permite distinguir prevención y rehabilitación. La pregunta deja indeterminados el momento y el número de consultas. La fila «Ninguno» admite interpretaciones ambiguas.",
  "Confirmar la interpretación de «Ninguno» y decidir si se aprueba la reformulación sobre prevención y rehabilitación.",
  "Equipo",
  10L, "Limitación de los datos", "Criterios no verificables",
  "El formulario carece de datos de sexo y nacionalidad. El anonimato limita la identificación de respuestas repetidas con contenido distinto. La presencia de una respuesta en P03 se usa como indicador de la sección principal.",
  sprintf(
    "Describir estas limitaciones en Métodos y presentar los %d registros como elegibles según los filtros aplicados.",
    n_muestra_lim
  ),
  "-",
  
  11L, "Decisión pendiente", "Textos libres",
  "Se conserva el texto libre de P27 y de las opciones «Otros» en P17, P18 y P21. P26 se clasificó mediante una lista cerrada de respuestas reconocidas.",
  "Acordar un criterio de codificación cualitativa si estos textos se incorporan al análisis.",
  "Equipo",
  
  12L, "Observación sobre el código", "Reglas de Python con casos límite",
  sprintf(
    "(a) P10 No y P11 sin opciones reconocidas: %d casos. (b) «Ninguno» con profesor de EF como único profesional en P13: %d casos. (c) P21 con «Psiquiatra» y texto adicional: %d casos.",
    rev$p11_sin_opciones_p10no, rev$pyr_ninguno_ef, rev$p21_psiq_y_otro
  ),
  "Volver a revisar estos controles si se incorporan registros o se reutiliza el código con otra base.",
  "Estadística",
  
  13L, "Observación sobre el código", "Estados de control de calidad de Python",
  "Queda pendiente comprobar en la salida original de Python cuáles estados «OK» corresponden a controles con un valor esperado.",
  "Usar QCDF como registro de los controles en R y documentar la comparación con Python cuando esté disponible.",
  "Estadística",
  
  14L, "Alcance", "Análisis previos ya examinados",
  "En etapas previas se examinaron cuatro versiones del puntaje y dos medidas de distancia. Este bloque documenta las limitaciones del procesamiento.",
  "Presentar los análisis posteriores como exploratorios y documentar las sensibilidades antes de los próximos contrastes.",
  "-"
))

LIM













