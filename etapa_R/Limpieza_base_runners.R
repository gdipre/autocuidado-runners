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

# Rutas de archivos -----------------------------------------------------
# ---- rutas ----
RUTA_PROYECTO <- ".."                                    # carpeta del proyecto (un nivel arriba)
RUTA_BASE     <- file.path(RUTA_PROYECTO, "Encuesta (respuestas) (1).xlsx")
RUTA_PY_BASE  <- file.path(RUTA_PROYECTO, "etapa3", "datos", "base_completa_etapa3.csv")
RUTA_PY_DIC   <- file.path(RUTA_PROYECTO, "etapa3", "tablas", "diccionario_etapa3.csv")
RUTA_PY_QC    <- file.path(RUTA_PROYECTO, "etapa3", "tablas", "control_calidad_etapa3.csv")
RUTA_PY_FLUJO <- file.path(RUTA_PROYECTO, "etapa3", "tablas", "flujo_muestra_etapa3.csv")
SALIDA        <- "."                                     # carpeta etapa_R

if (!file.exists(RUTA_BASE)) {
  stop("No se encuentra la base original en: ", normalizePath(RUTA_BASE, mustWork = FALSE),
       "\nEjecutar desde la carpeta etapa_R o corregir RUTA_PROYECTO.")
}
for (sub in c("datos", "tablas", "graficos")) {
  dir.create(file.path(SALIDA, sub), showWarnings = FALSE, recursive = TRUE)
}

# Importación de la base ------------------------------------------------
# ---- importacion ----
tipos <- c("date", rep("text", 62), "numeric", "numeric")   # 65 columnas
orig <- read_excel(RUTA_BASE, col_types = tipos, trim_ws = FALSE, .name_repair = "minimal")

# Salto de línea estilo Windows ("\r\n") -> "\n", como lo interpreta el estándar XML del .xlsx
normalizar_saltos <- function(tabla) {
  tabla[] <- lapply(tabla, function(x) if (is.character(x)) str_replace_all(x, "\r\n", "\n") else x)
  names(tabla) <- str_replace_all(names(tabla), "\r\n", "\n")
  tabla
}
n_retornos <- sum(sapply(orig, function(x) if (is.character(x)) sum(str_detect(x, "\r"), na.rm = TRUE) else 0))
orig <- normalizar_saltos(orig)

N_ORIG    <- nrow(orig)
COLS_ORIG <- names(orig)                         # encabezados originales completos
stopifnot(N_ORIG == 815, ncol(orig) == 65, !anyDuplicated(COLS_ORIG))

# Nombres cortos de trabajo ---------------------------------------------
# ---- nombres-cortos ----
CORTOS <- c(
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
  "puntuacion_forms", "columna_vacia"
)
stopifnot(length(CORTOS) == length(COLS_ORIG))

d <- orig
names(d) <- CORTOS
d <- data.frame(ID = sprintf("R%04d", seq_len(N_ORIG) + 1), d,
                check.names = FALSE, stringsAsFactors = FALSE)

# Funciones auxiliares --------------------------------------------------
# ---- auxiliares ----
# Texto normalizado: quita espacios externos; un texto vacío pasa a NA.
norm_txt <- function(x) {
  x <- str_trim(as.character(x))
  x[!is.na(x) & x == ""] <- NA
  x
}
# ¿x es igual a 'valor'? Un dato faltante cuenta como FALSO (nunca como NA).
es <- function(x, valor) !is.na(x) & x == valor
# Condición -> 1/0. Donde 'valido' es FALSO queda NA (no corresponde / sin dato).
b <- function(cond, valido = NULL) {
  out <- as.numeric(cond)
  if (!is.null(valido)) out[!valido] <- NA
  out
}
# ¿Alguna de las columnas indicadas vale 1? (los NA no cuentan)
alguno_1 <- function(datos, cols) rowSums(datos[, cols, drop = FALSE] == 1, na.rm = TRUE) > 0
# Recodifica según un vector con nombres: c("valor viejo" = "valor nuevo").
recodificar <- function(x, mapa) {
  i <- !is.na(x) & x %in% names(mapa)
  x[i] <- unname(mapa[x[i]])
  x
}
# Agrega una columna nueva y se detiene si el nombre ya existe (no se pisa nada).
nueva <- function(nombre, valores) {
  if (nombre %in% names(d)) stop("La columna ", nombre, " ya existe")
  d[[nombre]] <<- valores
}
# Registro de transformaciones (se completa a lo largo del documento).
REG <- list()
registrar <- function(seccion, variables, accion, justificacion, casos, tipo, diferencia_python = "Ninguna") {
  REG[[length(REG) + 1]] <<- data.frame(
    paso = length(REG) + 1, seccion = seccion, variables = variables, accion = accion,
    justificacion = justificacion, casos_afectados = as.integer(casos),
    tipo_decision = tipo, diferencia_con_python = diferencia_python, stringsAsFactors = FALSE)
}
registrar("Identificación", "ID", "Se agrega un identificador R#### igual al número de fila del Excel original.",
          "Permite rastrear cada registro hasta la base original sin datos personales.", N_ORIG, "Objetiva")
registrar("Importación", "P27 (5 celdas) y encabezado de P09", "Salto de línea '\\r\\n' normalizado a '\\n' al leer.",
          "Estándar XML del .xlsx; Excel y Python lo leen así. No cambia el texto visible.", n_retornos, "Objetiva",
          "Ninguna en el resultado: iguala la lectura de Python (readxl conservaba el '\\r')")

# =============================================================================
# INSPECCIÓN INICIAL DE LA BASE
# =============================================================================
# Dimensiones, primeras observaciones y estructura ----------------------
# ---- inspeccion-dim ----
dim(d)
head(d[, c("ID", "marca_temporal", "F_edad_v23", "F_fin_v23", "P03_dist_habitual", "P10_acompanamiento")], 5)
glimpse(d[, 1:12])   # estructura de las primeras columnas (el resto es texto)
table(sapply(d, function(x) class(x)[1]))   # cantidad de columnas por tipo

# Nombres de las variables ----------------------------------------------
# ---- inspeccion-nombres ----
nombres <- data.frame(nombre_corto = CORTOS,
                      encabezado_original = str_trunc(str_replace_all(COLS_ORIG, "\n", " "), 90))
nombres

# Categorías de respuesta -----------------------------------------------
# ---- inspeccion-categorias ----
abiertas <- c("marca_temporal", "P27_estrategias_texto", "puntuacion_forms", "columna_vacia")
categorias <- data.frame(
  variable = setdiff(CORTOS, abiertas),
  n_categorias = sapply(setdiff(CORTOS, abiertas), function(v) length(unique(na.omit(d[[v]])))),
  principales = sapply(setdiff(CORTOS, abiertas), function(v) {
    t <- sort(table(d[[v]]), decreasing = TRUE)
    paste0(str_trunc(names(t)[seq_len(min(3, length(t)))], 40), " (", head(t, 3), ")", collapse = "; ")
  }), row.names = NULL)
categorias
# Ejemplo: variantes de escritura en una pregunta Sí/No (P01, grilla de factores de riesgo)
table(d$P01_tabaco, useNA = "ifany")

# Datos faltantes -------------------------------------------------------
# ---- inspeccion-faltantes ----
faltantes <- data.frame(variable = CORTOS,
                        respondidas = colSums(!is.na(d[CORTOS])),
                        vacias = colSums(is.na(d[CORTOS])), row.names = NULL) %>%
  mutate(pct_vacias = round(100 * vacias / N_ORIG, 1))
faltantes
# Filas sin ninguna respuesta (además de la fecha)
sum(rowSums(!is.na(d[CORTOS[-1]])) == 0)

# Posibles duplicados ---------------------------------------------------
# ---- inspeccion-duplicados ----
cols_resp <- setdiff(CORTOS, c("marca_temporal", "puntuacion_forms", "columna_vacia"))
dup_todos <- duplicated(d[cols_resp]) | duplicated(d[cols_resp], fromLast = TRUE)
sum(dup_todos)   # registros que tienen al menos un gemelo exacto (casi todos vacíos tras el filtro)

# =============================================================================
# LIMPIEZA Y TRANSFORMACIÓN (REPRODUCE LA ETAPA 1)
# =============================================================================
# Versión del formulario ------------------------------------------------
# ---- version ----
V2_EDADES <- c("25 a 33 años", "34 a 41 años", "42 a 50 años")
d$version_form <- case_when(
  !is.na(d$F_edad_v1)          ~ "V1 (27/05-09/06)",
  d$F_edad_v23 %in% V2_EDADES  ~ "V2 (11/06-18/06)",
  !is.na(d$F_edad_v23)         ~ "V3 (19/06-01/10)",
  TRUE                         ~ "Sin dato")
table(d$version_form)
registrar("Estructura", "version_form", "Se identifica la versión del formulario según las categorías del filtro.",
          "El filtro inicial cambió de categorías dos veces; cada versión quedó en columnas distintas.", N_ORIG, "Objetiva")

# Unificación de las preguntas de filtro --------------------------------
# ---- unificacion ----
MAP_TIPO <- c("Carreras trail" = "Carreras de trail", "Carreras trial" = "Carreras de trail")
MAP_DIST <- c("15km a 21 km" = "15km a 21km", "5km a 15 km" = "5km a 15km")
MAP_FIN  <- c("Si, entreno pensando en anotarme en competencias"     = "Compite (entrena para carreras)",
              "Entreno para participar en carreras"                   = "Compite (entrena para carreras)",
              "No, entreno running pero no me anoto a competencias"  = "No compite",
              "Entreno pero no participo en carreras"                 = "No compite")
stopifnot(!any(!is.na(d$F_edad_v1) & !is.na(d$F_edad_v23)))   # nadie respondió ambas versiones

d$U_edad       <- norm_txt(coalesce(d$F_edad_v1, d$F_edad_v23))
d$U_fin        <- recodificar(norm_txt(coalesce(d$F_fin_v1, d$F_fin_v23)), MAP_FIN)
tipo_tmp       <- norm_txt(coalesce(d$F_tipo_v1, d$F_tipo_v23))
n_tipo         <- sum(tipo_tmp %in% names(MAP_TIPO))
d$U_tipo       <- recodificar(tipo_tmp, MAP_TIPO)
dist_tmp       <- norm_txt(coalesce(d$F_dist_v1, d$F_dist_v23))
n_dist         <- sum(dist_tmp %in% names(MAP_DIST))
d$U_dist_rango <- recodificar(dist_tmp, MAP_DIST)
d$U_km_semana  <- norm_txt(coalesce(d$F_km_v1, d$F_km_v23))
d$U_antiguedad <- norm_txt(d$F_antiguedad)
d$completo_seccion_principal <- !is.na(d$P03_dist_habitual)

registrar("Unificación", "U_tipo", "Se unifican 'Carreras trail'/'Carreras trial' como 'Carreras de trail'.",
          "Misma opción escrita distinto entre versiones.", n_tipo, "Objetiva")
registrar("Unificación", "U_dist_rango", "Se unifican '15km a 21 km' y '5km a 15 km' (espacio sobrante).",
          "Misma categoría escrita de dos formas.", n_dist, "Objetiva")
registrar("Unificación", "U_edad, U_fin, U_tipo, U_dist_rango, U_km_semana, U_antiguedad",
          "Se combinan los filtros de V1 y V2/V3 en una columna (originales intactas).",
          "Cada participante respondió una sola versión (verificado).", sum(!is.na(d$U_edad)), "Objetiva")
table(d$U_edad, useNA = "ifany")

# Criterios de inclusión de la Etapa 1 (marcas, no eliminación) ---------
# ---- criterios-e1 ----
EDAD_OK    <- c("25 a 33 años", "34 a 41 años", "42 a 50 años", "25 a 50 años", "25 a 34 años", "35 a 44 años")
EDAD_INDET <- c("45 a 54 años")
EDAD_FUERA <- c("55 a 60 años", "51 años en adelante", "18 a 25 años")
ANT_OK     <- c("Entre 1 a 5 años", "Más de 5 años", "Entre 6 meses a 1 año", "Hace más de un año", "Entre 6 meses y un año")

d$C_edad <- case_when(d$U_edad %in% EDAD_OK ~ "Cumple", d$U_edad %in% EDAD_INDET ~ "No verificable (45-54)",
                      d$U_edad %in% EDAD_FUERA ~ "No cumple", TRUE ~ "Sin dato")
d$C_compite <- case_when(es(d$U_fin, "Compite (entrena para carreras)") ~ "Cumple",
                         is.na(d$U_fin) ~ "Sin dato", TRUE ~ "No cumple")
d$C_calle <- case_when(es(d$U_tipo, "Carreras de calle") ~ "Cumple",
                       es(d$U_tipo, "Carreras de trail") ~ "No cumple (solo trail)",
                       es(d$U_tipo, "Ambas") ~ "Revisar (calle y trail)",
                       is.na(d$U_tipo) ~ "Sin dato", TRUE ~ "No cumple")
d$C_distancia <- case_when(d$U_dist_rango %in% c("5km a 15km", "15km a 21km") ~ "Cumple",
                           is.na(d$U_dist_rango) ~ "Sin dato", TRUE ~ "No cumple")
d$C_km_semana <- case_when(d$U_km_semana %in% c("12km a 25km semanales", "25km a 40km semanales") ~ "Cumple",
                           is.na(d$U_km_semana) ~ "Sin dato", TRUE ~ "No cumple")
d$C_antiguedad <- case_when(d$U_antiguedad %in% ANT_OK ~ "Cumple", is.na(d$U_antiguedad) ~ "Sin dato", TRUE ~ "No cumple")
d$C_nacionalidad <- "No verificable (no se preguntó)"

d$M205_analisis_previo <- startsWith(d$version_form, "V3") & d$completo_seccion_principal
crit_cols <- c("C_compite", "C_calle", "C_distancia", "C_km_semana", "C_antiguedad")
d$cumple_filtros_excepto_edad <- rowSums(d[crit_cols] == "Cumple") == length(crit_cols)
d$M_candidatas_excluidas <- !d$M205_analisis_previo & d$completo_seccion_principal & d$cumple_filtros_excepto_edad
registrar("Criterios", "C_* y M205_analisis_previo", "Se marcan los criterios de inclusión y la muestra de 205 usada antes.",
          "Permite ver qué criterio cumple cada participante sin eliminar a nadie.", N_ORIG, "Objetiva")
c(M205 = sum(d$M205_analisis_previo), candidatas_excluidas = sum(d$M_candidatas_excluidas))

# Normalización de respuestas Sí/No y preguntas que no correspondían ----
# ---- normalizacion-sino ----
sino <- function(x) {
  v <- norm_txt(x)
  t <- str_replace_all(str_to_upper(v), "Í", "I")
  v[es(t, "SI")] <- "Sí"
  v[es(t, "NO")] <- "No"
  v                        # p. ej. 'Sí, No' queda tal cual para revisión
}
SINO <- c("apto_fisico", "P06_entren_progresivo", "P07_entren_integral", "P08_otro_deporte", "P10_acompanamiento",
          "P12_seguridad", "P14_lesion", "P16_medidas", "P20_salud_mental", "P23_medicacion",
          "P24_hidratacion", "P24_alimentacion", "P24_suplementos", grep("^P01_", CORTOS, value = TRUE))
cambiados <- 0
for (v in SINO) {
  nuevo <- sino(d[[v]])
  cambiados <- cambiados + sum(!is.na(d[[v]]) & nuevo != d[[v]], na.rm = TRUE)
  d[[paste0("U_", v)]] <- nuevo
}
registrar("Normalización", "U_ (preguntas Sí/No)", "Se uniforma 'Si'/'SÍ'/'Sí' como 'Sí'.",
          "Diferencia de tilde/mayúsculas; no cambia el significado.", cambiados, "Objetiva")

# P15 y P12: "No corresponde" en una columna nueva; la respuesta original queda intacta
d$U_P15_modifico <- norm_txt(d$P15_modifico)
m15 <- es(d$U_P14_lesion, "No") & !is.na(d$U_P15_modifico)
d$U_P15_modifico[es(d$U_P14_lesion, "No")] <- "No corresponde (sin lesión en P14)"
registrar("No corresponde", "U_P15_modifico", "Si P14 = 'No', P15 se marca 'No corresponde'.",
          "P15 no tenía salto lógico; esas respuestas no describen una lesión real.", sum(m15), "Objetiva")
m12 <- es(d$U_P10_acompanamiento, "No") & !is.na(d$P12_seguridad)
d$U_P12_seguridad[es(d$U_P10_acompanamiento, "No")] <- "No corresponde (sin acompañamiento en P10)"
registrar("No corresponde", "U_P12_seguridad", "Si P10 = 'No', P12 se marca 'No corresponde'.",
          "P12 pregunta por el resultado de consultas con 'estos profesionales'.", sum(m12), "Objetiva")

MAP_P26 <- c("Entrenador" = "Entrenador/a", "Running Team" = "Compañeros del Running Team")
p26_tmp <- norm_txt(d$P26_indicado_por)
d$U_P26_indicado_por <- recodificar(p26_tmp, MAP_P26)
registrar("Normalización", "U_P26_indicado_por", "'Entrenador' → 'Entrenador/a'; 'Running Team' → 'Compañeros del Running Team'.",
          "Texto libre que coincide con una opción existente. Los demás textos libres se tratan en FUE_P26_*.",
          sum(p26_tmp %in% names(MAP_P26)), "Objetiva (verificar)")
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
stopifnot(all((d$SEL_piloto == 1) == !startsWith(d$version_form, "V3")))   # fecha = versión
nueva("SEL_version_cod", as.integer(substr(d$version_form, 2, 2)))
registrar("Selección", "SEL_piloto, SEL_version_cod", "Se marca como piloto toda respuesta anterior al 19/06/2026. No se borra ninguna.",
          "Decisión aprobada: excluir el piloto del análisis principal mediante un indicador.", sum(d$SEL_piloto), "Decisión aprobada")

crit <- function(s) ifelse(s == "Cumple", 1, ifelse(startsWith(s, "No cumple"), 0, NA))
FILTROS <- c(SEL_f_compite = "C_compite", SEL_f_calle = "C_calle", SEL_f_distancia = "C_distancia",
             SEL_f_km_semana = "C_km_semana", SEL_f_antiguedad = "C_antiguedad")
for (k in names(FILTROS)) nueva(k, crit(d[[FILTROS[[k]]]]))
filtros_ok <- rowSums(d[names(FILTROS)] == 1, na.rm = TRUE) == length(FILTROS)
nueva("SEL_filtros_ok", b(filtros_ok))
nueva("SEL_completo", b(d$completo_seccion_principal))

E2550 <- c("25 a 33 años" = "Cumple", "34 a 41 años" = "Cumple", "42 a 50 años" = "Cumple", "25 a 50 años" = "Cumple",
           "25 a 34 años" = "Cumple", "35 a 44 años" = "Cumple", "45 a 54 años" = "No verificable",
           "18 a 25 años" = "No verificable", "55 a 60 años" = "No cumple", "51 años en adelante" = "No cumple")
E2560 <- c("25 a 33 años" = "Cumple", "34 a 41 años" = "Cumple", "42 a 50 años" = "Cumple", "25 a 50 años" = "Cumple",
           "25 a 34 años" = "Cumple", "35 a 44 años" = "Cumple", "45 a 54 años" = "Cumple", "55 a 60 años" = "Cumple",
           "18 a 25 años" = "No verificable", "51 años en adelante" = "No verificable")
nueva("SEL_edad_25_50", coalesce(unname(E2550[d$U_edad]), "Sin dato"))
nueva("SEL_edad_25_60", coalesce(unname(E2560[d$U_edad]), "Sin dato"))
registrar("Selección", "SEL_edad_25_50, SEL_edad_25_60", "Dos indicadores de edad: criterio original (25-50) y ampliado (25-60).",
          "Decisión aprobada (25-60). El original se conserva para sensibilidad. Un rango que cruza el límite queda 'No verificable'.",
          sum(d$SEL_edad_25_60 == "Cumple"), "Decisión aprobada",
          "Ninguna. Igual que Python, corrige '18 a 25' (No cumple en C_edad) a 'No verificable'")

muestra <- d$SEL_piloto == 0 & filtros_ok & d$completo_seccion_principal & d$SEL_edad_25_60 == "Cumple"
nueva("SEL_muestra_analitica", b(muestra))
nueva("SEL_sens_25_50_estricta", b(muestra & d$SEL_edad_25_50 == "Cumple"))
nueva("SEL_sens_25_50_amplia", b(muestra & d$SEL_edad_25_50 %in% c("Cumple", "No verificable")))
nueva("SEL_elegible_piloto", b(d$SEL_piloto == 1 & filtros_ok & d$completo_seccion_principal))

# Motivos de no inclusión (todos, en el orden del flujo)
f <- d[names(FILTROS)]
partes <- cbind(
  ifelse(d$SEL_piloto == 1, "Piloto (antes del 19/06/2026)", NA),
  ifelse(es(f$SEL_f_compite, 0), "No entrena para competir", NA),
  ifelse(es(f$SEL_f_calle, 0), "No corre carreras de calle", NA),
  ifelse(es(f$SEL_f_distancia, 0), "Distancia fuera de 5-21 km", NA),
  ifelse(es(f$SEL_f_km_semana, 0), "Km semanales fuera de 12-40", NA),
  ifelse(es(f$SEL_f_antiguedad, 0), "Antigüedad menor a 6 meses", NA),
  ifelse(rowSums(is.na(f)) > 0 & rowSums(f == 0, na.rm = TRUE) == 0, "Filtro sin dato o indeterminado", NA),
  ifelse(d$SEL_completo == 0, "No completó la sección principal", NA),
  ifelse(d$SEL_edad_25_60 != "Cumple", "Edad 25-60 no verificable o sin dato", NA))
motivos <- apply(partes, 1, function(r) paste(na.omit(r), collapse = "; "))
motivos[muestra] <- NA
nueva("SEL_motivos_no_inclusion", motivos)
nueva("SEL_motivo_principal", str_split_fixed(motivos, "; ", 2)[, 1] %>% na_if(""))
registrar("Selección", "SEL_muestra_analitica, SEL_sens_25_50_*, SEL_elegible_piloto, SEL_motivos_*",
          "Se define la muestra analítica con los criterios aprobados y dos submuestras de sensibilidad por edad.",
          "Analizar sin borrar registros; sensibilidad fijada de antemano. Nacionalidad, sexo y repetidas no son verificables.",
          sum(muestra), "Decisión aprobada")
M <- d$SEL_muestra_analitica == 1
stopifnot(all(M == d$M205_analisis_previo))
c(piloto = sum(d$SEL_piloto), muestra = sum(M), estricta = sum(d$SEL_sens_25_50_estricta),
  amplia = sum(d$SEL_sens_25_50_amplia), elegibles_piloto = sum(d$SEL_elegible_piloto))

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

# P26: lista cerrada -> entrenador, compañeros RT, salud, otra persona, categoría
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
  "No lo fue"                   = list(0, 0, 0, 0, "Nadie (sin indicación)"))
p26 <- str_trim(d$U_P26_indicado_por)
desconocidos <- setdiff(unique(na.omit(p26[comp])), names(P26_MAPA))
if (length(desconocidos) > 0) stop("Textos de P26 sin regla: ", paste(desconocidos, collapse = " | "))
r26 <- comp & !is.na(p26)
m26 <- function(i) {
  v <- sapply(p26, function(x) if (!is.na(x) && x %in% names(P26_MAPA)) P26_MAPA[[x]][[i]] else NA)
  v <- unname(v); v[!r26] <- NA; v
}
nueva("FUE_P26_cat", as.character(m26(5)))
nueva("FUE_P26_entrenador", as.numeric(m26(1)))
nueva("FUE_P26_companeros_rt", as.numeric(m26(2)))
e26 <- d$FUE_P26_entrenador; c26 <- d$FUE_P26_companeros_rt
rt26 <- ifelse(es(e26, 1) | es(c26, 1), 1, ifelse(es(e26, 0) & es(c26, 0), 0, NA)); rt26[!r26] <- NA
nueva("FUE_P26_rt_o_entrenador", rt26)
nueva("FUE_P26_salud", as.numeric(m26(3)))
registrar("Fuentes", "FUE_P26_*", paste("Recodificación de P26:", paste0("'", names(P26_MAPA), "' → ",
          sapply(P26_MAPA, `[[`, 5), collapse = "; ")),
          "Lista cerrada: solo se recodifican textos con una profesión explícita; 'PROFESOR' no se asume entrenador. Denominador: quienes respondieron P26.",
          sum(r26), "Estadística (a validar)")
c(P18_rt_coach = sum(d$FUE_P18_rt_o_coach[M], na.rm = TRUE), P18_respondieron = sum(!is.na(d$FUE_P18_rt_o_coach[M])),
  P21_entrenador = sum(d$FUE_P21_entrenador[M], na.rm = TRUE), P21_denominador = sum(!is.na(d$FUE_P21_entrenador[M])))

# Tipología de inconsistencias ------------------------------------------
# ---- inconsistencias ----
nueva("INC_P10no_P11_salud", b(es(d$U_P10_acompanamiento, "No") & alguno_1(d, paste0("P11_", SAN11)), comp))
nueva("INC_P10no_P11_otros_o_ef", b(es(d$U_P10_acompanamiento, "No") & resp11 & !alguno_1(d, paste0("P11_", SAN11)), comp))
TIPO_INC <- list(
  INC_n_contradicciones = c("I04_P14_si_y_no", "INC_P10no_P11_salud", "I07_P16no_con_P17", "I09_P20no_con_P21",
                            "I15_P13_ninguno_y_profesional", "I17_P19_ninguno_y_profesional", "I18_P05_ninguna_y_otra",
                            "I19_P10si_P19ninguno", "I20_P10no_P19profesional", "I21_P01_alcohol_si_y_no"),
  INC_n_no_corresponde  = c("I03_P10no_con_P12", "I05_P14no_con_P15", "I14_sin_entrenador_con_P06_P07", "I10_P20no_con_P22"),
  INC_n_omisiones       = c("I02_P10si_sin_P11", "I06_P14si_sin_P15", "I08_P16si_sin_P17", "I11_P20si_sin_P21"),
  INC_n_ambiguas        = c("INC_P10no_P11_otros_o_ef", "I12_P24supl_no_con_P25", "I13_P24supl_no_con_P26",
                            "I16_P13_ninguno_marcado", "INC_rehab_sin_lesion"),
  INC_n_faltantes       = c("I22_P24_alim_vacia", "I23_P13_vacia", "I24_P18_vacia"))
NOMBRE_TIPO <- c(INC_n_contradicciones = "Contradicción real", INC_n_no_corresponde = "Respuesta a pregunta que no correspondía",
                 INC_n_omisiones = "Omisión en pregunta de seguimiento", INC_n_ambiguas = "Ambigua o compatible",
                 INC_n_faltantes = "Dato faltante")
for (nm in names(TIPO_INC)) nueva(nm, ifelse(comp, rowSums(d[TIPO_INC[[nm]]], na.rm = TRUE), NA))
registrar("Inconsistencias", "INC_P10no_P11_*, INC_n_*", "Se clasifican las marcas I01-I24 (y las nuevas) en cinco tipos. I01 se divide en dos.",
          "9 de los 10 casos de I01 no contradicen la redacción de P10. Ninguna respuesta se corrige.", sum(comp), "Estadística (a validar)")
sapply(names(TIPO_INC), function(nm) sum(d[[nm]][M] > 0))
COLS_E3 <- names(d)
c(columnas_hasta_etapa3 = length(COLS_E3))

# Revisión crítica del indicador de autocuidado -------------------------
# ---- indicador-alternativa ----
nueva("R_AUT_indice_sin_C6", rowSums(d[AUTC[1:5]]))
registrar("Autocuidado (R)", "R_AUT_indice_sin_C6",
          "Alternativa de sensibilidad: suma de C1 a C5 (0 a 5), sin el componente de salud mental (P20).",
          "C6 es el componente conceptualmente más discutible (pendiente N.º 4 de la Etapa 3). Definida antes de cualquier cruce con la distancia. NO aprobada.",
          sum(!is.na(d$R_AUT_indice_sin_C6)), "Propuesta (requiere validación del equipo)",
          "Columna nueva solo en R; no existe en Python")
table(R_AUT_indice_sin_C6 = d$R_AUT_indice_sin_C6[M])

# Revisión crítica del procesamiento de Python --------------------------
# ---- revision-critica ----
w <- d[M, ]
rev <- list()
# Programación 1: regla P10 = No + P11 sin opciones reconocidas (caería en una etiqueta equivocada)
rev$p11_sin_opciones_p10no <- sum(comp & es(d$U_P10_acompanamiento, "No") & resp11 & ns11 == 0 & !pef11 & !otr11)
# Programación 2: 'Ninguno' + solo profesor de EF: el estado dice contradicción pero PYR_salud_* la toma como válida
rev$pyr_ninguno_ef <- sum(comp & grid & nin13 & !is.na(d$P13_prof_ef) & !marc13(SAN13) & is.na(d$P13_otro))
# Programación 3: P21 con 'Psiquiatra' y otro texto en el mismo campo (el otro texto se pierde en FUE_P21_otras)
rev$p21_psiq_y_otro <- sum(apl21 & str_detect(tl21, "Psiquiatra") & str_trim(str_remove(tl21, "Psiquiatra[^,]*")) != "")
# Programación 4: controles de calidad de Python marcados 'OK' sin comparar nada (siempre verdaderos)
# (se cuenta en la tabla de comparación; ver sección 6)
# Metodología: cuánto cambiaría el recuento de contradicciones con una tipología alternativa (NO se aplica)
alt_contra <- setdiff(TIPO_INC$INC_n_contradicciones, c("I09_P20no_con_P21", "I19_P10si_P19ninguno", "I20_P10no_P19profesional"))
rev$contra_actual <- sum(w$INC_n_contradicciones > 0)
rev$contra_alternativa <- sum(rowSums(w[alt_contra], na.rm = TRUE) > 0)
rev$I09_en_muestra <- sum(w$I09_P20no_con_P21); rev$I10_en_muestra <- sum(w$I10_P20no_con_P22)
rev$I19_I20_en_muestra <- sum(w$I19_P10si_P19ninguno | w$I20_P10no_P19profesional)
rev$P10no_solo_EF <- sum(w$ACP_estado_P11 == "P10 No, P11 solo profesor de EF: compatible (P10 pregunta por profesionales de la salud)", na.rm = TRUE)
rev$P10si_solo_EF <- sum(w$ACP_P10_autorreporte == 1 & w$ACP_tipo_P11 == "Solo profesor de EF", na.rm = TRUE)
rev$con_dato_faltante <- sum(w$INC_n_faltantes > 0)
unlist(rev)

# =============================================================================
# CONTROL DE CALIDAD
# =============================================================================
# ---- control-calidad ----
QC <- list()
qc <- function(grupo, control, esperado, observado, ok = NA, comentario = "") {
  QC[[length(QC) + 1]] <<- data.frame(grupo = grupo, control = control, esperado = as.character(esperado),
    observado = as.character(observado),
    resultado = if (is.na(ok)) "Informativo" else if (isTRUE(ok)) "OK" else "REVISAR",
    comentario = comentario, stringsAsFactors = FALSE)
}
w <- d[M, ]
frec <- function(x) { t <- table(x, useNA = "ifany"); paste0(names(t), ": ", t, collapse = "; ") }

# Conservación
qc("Conservación", "Registros antes y después del procesamiento", N_ORIG, nrow(d), nrow(d) == 815)
qc("Conservación", "ID único (R#### = fila del Excel original)", "815 distintos", length(unique(d$ID)), !anyDuplicated(d$ID))
relectura <- normalizar_saltos(read_excel(RUTA_BASE, col_types = tipos, trim_ws = FALSE, .name_repair = "minimal"))
iguales <- all(mapply(function(a, b) identical(a, b), d[CORTOS], relectura))
qc("Conservación", "Las 65 columnas originales son idénticas a una relectura independiente del Excel (con la misma normalización de saltos de línea)", "Sí", ifelse(iguales, "Sí", "No"), iguales)
e1_iguales <- all(mapply(identical, d[COLS_E1], d_E1_copia[COLS_E1]))
qc("Conservación", "Las columnas de la Etapa 1 no cambiaron al construir las de la Etapa 3", "Sí", ifelse(e1_iguales, "Sí", "No"), e1_iguales)
qc("Conservación", "Ningún nombre de columna repetido", 0, sum(duplicated(names(d))), !anyDuplicated(names(d)))
qc("Conservación", "Columnas: 1 ID + 65 originales + Etapa 1 + Etapa 3 + R",
   "-", sprintf("1 + 65 + %d + %d + %d = %d", length(COLS_E1) - 66, length(COLS_E3) - length(COLS_E1),
                ncol(d) - length(COLS_E3), ncol(d)))

# Correspondencia original -> transformada
corr_sino <- all(sapply(SINO, function(v) {
  o <- norm_txt(d[[v]]); u <- d[[paste0("U_", v)]]
  if (v == "P12_seguridad") { keep <- !es(d$U_P10_acompanamiento, "No"); o <- o[keep]; u <- u[keep] }
  clave <- function(x) str_replace_all(str_to_upper(x), "Í", "I")   # ignora tildes y mayúsculas
  identical(is.na(o), is.na(u)) && all(clave(o) == clave(u), na.rm = TRUE)
}))
qc("Correspondencia", "Cada U_* Sí/No coincide con su original salvo tildes/mayúsculas (y 'No corresponde' donde aplica)", "Sí", ifelse(corr_sino, "Sí", "No"), corr_sino)
corr_multi <- all(sapply(names(MULTI), function(col) {
  pref <- str_extract(col, "^[^_]+")
  identical(is.na(d[[col]]) | str_trim(d[[col]]) == "", is.na(d[[paste0(pref, "_", names(MULTI[[col]])[1])]]))
}))
qc("Correspondencia", "Selección múltiple: vacío en la columna 0/1 si y solo si la pregunta original está vacía", "Sí", ifelse(corr_multi, "Sí", "No"), corr_multi)
qc("Correspondencia", "U_P15: con P14 = No siempre 'No corresponde'", 0,
   sum(es(d$U_P14_lesion, "No") & d$U_P15_modifico != "No corresponde (sin lesión en P14)"),
   sum(es(d$U_P14_lesion, "No") & d$U_P15_modifico != "No corresponde (sin lesión en P14)") == 0)
tab_dist <- table(w$P03_dist_habitual, w$DIST_P03_km)
qc("Correspondencia", "P03 → DIST_P03_km sin discrepancias (muestra)", "0 fuera de la diagonal",
   sum(tab_dist) - sum(diag(tab_dist[c("5km", "10km", "15km", "21km"), c("5", "10", "15", "21")])),
   sum(tab_dist) == sum(diag(tab_dist[c("5km", "10km", "15km", "21km"), c("5", "10", "15", "21")])))

# Frecuencias recodificadas
qc("Frecuencias", "Versión del formulario", "V1 14; V2 133; V3 668", frec(d$version_form),
   all(table(d$version_form)[c("V1 (27/05-09/06)", "V2 (11/06-18/06)", "V3 (19/06-01/10)")] == c(14, 133, 668)))
qc("Frecuencias", "U_tipo (base completa)", "-", frec(d$U_tipo))
qc("Frecuencias", "U_dist_rango (base completa)", "-", frec(d$U_dist_rango))
qc("Frecuencias", "U_P10_acompanamiento (muestra)", "Sí 157; No 48", frec(w$U_P10_acompanamiento),
   sum(w$U_P10_acompanamiento == "Sí") == 157 && sum(w$U_P10_acompanamiento == "No") == 48)
qc("Frecuencias", "P03 en la muestra: 5 / 10 / 15 / 21 km", "22 / 110 / 38 / 35",
   paste(sapply(c(5, 10, 15, 21), function(k) sum(w$DIST_P03_km == k)), collapse = " / "),
   all(sapply(c(5, 10, 15, 21), function(k) sum(w$DIST_P03_km == k)) == c(22, 110, 38, 35)))
qc("Frecuencias", "Distancia agrupada corta / larga", "132 / 73",
   paste(sum(w$DIST_P03_grupo == "Corta (5-10 km)"), sum(w$DIST_P03_grupo == "Larga (15-21 km)"), sep = " / "),
   sum(w$DIST_P03_grupo == "Corta (5-10 km)") == 132)
qc("Frecuencias", "Pertenecen a un running team (muestra)", 152, sum(w$RT_P04_pertenece, na.rm = TRUE), sum(w$RT_P04_pertenece, na.rm = TRUE) == 152)
for (v in c("ACP_general_P11", "ACP_salud_P11", "ACP_general_P19", "ACP_salud_P19")) {
  s <- w[[v]]; qc("Frecuencias", paste0(v, ": 1 / 0 / vacío (muestra)"), "-",
                  sprintf("%d / %d / %d", sum(s == 1, na.rm = TRUE), sum(s == 0, na.rm = TRUE), sum(is.na(s))))
}
qc("Frecuencias", "LES_P14_lesion: Sí / No / ambigua (muestra)", "108 / 95 / 2",
   sprintf("%d / %d / %d", sum(w$LES_P14_lesion == 1, na.rm = TRUE), sum(w$LES_P14_lesion == 0, na.rm = TRUE), sum(is.na(w$LES_P14_lesion))),
   sum(w$LES_P14_lesion == 1, na.rm = TRUE) == 108 && sum(w$LES_P14_lesion == 0, na.rm = TRUE) == 95)
qc("Frecuencias", "P18: nombran running team o coach / respondieron", "121 / 196",
   paste(sum(w$FUE_P18_rt_o_coach, na.rm = TRUE), sum(!is.na(w$FUE_P18_rt_o_coach)), sep = " / "),
   sum(w$FUE_P18_rt_o_coach, na.rm = TRUE) == 121 && sum(!is.na(w$FUE_P18_rt_o_coach)) == 196)

# Faltantes
qc("Faltantes", "Respuestas originales vacías en la muestra (columnas P01-P27, sin texto abierto)", "-",
   sum(is.na(w[grep("^P\\d\\d_", CORTOS, value = TRUE)])))
qc("Faltantes", "Componentes del indicador sin respuesta válida (muestra)", 0, sum(is.na(w[AUTC])), sum(is.na(w[AUTC])) == 0)
qc("Faltantes", "Nunca se reemplazó un vacío por 0: componentes NA en la base completa = NA en el original", "Sí",
   ifelse(all(is.na(d$AUT_C4_P24_hidratacion) == !(d$U_P24_hidratacion %in% c("Sí", "No"))), "Sí", "No"),
   all(is.na(d$AUT_C4_P24_hidratacion) == !(d$U_P24_hidratacion %in% c("Sí", "No"))))

# Inconsistencias
for (nm in names(TIPO_INC)) qc("Inconsistencias", paste0("Participantes con al menos una marca: ", NOMBRE_TIPO[[nm]], " (muestra)"),
                               "-", sum(w[[nm]] > 0), NA,
                               if (nm == "INC_n_contradicciones") "La Etapa 2 informaba 51; la Etapa 3 corrigió a 37 al separar I01" else "")
qc("Inconsistencias", "Registros con alguna marca I01-I21 (base completa)", "-", sum(d$n_inconsistencias > 0))

# Criterios de inclusión
qc("Selección", "Piloto (V1 + V2, antes del 19/06)", 147, sum(d$SEL_piloto), sum(d$SEL_piloto) == 147)
qc("Selección", "Muestra analítica = 205 de la Etapa 1", 205, sum(M), sum(M) == 205 && all(M == d$M205_analisis_previo))
qc("Selección", "Toda la muestra cumple los cinco filtros, completó, edad 25-60 y no es piloto", "205",
   sum(w$SEL_filtros_ok == 1 & w$SEL_completo == 1 & w$SEL_edad_25_60 == "Cumple" & w$SEL_piloto == 0),
   all(w$SEL_filtros_ok == 1 & w$SEL_completo == 1 & w$SEL_edad_25_60 == "Cumple" & w$SEL_piloto == 0))
qc("Selección", "Submuestras 25-50 estricta / amplia", "121 / 180",
   paste(sum(d$SEL_sens_25_50_estricta), sum(d$SEL_sens_25_50_amplia), sep = " / "),
   sum(d$SEL_sens_25_50_estricta) == 121 && sum(d$SEL_sens_25_50_amplia) == 180)
qc("Selección", "Elegibles del piloto (excluidas solo por ser piloto)", 15, sum(d$SEL_elegible_piloto), sum(d$SEL_elegible_piloto) == 15)
qc("Selección", "Todo registro fuera de la muestra tiene motivo", 0, sum(!M & is.na(d$SEL_motivos_no_inclusion)), sum(!M & is.na(d$SEL_motivos_no_inclusion)) == 0)
qc("Selección", "Duplicados exactos entre quienes completaron", 0, sum(d$posible_duplicado), NA, "No descarta respuestas repetidas con contenido distinto")

# Indicador
idx <- w$AUT_indice_exploratorio
qc("Autocuidado", "Participantes con indicador calculable (muestra)", 205, sum(!is.na(idx)), sum(!is.na(idx)) == 205)
qc("Autocuidado", "Rango teórico / observado del indicador", "0 a 6", paste(min(idx), "a", max(idx)), all(idx >= 0 & idx <= 6))
qc("Autocuidado", "Indicador = suma de sus seis componentes", "0 diferencias", sum(rowSums(w[AUTC]) != idx), all(rowSums(w[AUTC]) == idx))
qc("Autocuidado", "Componentes solo valen 0 o 1", "Sí", ifelse(all(unlist(w[AUTC]) %in% c(0, 1)), "Sí", "No"), all(unlist(w[AUTC]) %in% c(0, 1)))
qc("Autocuidado", "Distribución del indicador (valor: n)", "-", frec(idx), NA,
   sprintf("Máximo (6) en %d participantes (%.0f %%): efecto techo", sum(idx == 6), 100 * mean(idx == 6)))
for (cc in AUTC) qc("Autocuidado", paste0("Frecuencia de ", cc, " = 1"), "-",
                    sprintf("%d de %d (%.0f %%)", sum(w[[cc]]), sum(!is.na(w[[cc]])), 100 * mean(w[[cc]])))
alt <- w$R_AUT_indice_sin_C6
qc("Autocuidado", "Alternativa R_AUT_indice_sin_C6: rango y coherencia (= indicador − C6)", "0 a 5; 0 diferencias",
   sprintf("%d a %d; %d diferencias", min(alt), max(alt), sum(alt != idx - w$AUT_C6_P20_salud_mental)),
   all(alt >= 0 & alt <= 5) && all(alt == idx - w$AUT_C6_P20_salud_mental))

# Coherencias lógicas
qc("Coherencia", "Salud = 1 implica general = 1 (P11 y P19)", 0,
   sum(es(w$ACP_salud_P11, 1) & !es(w$ACP_general_P11, 1)) + sum(es(w$ACP_salud_P19, 1) & !es(w$ACP_general_P19, 1)),
   sum(es(w$ACP_salud_P11, 1) & !es(w$ACP_general_P11, 1)) + sum(es(w$ACP_salud_P19, 1) & !es(w$ACP_general_P19, 1)) == 0)
qc("Coherencia", "N.º tipos salud ≤ n.º tipos general (P11)", 0, sum(w$ACP_n_tipos_salud_P11 > w$ACP_n_tipos_general_P11, na.rm = TRUE),
   sum(w$ACP_n_tipos_salud_P11 > w$ACP_n_tipos_general_P11, na.rm = TRUE) == 0)
qc("Coherencia", "Sin lesión y con valor en LES_modifico_actividad", 0, sum(es(w$LES_P14_lesion, 0) & !is.na(w$LES_modifico_actividad)),
   sum(es(w$LES_P14_lesion, 0) & !is.na(w$LES_modifico_actividad)) == 0)
qc("Coherencia", "P10 Sí con solo profesor de EF en P11", "14 (Etapa 2)", rev$P10si_solo_EF, rev$P10si_solo_EF == 14)

QCDF <- do.call(rbind, QC)
table(QCDF$resultado)
QCDF

# =============================================================================
# COMPARACIÓN CON LOS RESULTADOS DE PYTHON
# =============================================================================
# ---- comparacion ----
a_texto_salida <- function(x) {        # forma en que una columna se exporta (lógicos como Sí/No)
  if (is.logical(x)) return(ifelse(is.na(x), NA, ifelse(x, "Sí", "No")))
  x
}
comparar_col <- function(r, p) {
  r <- a_texto_salida(r)
  if (inherits(r, "POSIXct")) {
    pp <- as.POSIXct(p, tz = "UTC", format = "%Y-%m-%d %H:%M:%OS")
    igual <- (is.na(r) & is.na(pp)) | (!is.na(r) & !is.na(pp) & abs(as.numeric(r) - as.numeric(pp)) < 0.001)
    return(igual)
  }
  rn <- suppressWarnings(as.numeric(r)); pn <- suppressWarnings(as.numeric(p))
  num <- !is.na(rn) & !is.na(pn)
  txt_r <- str_replace_all(as.character(r), "\r\n", "\n")   # ver nota sobre saltos de línea
  igual <- (is.na(r) & is.na(p)) |
           (num & abs(rn - pn) < 1e-9) |
           (!num & !is.na(r) & !is.na(p) & txt_r == p)
  attr(igual, "solo_salto") <- !num & !is.na(r) & !is.na(p) & as.character(r) != p & txt_r == p
  igual
}
if (file.exists(RUTA_PY_BASE)) {
  py <- read_csv(RUTA_PY_BASE, col_types = cols(.default = col_character()), na = "", trim_ws = FALSE,
                 locale = locale(encoding = "UTF-8"), progress = FALSE)
  py <- as.data.frame(py)
  stopifnot(nrow(py) == nrow(d), all(py$ID == d$ID))
  comunes <- intersect(names(py), names(d))
  COMP <- data.frame(columna = names(d),
                     en_python = names(d) %in% names(py),
                     posicion_igual = names(d) == c(names(py), rep(NA, max(0, ncol(d) - ncol(py))))[seq_len(ncol(d))],
                     stringsAsFactors = FALSE)
  COMP$celdas_iguales <- NA_integer_; COMP$celdas_distintas <- NA_integer_; COMP$solo_salto_linea <- NA_integer_
  COMP$ejemplo_diferencia <- ""
  for (cname in comunes) {
    ig <- comparar_col(d[[cname]], py[[cname]])
    i <- match(cname, COMP$columna)
    COMP$celdas_iguales[i] <- sum(ig); COMP$celdas_distintas[i] <- sum(!ig)
    COMP$solo_salto_linea[i] <- sum(attr(ig, "solo_salto"))
    if (any(!ig)) { j <- which(!ig)[1]
      COMP$ejemplo_diferencia[i] <- sprintf("%s: R='%s' / Python='%s'", d$ID[j], a_texto_salida(d[[cname]])[j], py[[cname]][j]) }
  }
  COMP$resultado <- ifelse(!COMP$en_python, "Solo en R (columna nueva)",
                           ifelse(COMP$celdas_distintas > 0, "DIFERENTE",
                                  ifelse(COMP$solo_salto_linea > 0, "Idéntica (salvo salto de línea \\r\\n en texto libre)", "Idéntica")))
  COMP$origen <- case_when(COMP$columna %in% c("ID", CORTOS) ~ "Original / ID",
                           COMP$columna %in% COLS_E1 ~ "Etapa 1",
                           COMP$columna %in% COLS_E3 ~ "Etapa 3",
                           TRUE ~ "R")
  solo_python <- setdiff(names(py), names(d))
  resumen_comp <- COMP %>% group_by(origen) %>%
    summarise(columnas = n(), identicas = sum(startsWith(resultado, "Idéntica")),
              diferentes = sum(resultado == "DIFERENTE"), solo_R = sum(resultado == "Solo en R (columna nueva)"), .groups = "drop")
  print(resumen_comp)
  cat("Columnas de Python que faltan en R:", length(solo_python), "\n")
  cat("Mismo orden de columnas que Python (las comunes):", all(names(d)[seq_len(ncol(py))] == names(py)), "\n")
} else {
  COMP <- data.frame(columna = names(d), resultado = "Sin comparar (no se encontró la base de Python)")
  solo_python <- character(0)
}

# ---- comparacion-cifras ----
# Cifras clave: el valor "observado" de Python (control_calidad_etapa3.csv) contra el mismo cálculo en R
CIFRAS <- data.frame()
if (file.exists(RUTA_PY_QC)) {
  pyqc <- read_csv(RUTA_PY_QC, col_types = cols(.default = col_character()), progress = FALSE)
  obs_py <- function(ctrl) { v <- pyqc$observado[pyqc$control == ctrl]; if (length(v)) v[1] else NA }
  fmt_tab <- function(x) { t <- sort(table(x), decreasing = TRUE); paste0(names(t), ": ", t, collapse = "; ") }
  cifra <- function(concepto, ctrl_py, valor_r, comentario = "") {
    vp <- obs_py(ctrl_py)
    data.frame(concepto = concepto, python = vp, R = as.character(valor_r),
               coincide = ifelse(is.na(vp), "Sin dato en Python", ifelse(vp == as.character(valor_r), "Sí", "No")),
               comentario = comentario, stringsAsFactors = FALSE)
  }
  CIFRAS <- rbind(
    cifra("Registros", "Registros antes y después", nrow(d)),
    cifra("Piloto", "Respuestas del piloto (V1 + V2, antes del 19/06)", sum(d$SEL_piloto)),
    cifra("Versión final (V3)", "Respuestas de la versión final (V3)", sum(d$SEL_version_cod == 3)),
    cifra("Muestra analítica", "Muestra analítica (además edad 25-60)", sum(M)),
    cifra("Submuestras 25-50 estricta / amplia", "Submuestra 25-50 estricta / amplia",
          paste(sum(d$SEL_sens_25_50_estricta), sum(d$SEL_sens_25_50_amplia), sep = " / ")),
    cifra("Elegibles del piloto", "Elegibles del piloto (excluidas solo por ser piloto)", sum(d$SEL_elegible_piloto)),
    cifra("Distancia 5/10/15/21 km", "P03 en la muestra: 5 / 10 / 15 / 21 km",
          paste(sapply(c(5, 10, 15, 21), function(k) sum(w$DIST_P03_km == k)), collapse = " / ")),
    cifra("Distribución del indicador", "Distribución del indicador (valor: n)",
          paste0(names(table(idx)), ": ", table(idx), collapse = "; ")),
    cifra("Rango observado del indicador", "Rango teórico / observado", paste(min(idx), "a", max(idx))),
    cifra("ACP_salud_P11 1/0/vacío", "ACP_salud_P11: 1 / 0 / vacío",
          sprintf("%d / %d / %d", sum(w$ACP_salud_P11 == 1, na.rm = TRUE), sum(w$ACP_salud_P11 == 0, na.rm = TRUE), sum(is.na(w$ACP_salud_P11)))),
    cifra("ACP_general_P11 1/0/vacío", "ACP_general_P11: 1 / 0 / vacío",
          sprintf("%d / %d / %d", sum(w$ACP_general_P11 == 1, na.rm = TRUE), sum(w$ACP_general_P11 == 0, na.rm = TRUE), sum(is.na(w$ACP_general_P11)))),
    cifra("ACP_tipo_P11", "ACP_tipo_P11 (n)", fmt_tab(w$ACP_tipo_P11)),
    cifra("INC_ACP_P10_P11_P19", "INC_ACP_P10_P11_P19 (n)", fmt_tab(w$INC_ACP_P10_P11_P19)),
    cifra("Lesión Sí/No/ambigua", "LES_P14_lesion: Sí / No / ambigua",
          sprintf("%d / %d / %d", sum(w$LES_P14_lesion == 1, na.rm = TRUE), sum(w$LES_P14_lesion == 0, na.rm = TRUE), sum(is.na(w$LES_P14_lesion)))),
    cifra("P18 running team o coach", "P18: nombran running team o coach / respondieron",
          paste(sum(w$FUE_P18_rt_o_coach, na.rm = TRUE), sum(!is.na(w$FUE_P18_rt_o_coach)), sep = " / ")),
    cifra("P21 entrenador", "P21 (P20 Sí): entrenador / denominador",
          paste(sum(w$FUE_P21_entrenador, na.rm = TRUE), sum(!is.na(w$FUE_P21_entrenador)), sep = " / ")),
    cifra("P26 entrenador o compañeros", "P26: entrenador o compañeros / determinable / respondieron",
          paste(sum(w$FUE_P26_rt_o_entrenador, na.rm = TRUE), sum(!is.na(w$FUE_P26_rt_o_entrenador)), sum(!is.na(w$FUE_P26_cat)), sep = " / ")),
    cifra("Contradicción real (participantes)", "Participantes con al menos una marca: Contradicción real", sum(w$INC_n_contradicciones > 0)),
    cifra("Respuesta que no correspondía", "Participantes con al menos una marca: Respuesta a pregunta que no correspondía", sum(w$INC_n_no_corresponde > 0)),
    cifra("Omisiones", "Participantes con al menos una marca: Omisión en pregunta de seguimiento", sum(w$INC_n_omisiones > 0)),
    cifra("Ambiguas", "Participantes con al menos una marca: Ambigua o compatible", sum(w$INC_n_ambiguas > 0)),
    cifra("Faltantes", "Participantes con al menos una marca: Dato faltante", sum(w$INC_n_faltantes > 0)),
    cifra("Controles de Python siempre 'OK' sin comparación", "Registros antes y después",
          NA, sprintf("%d de %d filas del control de Python tienen esperado '-' o un valor que no se compara; R las rotula 'Informativo'",
                      sum(pyqc$esperado == "-" | str_detect(pyqc$esperado, "Etapa 2")), nrow(pyqc))))
  CIFRAS$coincide[nrow(CIFRAS)] <- "No aplica"; CIFRAS$python[nrow(CIFRAS)] <- "-"; CIFRAS$R[nrow(CIFRAS)] <- "-"
}
if (file.exists(RUTA_PY_FLUJO)) {
  pyflujo <- read_csv(RUTA_PY_FLUJO, col_types = cols(.default = col_character()), progress = FALSE)
}
CIFRAS

# =============================================================================
# VISUALIZACIÓN INICIAL
# =============================================================================
# ---- graficos-config ----
AZUL <- "#257de0"; NARANJA <- "#f47230"; GRIS <- "#b8b8b8"; TEXTO2 <- "#666666"
tema <- theme_minimal(base_size = 11) +
  theme(panel.grid.major.y = element_blank(), panel.grid.minor = element_blank(),
        plot.title = element_text(face = "bold", size = 12), plot.subtitle = element_text(color = TEXTO2),
        plot.caption = element_text(color = TEXTO2, hjust = 0), plot.title.position = "plot",
        plot.caption.position = "plot")
guardar <- function(g, nombre, alto = 4.8) {
  if (!is.null(g$labels$caption)) g$labels$caption <- str_wrap(g$labels$caption, 115)   # nota al pie en varias líneas
  ggsave(file.path(SALIDA, "graficos", paste0(nombre, ".png")), g, width = 8, height = alto, dpi = 150, bg = "white")
  g
}
# Barras horizontales con etiqueta "n (%)"
barras <- function(df, x, n, titulo, subtitulo, denom, caption = NULL, color = AZUL) {
  df$etq <- sprintf("%d (%.0f %%)", df[[n]], 100 * df[[n]] / denom)
  ggplot(df, aes(x = .data[[n]], y = .data[[x]])) +
    geom_col(fill = color, width = 0.7) +
    geom_text(aes(label = etq), hjust = -0.1, size = 3.3, color = "#191919") +
    scale_x_continuous(expand = expansion(mult = c(0, 0.25))) +
    labs(title = titulo, subtitle = subtitulo, x = "Participantes", y = NULL, caption = caption) + tema
}

# Gráficos de diagnóstico -----------------------------------------------
# · Flujo de selección de participantes -----------------------------------
# ---- g-flujo ----
v3 <- d[d$SEL_version_cod == 3, ]
pasos <- list(c("SEL_f_compite", "Entrenan para competir"), c("SEL_f_calle", "Carreras de calle"),
              c("SEL_f_distancia", "Distancias 5-21 km (filtro)"), c("SEL_f_km_semana", "12-40 km semanales"),
              c("SEL_f_antiguedad", "6 meses o más corriendo"))
FLUJO <- data.frame(Paso = c("1. Respuestas registradas", "2. Versión final (desde 19/06/2026)"),
                    Quedan = c(N_ORIG, nrow(v3)), Salen = c(NA, sum(d$SEL_piloto)),
                    Motivo = c("-", "Piloto: V1 (14) y V2 (133). Incluye 15 que cumplían filtros y completaron."))
x <- v3
for (i in seq_along(pasos)) {
  antes <- nrow(x); x <- x[es(x[[pasos[[i]][1]]], 1), ]
  FLUJO <- rbind(FLUJO, data.frame(Paso = paste0(i + 2, ". ", pasos[[i]][2]), Quedan = nrow(x), Salen = antes - nrow(x), Motivo = "No cumple el filtro"))
}
antes <- nrow(x); x <- x[x$SEL_completo == 1, ]
FLUJO <- rbind(FLUJO, data.frame(Paso = "8. Completaron la sección principal", Quedan = nrow(x), Salen = antes - nrow(x), Motivo = "Incompletos"))
antes <- nrow(x); x <- x[x$SEL_edad_25_60 == "Cumple", ]
FLUJO <- rbind(FLUJO, data.frame(Paso = "9. Edad 25-60 = MUESTRA ANALÍTICA", Quedan = nrow(x), Salen = antes - nrow(x), Motivo = "El formulario final solo ofrecía rangos de 25 a 60"))
FLUJO <- rbind(FLUJO,
  data.frame(Paso = "Sensibilidad: edad 25-50 estricta", Quedan = sum(d$SEL_sens_25_50_estricta), Salen = sum(M) - sum(d$SEL_sens_25_50_estricta), Motivo = "59 de 45-54 (no verificable) y 25 de 55-60"),
  data.frame(Paso = "Sensibilidad: edad 25-50 amplia", Quedan = sum(d$SEL_sens_25_50_amplia), Salen = sum(M) - sum(d$SEL_sens_25_50_amplia), Motivo = "25 de 55-60"))
if (exists("pyflujo")) FLUJO$Quedan_en_Python <- as.integer(pyflujo$Quedan[seq_len(nrow(FLUJO))])
FLUJO

fl <- FLUJO[1:9, ]
fl$Paso <- factor(fl$Paso, levels = rev(fl$Paso))
fl$etq <- ifelse(is.na(fl$Salen), as.character(fl$Quedan), sprintf("%d  (salen %d)", fl$Quedan, fl$Salen))
g <- ggplot(fl, aes(Quedan, Paso)) + geom_col(fill = AZUL, width = 0.7) +
  geom_text(aes(label = etq), hjust = -0.05, size = 3.3) +
  scale_x_continuous(expand = expansion(mult = c(0, 0.3))) +
  labs(title = "Flujo de selección: de 815 respuestas a 205 participantes",
       subtitle = "Base completa (815). Cada barra: registros que quedan tras el paso",
       x = "Registros", y = NULL,
       caption = "Pasos 3 a 7: filtros del formulario (autodeclarados). Nacionalidad y respuestas repetidas no son verificables.") + tema
guardar(g, "01_flujo_seleccion", 5)

# · Registros por versión del formulario ----------------------------------
# ---- g-version ----
ver <- d %>% mutate(estado = ifelse(completo_seccion_principal, "Completó la sección principal", "No completó")) %>%
  count(version_form, estado)
g <- ggplot(ver, aes(n, version_form, fill = estado)) +
  geom_col(width = 0.7, color = "white", linewidth = 0.5) +
  geom_text(aes(label = n), position = position_stack(vjust = 0.5), size = 3.2, color = "white") +
  scale_fill_manual(values = c("Completó la sección principal" = AZUL, "No completó" = GRIS)) +
  labs(title = "Registros por versión del formulario", subtitle = "Base completa (815)",
       x = "Registros", y = NULL, fill = NULL,
       caption = "V1 y V2 = piloto (antes del 19/06/2026). La mayoría de quienes no completaron fueron derivados al final por los filtros.") +
  tema + theme(legend.position = "top")
guardar(g, "02_registros_por_version")

# · Datos faltantes por variable ------------------------------------------
# ---- g-faltantes ----
falt_m <- data.frame(variable = grep("^P\\d\\d_", CORTOS, value = TRUE)) %>%
  mutate(vacias = sapply(variable, function(v) sum(is.na(w[[v]]))),
         condicionada = variable %in% c("P06_entren_progresivo", "P07_entren_integral", "P11_prof_acomp", "P12_seguridad", "P15_modifico", "P17_medidas_cuales",
                                         "P21_con_quien", "P22_motivo_psico", "P25_suplementos_cuales", "P26_indicado_por") |
                        startsWith(variable, "P13_")) %>%
  filter(vacias > 0) %>% arrange(vacias) %>%
  mutate(variable = factor(variable, levels = variable),
         tipo = ifelse(condicionada, "Condicionada o grilla (vacío esperable)", "Debía responderla toda la muestra"),
         etq = sprintf("%d (%.0f %%)", vacias, 100 * vacias / 205))
g <- ggplot(falt_m, aes(vacias, variable, fill = tipo)) + geom_col(width = 0.7) +
  geom_text(aes(label = etq), hjust = -0.1, size = 3) +
  scale_fill_manual(values = c("Condicionada o grilla (vacío esperable)" = GRIS, "Debía responderla toda la muestra" = NARANJA)) +
  scale_x_continuous(expand = expansion(mult = c(0, 0.25))) +
  labs(title = "Respuestas vacías por pregunta", subtitle = "Muestra analítica (205). Solo preguntas con al menos un vacío",
       x = "Participantes sin respuesta", y = NULL, fill = NULL,
       caption = "Las filas de la grilla P13 quedan vacías cuando no se marcó ese profesional: no distingue 'no consulta' de 'omitió'.") +
  tema + theme(legend.position = "top")
guardar(g, "03_faltantes_muestra", 6)

# · Inconsistencias según su tipo -----------------------------------------
# ---- g-inconsistencias ----
inc <- data.frame(tipo = unname(NOMBRE_TIPO), n = sapply(names(TIPO_INC), function(nm) sum(w[[nm]] > 0))) %>%
  arrange(n) %>% mutate(tipo = factor(tipo, levels = tipo))
g <- barras(inc, "tipo", "n", "Participantes con al menos una marca de inconsistencia, por tipo",
            "Muestra analítica (205). Denominador: 205", 205,
            "Ninguna inconsistencia se corrigió: las respuestas originales están intactas.")
guardar(g, "04_inconsistencias_tipo")
INC_TABLA <- data.frame(codigo = names(CHECKS), descripcion = DESC_CHECKS,
                        casos_muestra = sapply(names(CHECKS), function(k) sum(w[[k]])),
                        casos_completaron = sapply(names(CHECKS), function(k) sum(d[[k]][comp])), row.names = NULL)
INC_TABLA$tipo <- sapply(INC_TABLA$codigo, function(k) { t <- names(TIPO_INC)[sapply(TIPO_INC, function(v) k %in% v)]
  if (length(t)) NOMBRE_TIPO[[t[1]]] else "Reemplazada por INC_P10no_P11_* (I01)" })
INC_TABLA

# · Antes y después del procesamiento -------------------------------------
# ---- g-antes-despues ----
estr <- data.frame(origen = factor(c("Originales (+ ID)", "Etapa 1", "Etapa 3", "R"),
                                   levels = rev(c("Originales (+ ID)", "Etapa 1", "Etapa 3", "R"))),
                   columnas = c(66, length(COLS_E1) - 66, length(COLS_E3) - length(COLS_E1), ncol(d) - length(COLS_E3)))
g <- ggplot(estr, aes(x = columnas, y = "Base procesada", fill = origen)) +
  geom_col(width = 0.5, color = "white", linewidth = 0.8) +
  geom_text(aes(label = columnas), position = position_stack(vjust = 0.5), color = "white", size = 3.4) +
  scale_fill_manual(values = c("Originales (+ ID)" = GRIS, "Etapa 1" = "#00b894", "Etapa 3" = AZUL, "R" = NARANJA),
                    breaks = c("Originales (+ ID)", "Etapa 1", "Etapa 3", "R")) +
  labs(title = sprintf("Columnas de la base: 65 originales → %d en total", ncol(d)),
       subtitle = sprintf("Base completa. Registros: %d antes y %d después (no se eliminó ninguno)", N_ORIG, nrow(d)),
       x = "Columnas", y = NULL, fill = NULL) + tema + theme(legend.position = "top")
guardar(g, "05_antes_despues", 3.2)

# · Incluidas y no incluidas en la muestra analítica ----------------------
# ---- g-motivos ----
mot <- d %>% mutate(m = ifelse(M, "Incluida en la muestra analítica", SEL_motivo_principal)) %>% count(m) %>%
  arrange(n) %>% mutate(m = factor(m, levels = m))
g <- barras(mot, "m", "n", "Registros incluidos y motivo principal de no inclusión",
            "Base completa (815). Denominador: 815", N_ORIG,
            "Motivo principal = el primero en el orden del flujo. La lista completa está en SEL_motivos_no_inclusion.")
guardar(g, "06_inclusion_motivos")

# Gráficos descriptivos univariados -------------------------------------
# · Perfil de la muestra: edad, distancia, volumen, antigüedad y modalidad ---
# ---- g-perfil ----
ord <- list(
  "Grupo de edad"                    = c("25 a 34 años", "35 a 44 años", "45 a 54 años", "55 a 60 años"),
  "Distancia competitiva habitual (P03)" = c("5km", "10km", "15km", "21km"),
  "Volumen semanal de entrenamiento" = c("12km a 25km semanales", "25km a 40km semanales"),
  "Antigüedad en la práctica"        = c("Entre 6 meses a 1 año", "Entre 1 a 5 años", "Más de 5 años"),
  "Modalidad de entrenamiento (P04)" = c("En un Running Team", "Solo con entrenador personal", "Solo, sin entrenador"))
perfil <- bind_rows(
  data.frame(variable = "Grupo de edad", valor = w$U_edad),
  data.frame(variable = "Distancia competitiva habitual (P03)", valor = w$P03_dist_habitual),
  data.frame(variable = "Volumen semanal de entrenamiento", valor = w$U_km_semana),
  data.frame(variable = "Antigüedad en la práctica", valor = w$U_antiguedad),
  data.frame(variable = "Modalidad de entrenamiento (P04)", valor = w$P04_modalidad)) %>%
  count(variable, valor) %>%
  mutate(valor = factor(valor, levels = rev(unique(unlist(ord)))),
         variable = factor(variable, levels = names(ord)),
         etq = sprintf("%d (%.0f %%)", n, 100 * n / 205))
g <- ggplot(perfil, aes(n, valor)) + geom_col(fill = AZUL, width = 0.7) +
  geom_text(aes(label = etq), hjust = -0.1, size = 3.1) +
  facet_wrap(~variable, ncol = 1, scales = "free_y") +
  scale_x_continuous(expand = expansion(mult = c(0, 0.25))) +
  labs(title = "Perfil de la muestra analítica", subtitle = "Muestra analítica (205). Porcentajes sobre 205",
       x = "Participantes", y = NULL,
       caption = "Edad en rangos (no hay edad exacta). Volumen y antigüedad son filtros de inclusión: su variabilidad está acotada por diseño.") +
  tema + theme(strip.text = element_text(face = "bold", hjust = 0))
guardar(g, "07_perfil_muestra", 8)

# · Frecuencia de cada conducta de autocuidado ----------------------------
# ---- g-conductas ----
cond <- data.frame(conducta = c("C1 Apto físico al día", "C2 Planifica el entrenamiento regularmente (P02)",
                                "C3 Toma medidas para prevenir lesiones (P16)", "C4 Planifica la hidratación (P24)",
                                "C5 Planifica la alimentación (P24)", "C6 Trabaja en su salud mental (P20)"),
                   n = sapply(AUTC, function(cc) sum(w[[cc]] == 1))) %>%
  arrange(n) %>% mutate(conducta = factor(conducta, levels = conducta))
g <- barras(cond, "conducta", "n", "Participantes que declaran cada conducta de autocuidado",
            "Muestra analítica (205). Denominador: 205 (ningún componente tiene faltantes)", 205,
            "Conductas autodeclaradas. C2 = 0 significa 'ocasionalmente', no 'nunca' (no existía la opción 'no planifico').")
guardar(g, "08_conductas_autocuidado")

# · Distribución del indicador exploratorio de autocuidado ----------------
# ---- g-indice ----
di <- data.frame(valor = 0:6) %>% left_join(as.data.frame(table(valor = w$AUT_indice_exploratorio), stringsAsFactors = FALSE) %>%
                                             mutate(valor = as.integer(valor)), by = "valor") %>%
  mutate(n = coalesce(Freq, 0L), etq = sprintf("%d\n(%.0f %%)", n, 100 * n / 205))
g <- ggplot(di, aes(factor(valor), n)) + geom_col(fill = AZUL, width = 0.7) +
  geom_text(aes(label = etq), vjust = -0.3, size = 3.2, lineheight = 0.9) +
  scale_y_continuous(expand = expansion(mult = c(0, 0.2))) +
  labs(title = "Indicador exploratorio de autocuidado (0 a 6)",
       subtitle = "Muestra analítica (205). Rango teórico 0-6; observado 1-6",
       x = "Cantidad de conductas declaradas", y = "Participantes",
       caption = "Indicador provisional, no validado. Componentes pendientes de aprobación por el equipo.") +
  tema + theme(panel.grid.major.y = element_line(color = "#ececec"), panel.grid.major.x = element_blank())
guardar(g, "09_indice_autocuidado")

# · Acompañamiento profesional general y sanitario ------------------------
# ---- g-acompanamiento ----
acp <- bind_rows(lapply(c("P10 autorreportado" = "ACP_P10_autorreporte", "General identificado (P11)" = "ACP_general_P11",
                          "Sanitario identificado (P11)" = "ACP_salud_P11"), function(v)
  data.frame(valor = factor(ifelse(is.na(w[[v]]), "Indeterminado o contradictorio", ifelse(w[[v]] == 1, "Sí", "No")),
                            levels = c("Sí", "No", "Indeterminado o contradictorio")))), .id = "medida") %>%
  count(medida, valor) %>%
  mutate(medida = factor(medida, levels = rev(c("P10 autorreportado", "General identificado (P11)", "Sanitario identificado (P11)"))))
g <- ggplot(acp, aes(n, medida, fill = valor)) + geom_col(width = 0.6, color = "white", linewidth = 0.6, position = position_stack(reverse = TRUE)) +
  geom_text(aes(label = ifelse(n >= 8, n, "")), position = position_stack(vjust = 0.5, reverse = TRUE), color = "white", size = 3.3) +
  scale_fill_manual(values = c("Sí" = AZUL, "No" = NARANJA, "Indeterminado o contradictorio" = GRIS)) +
  labs(title = "Acompañamiento profesional según tres definiciones",
       subtitle = "Muestra analítica (205). Cada barra suma 205",
       x = "Participantes", y = NULL, fill = NULL,
       caption = "General = profesiones de la salud o profesor de educación física. Sanitario = kinesiología, psicología, nutrición, psiquiatría o medicina.") +
  tema + theme(legend.position = "top")
guardar(g, "10_acompanamiento", 3.8)

# · Antecedentes de lesiones ----------------------------------------------
# ---- g-lesiones ----
n_les <- sum(w$LES_P14_lesion == 1, na.rm = TRUE)
les_df <- bind_rows(
  data.frame(panel = "P14 ¿Tuvo alguna lesión? (n = 205)",
             valor = ifelse(is.na(w$LES_P14_lesion), "Marcó Sí y No (ambigua)", ifelse(w$LES_P14_lesion == 1, "Sí", "No")), den = 205),
  data.frame(panel = sprintf("P15 ¿Modificó la actividad? (solo lesionadas, n = %d)", n_les),
             valor = w$LES_P15_modifico_proc[es(w$LES_P14_lesion, 1)], den = n_les)) %>%
  mutate(valor = coalesce(valor, "Sin respuesta")) %>% count(panel, valor, den) %>%
  mutate(etq = sprintf("%d (%.0f %%)", n, 100 * n / den), valor = reorder(valor, n))
g <- ggplot(les_df, aes(n, valor)) + geom_col(fill = AZUL, width = 0.7) +
  geom_text(aes(label = etq), hjust = -0.1, size = 3.2) +
  facet_wrap(~panel, ncol = 1, scales = "free_y") +
  scale_x_continuous(expand = expansion(mult = c(0, 0.25))) +
  labs(title = "Antecedentes de lesión por entrenamiento o competencia", subtitle = "Muestra analítica (205)",
       x = "Participantes", y = NULL,
       caption = "P15 no tenía salto lógico: las respuestas de quienes no se lesionaron se marcaron 'No corresponde' y no se muestran.") +
  tema + theme(strip.text = element_text(face = "bold", hjust = 0))
guardar(g, "11_lesiones", 4.2)

# =============================================================================
# LIMITACIONES Y CUESTIONES METODOLÓGICAS PENDIENTES
# =============================================================================
# ---- limitaciones ----
LIM <- data.frame(stringsAsFactors = FALSE, rbind(
  c(1, "Decisión aprobada con limitación", "Edad 25-60",
    "Aprobada para el análisis. El protocolo sigue diciendo 25-50 y no hay registro de fecha y motivo de la decisión. La edad está en rangos: con 25-50, 59 participantes no pueden clasificarse.",
    "Registrar motivo y fecha; corregir el protocolo; informar la sensibilidad con SEL_sens_25_50_estricta (121) y _amplia (180).", "Equipo"),
  c(2, "Decisión aprobada con limitación", "Exclusión del piloto",
    "Coincide exactamente con el cambio de versión (19/06). Salen 15 registros que cumplían filtros y completaron: se excluyen por ser piloto, no por calidad.",
    "Mencionarlo con una línea y la fecha de corte en Métodos.", "Equipo"),
  c(3, "Decisión aprobada con limitación", "Profesor de EF en la categoría general",
    sprintf("P10 pregunta por 'profesionales de la salud', pero %d 'Sí' nombran solo al profesor de EF: el autorreporte mezcla ambos tipos.", rev$P10si_solo_EF),
    "Para la hipótesis original (profesionales de la salud) la variable más fiel es ACP_salud_P11; P10 y ACP_general_P11 como complementarias. Decidirlo antes de cruzar.", "Equipo"),
  c(4, "Decisión pendiente", "Componentes del indicador de autocuidado",
    "Reproducido sin cambios (6 conductas). C6 (salud mental) es conceptualmente discutible y es el único con variabilidad real; C1 y C3 son casi universales; nutrición pesa 2 de 6; 46 % en el máximo.",
    "El equipo decide entre el indicador de 6 y la alternativa R_AUT_indice_sin_C6 (0-5), o trabajar por conductas. Decidirlo antes de cruzar con la distancia y no elegir componentes por su asociación.", "Equipo (nutrición y salud mental) + estadística"),
  c(5, "Limitación de los datos", "Efecto techo y autodeclaración",
    "La mayoría declara casi todas las conductas; posible deseabilidad social; dimensiones de un solo ítem; 'Ocasionalmente' en P02 no es 'nunca'.",
    "Aceptarlo como limitación y describir conductas una por una. No agregar ítems para aumentar la variabilidad.", "-"),
  c(6, "Decisión pendiente", "Tipología de inconsistencias",
    sprintf("I09 se cuenta como contradicción e I10, de igual estructura, como 'no correspondía'; I19/I20 comparan preguntas distintas. Contradicciones reales: %d con la tipología actual, %d si I09, I19 e I20 no se consideraran contradicciones.", rev$contra_actual, rev$contra_alternativa),
    "Validar la tipología. No cambia ninguna variable analítica, solo los recuentos de revisión.", "Equipo + estadística"),
  c(7, "Decisión pendiente", "P11 o P19 para identificar profesionales",
    sprintf("Difieren en la clasificación sanitaria de %d participantes de la muestra (INC_ACP_P10_P11_P19).", sum(w$INC_ACP_P10_P11_P19 == "P11 y P19 difieren en salud")),
    "Fijar una principal y otra de sensibilidad antes de cruzar.", "Equipo + estadística"),
  c(8, "Decisión pendiente", "Variable principal de cada hipótesis y reformulaciones de H2-H4",
    "La base tiene construidas todas las alternativas (DIST_*, ACP_*, PYR_*, FUE_*). Las reformulaciones no están aprobadas.",
    "Registrar por escrito, con fecha, el plan (principal y sensibilidad) antes de cualquier contraste.", "Equipo + estadística"),
  c(9, "Limitación de los datos", "H3: momento de la consulta",
    "P13 no informa cuándo ocurrió la consulta; una mención puede ser una o muchas consultas; la fila 'Ninguno' de la grilla es ambigua.",
    "Usar la reformulación propuesta (prevenir vs. rehabilitar) si el equipo la aprueba; confirmar la lectura de 'Ninguno'.", "Equipo"),
  c(10, "Limitación de los datos", "Criterios no verificables",
    "No se preguntó sexo ni nacionalidad; encuesta anónima (no se detectan respuestas repetidas con contenido distinto); 'completó' se aproxima con P03.",
    "Declararlo en Métodos; llamar a las 205 'elegibles según los filtros de la versión final'.", "-"),
  c(11, "Decisión pendiente", "Textos libres",
    "P27 y los 'Otros' de P17, P18 y P21 se conservan sin recodificar; en P26 se recodificaron con una lista cerrada.",
    "Codificación cualitativa con criterio del equipo, solo si se van a usar.", "Equipo"),
  c(12, "Observación sobre el código", "Reglas de Python con casos límite",
    sprintf("(a) P10 No + P11 sin opciones reconocidas cae en una etiqueta ajena: %d casos. (b) 'Ninguno' + solo profesor de EF en P13 tiene reglas distintas en PYR_salud_* y PYR_estado_P13: %d casos. (c) P21 con 'Psiquiatra' y otro texto: %d casos.", rev$p11_sin_opciones_p10no, rev$pyr_ninguno_ef, rev$p21_psiq_y_otro),
    "Hoy no afectan ninguna cifra; quedan advertidas por si se agregan datos o se reutiliza el código.", "Estadística"),
  c(13, "Observación sobre el código", "Controles de calidad de Python sin comparación",
    "Varias filas de control_calidad_etapa3.csv aparecen como 'OK' aunque no comparan contra un valor esperado.",
    "Usar la tabla de control de R, que distingue 'OK' de 'Informativo'.", "Estadística"),
  c(14, "Alcance", "Análisis previos ya examinados",
    "Los datos y varios resultados se examinaron antes (cuatro versiones del puntaje, dos medidas de distancia). Esta etapa no repite pruebas.",
    "Todo análisis posterior se rotula como exploratorio; sensibilidades fijadas antes de mirar resultados.", "-")))
names(LIM) <- c("N", "Tipo", "Tema", "Situacion", "Recomendacion", "Decide")
LIM

# =============================================================================
# EXPORTACIÓN DE RESULTADOS
# =============================================================================
# ---- exportacion ----
# Diccionario actualizado: parte del de la Etapa 3 y se actualiza con R
dic_py <- if (file.exists(RUTA_PY_DIC)) as.data.frame(read_csv(RUTA_PY_DIC, col_types = cols(.default = col_character()), progress = FALSE)) else NULL
meta_R <- data.frame(Nombre = "R_AUT_indice_sin_C6", Pregunta_origen = "AUT_C1 a AUT_C5", Grupo = "R_",
  Descripcion = "Alternativa de sensibilidad del indicador de autocuidado: suma de C1 a C5, sin salud mental (P20). Definida por criterio conceptual antes de cualquier cruce. NO aprobada.",
  Tipo = "Numérica discreta", Codificacion = "0 a 5; vacío si falta algún componente",
  Estado = "Nueva R - propuesta", Hipotesis = "H1 (sensibilidad)", Uso_recomendado = "Complementaria / sensibilidad (requiere aprobación)")
DIC <- data.frame(Nombre = names(d), stringsAsFactors = FALSE)
if (!is.null(dic_py)) DIC <- left_join(DIC, dic_py, by = "Nombre")
for (cc in names(meta_R)[-1]) { if (!cc %in% names(DIC)) DIC[[cc]] <- NA
  DIC[[cc]][DIC$Nombre %in% meta_R$Nombre] <- meta_R[[cc]][match(DIC$Nombre[DIC$Nombre %in% meta_R$Nombre], meta_R$Nombre)] }
DIC$Encabezado_en_Base_completa <- ifelse(DIC$Nombre %in% CORTOS,
                                          str_replace_all(COLS_ORIG[match(DIC$Nombre, CORTOS)], "\n", " "), DIC$Nombre)
DIC$No_vacios_base_815 <- sapply(names(d), function(v) sum(!is.na(d[[v]])))
DIC$No_vacios_muestra_205 <- sapply(names(d), function(v) sum(!is.na(d[[v]][M])))
DIC$Etapa_origen <- COMP$origen[match(DIC$Nombre, COMP$columna)]
DIC$Comparacion_con_Python <- COMP$resultado[match(DIC$Nombre, COMP$columna)]
DIC$Clase_en_R <- sapply(d, function(x) class(x)[1])

REGDF <- do.call(rbind, REG)
para_excel <- function(df) { df[] <- lapply(df, a_texto_salida); df }
base_x <- para_excel(d)
names(base_x) <- ifelse(names(d) %in% CORTOS, str_replace_all(COLS_ORIG[match(names(d), CORTOS)], "\n", " "), names(d))
muestra_x <- para_excel(d[M, ])

LEEME <- data.frame(Contenido = c(
  "BASE DE TRABAJO R (Etapa 1 en R: limpieza, transformación y visualización inicial). Documento PROVISIONAL y editable.",
  paste0("Generada el ", format(Sys.Date(), "%d/%m/%Y"), " por Limpieza_base_runners.Rmd / .R a partir de la base original, sin modificarla."),
  sprintf("Nada se borró: %d registros, las 65 columnas originales intactas, todas las columnas de las Etapas 1 y 3 y %d columna(s) nueva(s) de R (prefijo R_). Total: %d columnas.", nrow(d), ncol(d) - length(COLS_E3), ncol(d)),
  sprintf("Comparación con Python: %d de %d columnas comunes idénticas celda por celda (hoja Comparacion_Python_R).", sum(startsWith(COMP$resultado, "Idéntica")), sum(COMP$en_python %in% TRUE)),
  "Codificación: 1 = sí / 0 = no / celda vacía = no corresponde, indeterminado, contradictorio o sin respuesta. Las columnas *_estado explican cada vacío. Nunca se reemplazó un vacío por 0.",
  "HOJAS: Base_completa (815, encabezados originales) · Muestra_analitica (205, nombres cortos) · Diccionario · Registro_transformaciones · Control_calidad · Comparacion_Python_R · Comparacion_cifras · Flujo_muestra · Inconsistencias · Limitaciones_pendientes.",
  "MUESTRA ANALÍTICA: SEL_muestra_analitica = 1 (205). Sensibilidad por edad: SEL_sens_25_50_estricta (121) y SEL_sens_25_50_amplia (180).",
  "Las variables principales de cada hipótesis y el indicador de autocuidado NO están aprobados (ver Limitaciones_pendientes). No se hicieron pruebas de hipótesis.",
  "Confidencialidad: la base no contiene nombres ni contactos. No difundir la base completa fuera del equipo."))

COMP_X <- COMP[, intersect(c("columna", "origen", "resultado", "celdas_iguales", "celdas_distintas", "solo_salto_linea", "posicion_igual", "ejemplo_diferencia"), names(COMP))]
write_xlsx(list(LEEME = LEEME, Base_completa = base_x, Muestra_analitica = muestra_x, Diccionario = DIC,
                Registro_transformaciones = REGDF, Control_calidad = QCDF, Comparacion_Python_R = COMP_X,
                Comparacion_cifras = CIFRAS, Flujo_muestra = FLUJO, Inconsistencias = INC_TABLA,
                Limitaciones_pendientes = LIM),
           file.path(SALIDA, "Base_trabajo_R.xlsx"))
write_excel_csv(para_excel(d), file.path(SALIDA, "datos", "base_completa_R.csv"), na = "")
write_excel_csv(muestra_x, file.path(SALIDA, "datos", "muestra_analitica_R.csv"), na = "")
write_excel_csv(DIC, file.path(SALIDA, "tablas", "diccionario_R.csv"), na = "")
write_excel_csv(REGDF, file.path(SALIDA, "tablas", "registro_transformaciones_R.csv"), na = "")
write_excel_csv(QCDF, file.path(SALIDA, "tablas", "control_calidad_R.csv"), na = "")
write_excel_csv(COMP_X, file.path(SALIDA, "tablas", "comparacion_python_R.csv"), na = "")
write_excel_csv(CIFRAS, file.path(SALIDA, "tablas", "comparacion_cifras_python_R.csv"), na = "")
write_excel_csv(LIM, file.path(SALIDA, "tablas", "limitaciones_pendientes_R.csv"), na = "")
write_excel_csv(FLUJO, file.path(SALIDA, "tablas", "flujo_muestra_R.csv"), na = "")

# Verificación de lo escrito
chk <- read_excel(file.path(SALIDA, "Base_trabajo_R.xlsx"), sheet = "Base_completa", col_types = "text")
stopifnot(nrow(chk) == 815, ncol(chk) == ncol(d), all(chk$ID == d$ID))
chk2 <- read_excel(file.path(SALIDA, "Base_trabajo_R.xlsx"), sheet = "Muestra_analitica", col_types = "text")
stopifnot(nrow(chk2) == 205)
cat("Excel verificado:", nrow(chk), "filas x", ncol(chk), "columnas; muestra:", nrow(chk2), "filas\n")

message("Procesamiento terminado. Resultados en la carpeta etapa_R/.")
