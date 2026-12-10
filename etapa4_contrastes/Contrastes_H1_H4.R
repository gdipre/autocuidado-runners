# =============================================================================
# Contrastes_H1_H4.R
# Etapa 4: auditoría de la base reconstruida, puntaje de 9 conductas,
# descriptivos y contrastes H1 a H4 (exploratorios provisionales).
#
# Estudio «Conductas de autocuidado de salud de las mujeres runners asociadas a su
# práctica deportiva desde un enfoque interdisciplinario».
#
# QUÉ HACE
#   1. Ejecuta codigo.R (sin modificarlo) en un entorno limpio, cambiando solo las
#      rutas de lectura/escritura en memoria, y reconstruye la base.
#   2. Audita la base reconstruida: compara por ID contra las hojas Base_completa y
#      Muestra_analitica de Base_trabajo_R.xlsx y contra Base_205_codificada de
#      Base_trabajo_Etapa1.xlsx; verifica 815 / 147 / 205 y los 205 IDs.
#   3. Construye el puntaje propuesto de autocuidado (0 a 9) con reglas de 0 / NA
#      documentadas, sus niveles (bajo 0-5, medio 6-7, alto 8-9) y sensibilidades.
#   4. Produce tablas y gráficos descriptivos (12 en adelante; 01-11 son de codigo.R).
#   5. Ejecuta H1 a H4 según la Devolución del 01/12/2026 y sus sensibilidades.
#   6. Escribe una base para Jamovi y un resumen de resultados.
#
# USO
#   Desde una terminal ubicada en esta carpeta (etapa4_contrastes):
#     Rscript Contrastes_H1_H4.R
#   o en RStudio: setwd("<ruta>/etapa4_contrastes"); source("Contrastes_H1_H4.R", encoding = "UTF-8")
#   Las rutas de entrada se pueden cambiar abajo (bloque RUTAS) o con variables de entorno.
#
# CRITERIOS: no se elimina ni se imputa ningún registro; no se modifica ninguna
# respuesta original; las correcciones se hacen solo en variables derivadas nuevas
# (prefijo E4_) y quedan en el registro de reglas. Decisiones confirmadas por el equipo
# (05/12/2026): 9 conductas, profesor de EF como profesional, cortes 0-5/6-7/8-9, edad
# 25-60, redacciones de H2-H4 y omisiones en P18/P21/P26 = 0 (no se excluyen).
# Confirmadas el 07/12/2026: la fila «Ninguno» de P13 queda fuera del denominador de H3
# y se muestra aparte; H4 se declara apoyada solo si lo está en los tres temas.
# =============================================================================

if (!interactive()) pdf(NULL)
options(warn = 1, width = 200)

# R necesita un locale UTF-8: codigo.R compara textos con tildes y eñes
# ("25 a 33 años"). En un locale no UTF-8 la versión V2 no se detecta y el
# script se detiene en un control de la muestra (verificado en la auditoría).
if (!isTRUE(l10n_info()[["UTF-8"]])) {
  ok_loc <- suppressWarnings(Sys.setlocale("LC_ALL", "C.UTF-8")) != "" ||
    suppressWarnings(Sys.setlocale("LC_ALL", "en_US.UTF-8")) != "" ||
    suppressWarnings(Sys.setlocale("LC_ALL", "Spanish_Argentina.utf8")) != ""
  if (!ok_loc || !isTRUE(l10n_info()[["UTF-8"]])) {
    stop("La sesión de R no usa UTF-8. Usar R >= 4.2 o configurar un locale UTF-8.")
  }
}

# ---- RUTAS ------------------------------------------------------------------
# Carpeta de trabajo: esta misma carpeta (etapa4_contrastes), dentro del proyecto.
RUTA_CODIGO_R   <- Sys.getenv("RUTA_CODIGO_R",   file.path("codigo", "codigo.R"))
RUTA_BASE_R     <- Sys.getenv("RUTA_BASE_R",     file.path("..", "etapa_R", "Base_trabajo_R.xlsx"))
RUTA_ENCUESTA   <- Sys.getenv("RUTA_ENCUESTA",   file.path("..", "Encuesta (respuestas) (1).xlsx"))
RUTA_ETAPA1     <- Sys.getenv("RUTA_ETAPA1",     file.path("..", "etapa1_auditoria", "Base_trabajo_Etapa1.xlsx"))
SALIDA4         <- Sys.getenv("SALIDA4",         ".")

for (f in c(RUTA_CODIGO_R, RUTA_BASE_R, RUTA_ENCUESTA, RUTA_ETAPA1)) {
  if (!file.exists(f)) stop("No se encuentra el archivo: ", normalizePath(f, mustWork = FALSE))
}
for (sub in c("tablas", "graficos", "datos", file.path("salidas_codigoR", "graficos"))) {
  dir.create(file.path(SALIDA4, sub), recursive = TRUE, showWarnings = FALSE)
}

paquetes <- c("readxl", "dplyr", "tidyr", "stringr", "ggplot2", "writexl", "readr")
faltan <- paquetes[!paquetes %in% rownames(installed.packages())]
if (length(faltan) > 0) install.packages(faltan)
suppressPackageStartupMessages({
  library(readxl); library(dplyr); library(tidyr); library(stringr)
  library(ggplot2); library(writexl); library(readr)
})

# =============================================================================
# 1. EJECUTAR codigo.R EN UN ENTORNO LIMPIO
# =============================================================================
# codigo.R tiene rutas fijas (~/Documents/...). No se edita el archivo: se lee su
# texto, se reemplazan en memoria las tres líneas de rutas y se evalúa en un
# entorno nuevo. Todo lo que codigo.R escribe (gráficos 01-11) va a
# salidas_codigoR/graficos. Cualquier otro cambio en codigo.R hace fallar el
# reemplazo y el script se detiene.

texto <- readLines(RUTA_CODIGO_R, encoding = "UTF-8", warn = FALSE)
reemplazar_linea <- function(txt, patron, nueva) {
  i <- grep(patron, txt)
  if (length(i) != 1L) stop("No se encontró una única línea con: ", patron)
  txt[i] <- nueva
  txt
}
texto <- reemplazar_linea(texto, "^RUTA_PROYECTO <- ",
                          sprintf("RUTA_PROYECTO <- %s", deparse(dirname(RUTA_ENCUESTA))))
texto <- reemplazar_linea(texto, "^RUTA_BASE <- ",
                          sprintf("RUTA_BASE <- %s", deparse(RUTA_BASE_R)))
texto <- reemplazar_linea(texto, "^SALIDA <- ",
                          sprintf("SALIDA <- %s", deparse(file.path(SALIDA4, "salidas_codigoR"))))
texto <- reemplazar_linea(texto, "^  RUTA_PROYECTO, \"Encuesta \\(respuestas\\) \\(1\\).xlsx\"",
                          sprintf("  %s", deparse(RUTA_ENCUESTA)))
# La línea anterior reemplaza el argumento de file.path(); file.path(x) devuelve x.

E <- new.env(parent = globalenv())
log_codigo <- capture.output(
  suppressMessages(eval(parse(text = texto, encoding = "UTF-8"), envir = E)),
  type = "output"
)
writeLines(log_codigo, file.path(SALIDA4, "salidas_codigoR", "log_codigoR.txt"), useBytes = TRUE)

d  <- E$d                           # base reconstruida (815 filas)
QC_codigo <- E$QCDF                 # controles de calidad de codigo.R
REG_codigo <- do.call(rbind, E$REG) # registro de transformaciones de codigo.R
cat("codigo.R ejecutado: ", nrow(d), " filas x ", ncol(d), " columnas\n", sep = "")
cat("Controles de codigo.R: ", paste(names(table(QC_codigo$resultado)), table(QC_codigo$resultado),
                                       collapse = ", "), "\n", sep = "")

# =============================================================================
# 2. AUDITORÍA DE LA BASE RECONSTRUIDA
# =============================================================================
AUD <- list()
aud <- function(control, esperado, observado, ok = NA, comentario = "") {
  AUD[[length(AUD) + 1L]] <<- data.frame(
    control = control, esperado = as.character(esperado), observado = as.character(observado),
    resultado = if (is.na(ok)) "Informativo" else if (isTRUE(ok)) "OK" else "REVISAR",
    comentario = comentario, stringsAsFactors = FALSE)
}

leer <- function(ruta, hoja) readxl::read_excel(ruta, sheet = hoja, .name_repair = "minimal", trim_ws = FALSE)
xl_base    <- leer(RUTA_BASE_R, "Base_completa")
xl_muestra <- leer(RUTA_BASE_R, "Muestra_analitica")
xl_dic     <- leer(RUTA_BASE_R, "Diccionario")
xl_qc      <- leer(RUTA_BASE_R, "Control_calidad")
e1_205     <- leer(RUTA_ETAPA1, "Base_205_codificada")
e1_datos   <- leer(RUTA_ETAPA1, "Datos_trabajo")

M <- d$SEL_muestra_analitica %in% 1
ids_R   <- d$ID[M]

# Si un control interno de codigo.R falla, se investiga la causa antes de seguir.
# Caso conocido: el control «Las 65 columnas originales conservan valores...» compara la
# hoja Base_completa con la encuesta original. La versión del 04/12 de Base_trabajo_R.xlsx
# normalizó los saltos de línea (\r\n -> \n) en textos libres; la encuesta original los
# conserva. Se verifica columna por columna si la única diferencia es el carácter \r.
fallan <- QC_codigo$control[QC_codigo$resultado == "REVISAR"]
explicados <- character(0)
if ("Las 65 columnas originales conservan valores, tipos y orden de filas" %in% fallan) {
  rel <- E$relectura; names(rel) <- E$CORTOS
  dif_cols <- E$CORTOS[!mapply(identical, d[E$CORTOS], rel, USE.NAMES = FALSE)]
  sin_r <- function(v) if (is.character(v)) gsub("\r", "", v, fixed = TRUE) else v
  dif_reales <- dif_cols[!mapply(function(a, b) identical(sin_r(a), sin_r(b)), d[dif_cols], rel[dif_cols])]
  celdas <- sum(sapply(dif_cols, function(cn) sum(!(d[[cn]] %in% rel[[cn]]) & !is.na(d[[cn]]))))
  aud("Investigación del control de conservación que falló en codigo.R", "Diferencias solo de formato",
      sprintf("Columnas con diferencias: %s (%d celdas); diferencias reales tras quitar \\r: %d",
              paste(dif_cols, collapse = ", "), celdas, length(dif_reales)),
      length(dif_reales) == 0,
      "La diferencia es solo el retorno de carro en textos libres. Ninguna de esas columnas se usa en H1-H4: no afecta el análisis.")
  if (length(dif_reales) == 0) explicados <- "Las 65 columnas originales conservan valores, tipos y orden de filas"
}
aud("Controles internos de codigo.R sin REVISAR (o con causa explicada)", 0,
    sprintf("%d REVISAR (%d explicados)", length(fallan), length(explicados)),
    all(fallan %in% explicados),
    sprintf("%d OK y %d informativos.", sum(QC_codigo$resultado == "OK"), sum(QC_codigo$resultado == "Informativo")))
aud("Registros originales", 815, nrow(d), nrow(d) == 815)
aud("IDs únicos y sin faltantes", 815, length(unique(na.omit(d$ID))), length(unique(na.omit(d$ID))) == 815)
aud("Registros piloto (antes del 19/06/2026)", 147, sum(d$SEL_piloto == 1), sum(d$SEL_piloto == 1) == 147)
aud("Primera respuesta de la versión final (V3)", "19/06/2026",
    format(min(d$marca_temporal[d$SEL_piloto == 0]), "%d/%m/%Y %H:%M"),
    as.Date(min(d$marca_temporal[d$SEL_piloto == 0])) == as.Date("2026-06-19"))
aud("Respuestas desde el 19/06 (V3)", 668, sum(d$SEL_piloto == 0), sum(d$SEL_piloto == 0) == 668)
aud("Muestra principal (V3, filtros, sección completa, 25-60)", 205, sum(M), sum(M) == 205)
aud("Los 205 IDs coinciden con la hoja Muestra_analitica (Base_trabajo_R)", "205 iguales",
    sprintf("%d en común; %d solo en R; %d solo en Excel", length(intersect(ids_R, xl_muestra$ID)),
            length(setdiff(ids_R, xl_muestra$ID)), length(setdiff(xl_muestra$ID, ids_R))),
    setequal(ids_R, xl_muestra$ID) && length(ids_R) == 205)
aud("Los 205 IDs coinciden con Base_205_codificada (Etapa 1)", "205 iguales",
    sprintf("%d en común; %d solo en R; %d solo en Etapa 1", length(intersect(ids_R, e1_205$ID)),
            length(setdiff(ids_R, e1_205$ID)), length(setdiff(e1_205$ID, ids_R))),
    setequal(ids_R, e1_205$ID))
aud("Los 205 IDs coinciden con SEL_muestra_analitica = 1 en Base_completa (Excel)", "205 iguales",
    sum(xl_base$SEL_muestra_analitica %in% 1),
    setequal(ids_R, xl_base$ID[xl_base$SEL_muestra_analitica %in% 1]))
aud("Los 205 IDs coinciden con las 205 de los análisis previos (M205)", "205 iguales",
    sum(d$M205_analisis_previo %in% c(1, TRUE)), all(M == (d$M205_analisis_previo %in% c(1, TRUE))))
aud("Edad: las 205 tienen un rango de V3 dentro de 25-60", "25-34/35-44/45-54/55-60",
    paste(names(table(d$U_edad[M])), table(d$U_edad[M]), sep = ": ", collapse = "; "),
    all(d$U_edad[M] %in% c("25 a 34 años", "35 a 44 años", "45 a 54 años", "55 a 60 años")))
aud("Distancia del filtro de ingreso dentro de 5-21 km (rangos de la otra pregunta)", "205 cumplen",
    sum(d$SEL_f_distancia[M] == 1), all(d$SEL_f_distancia[M] == 1),
    "Los rangos de la pregunta de filtro (5-15 / 15-21 km) se usan solo para reconstruir el ingreso.")
aud("P03 sin faltantes en la muestra", "205 con 5, 10, 15 o 21 km", sum(!is.na(d$DIST_P03_km[M])),
    all(d$DIST_P03_km[M] %in% c(5, 10, 15, 21)))

# Comparación celda por celda, por ID ----------------------------------------
igual_celda <- function(x, y) {
  if (inherits(x, "POSIXct") || inherits(y, "POSIXct")) {
    x <- as.numeric(as.POSIXct(x, tz = "UTC")); y <- as.numeric(as.POSIXct(y, tz = "UTC"))
  }
  if (is.logical(x) && all(is.na(x))) x <- as.character(x)
  if (is.logical(y) && all(is.na(y))) y <- as.character(y)
  # El Excel guarda las columnas lógicas como «Sí»/«No»; R las tiene como TRUE/FALSE.
  # Es la misma información con otra representación: se compara como 1/0.
  sino_a_num <- function(v) { out <- rep(NA_real_, length(v)); out[v %in% "Sí"] <- 1; out[v %in% "No"] <- 0; out }
  if (is.logical(x) && is.character(y) && all(y %in% c("Sí", "No", NA))) y <- sino_a_num(y)
  if (is.logical(y) && is.character(x) && all(x %in% c("Sí", "No", NA))) x <- sino_a_num(x)
  if ((is.numeric(x) || is.logical(x)) && (is.numeric(y) || is.logical(y))) {
    x <- as.numeric(x); y <- as.numeric(y)
    return((is.na(x) & is.na(y)) | (!is.na(x) & !is.na(y) & abs(x - y) < 1e-8))
  }
  limpiar <- function(v) {
    v <- as.character(v)
    v <- gsub("_x000D_", "", v, fixed = TRUE); v <- gsub("\r", "", v, fixed = TRUE)
    v[v %in% c("TRUE")] <- "1"; v[v %in% c("FALSE")] <- "0"
    v
  }
  x <- limpiar(x); y <- limpiar(y)
  num_x <- suppressWarnings(as.numeric(x)); num_y <- suppressWarnings(as.numeric(y))
  ambos_num <- !is.na(num_x) & !is.na(num_y)
  out <- (is.na(x) & is.na(y)) | (!is.na(x) & !is.na(y) & x == y)
  out[ambos_num] <- abs(num_x[ambos_num] - num_y[ambos_num]) < 1e-8
  out
}
comparar <- function(dR, ref, mapa_cols, etiqueta) {
  ref <- ref[match(dR$ID, ref$ID), , drop = FALSE]
  res <- lapply(names(mapa_cols), function(cn) {
    cx <- mapa_cols[[cn]]
    if (!cn %in% names(dR) || !cx %in% names(ref)) {
      return(data.frame(hoja = etiqueta, columna = cn, celdas = NA, distintas = NA, ids_ejemplo = "columna ausente"))
    }
    eq <- igual_celda(dR[[cn]], ref[[cx]])
    data.frame(hoja = etiqueta, columna = cn, celdas = length(eq), distintas = sum(!eq),
               ids_ejemplo = paste(head(dR$ID[!eq], 5), collapse = " "))
  })
  do.call(rbind, res)
}
mapa_base <- setNames(xl_dic$Encabezado_en_Base_completa, xl_dic$Nombre)
mapa_base <- mapa_base[names(mapa_base) %in% names(d)]
cmp_base <- comparar(d, xl_base, as.list(mapa_base), "Base_completa (815)")
mapa_m <- setNames(as.list(intersect(names(d), names(xl_muestra))), intersect(names(d), names(xl_muestra)))
cmp_muestra <- comparar(d[M, ], xl_muestra, mapa_m, "Muestra_analitica (205)")
comp_id <- rbind(cmp_base, cmp_muestra)
write_csv(comp_id, file.path(SALIDA4, "tablas", "A1_comparacion_por_ID_codigoR_vs_Excel.csv"), na = "")

aud("Columnas de codigo.R iguales a Base_completa, celda por celda y por ID",
    sprintf("%d columnas iguales", nrow(cmp_base)),
    sprintf("%d iguales; %d con diferencias; %d ausentes", sum(cmp_base$distintas %in% 0),
            sum(cmp_base$distintas > 0, na.rm = TRUE), sum(is.na(cmp_base$distintas))),
    all(cmp_base$distintas %in% 0),
    paste("Columnas con diferencias:", paste(cmp_base$columna[cmp_base$distintas %in% 1:1e6], collapse = ", ")))
aud("Columnas de codigo.R iguales a Muestra_analitica, celda por celda y por ID",
    sprintf("%d columnas iguales", nrow(cmp_muestra)),
    sprintf("%d iguales; %d con diferencias", sum(cmp_muestra$distintas %in% 0), sum(cmp_muestra$distintas > 0, na.rm = TRUE)),
    all(cmp_muestra$distintas %in% 0),
    paste("Columnas con diferencias:", paste(cmp_muestra$columna[cmp_muestra$distintas %in% 1:1e6], collapse = ", ")))

# Etapa 1: respuestas originales por ID (rastreo) ------------------------------
# Datos_trabajo conserva las respuestas originales con el mismo ID. Se comparan las
# columnas que usan las hipótesis.
orig_hip <- c("P02_planifica", "apto_fisico", "P03_dist_habitual", "P10_acompanamiento", "P11_prof_acomp",
              "P13_kinesiologo", "P13_ninguno", "P14_lesion", "P16_medidas", "P17_medidas_cuales",
              "P18_fuente_info", "P20_salud_mental", "P21_con_quien", "P24_hidratacion",
              "P24_alimentacion", "P24_suplementos", "P26_indicado_por", "F_edad_v23")
enc <- mapa_base[orig_hip]
enc_e1 <- sapply(enc, function(h) {
  if (h %in% names(e1_datos)) return(h)
  h2 <- gsub("_x000D_\n|\r\n|\n", " ", h)
  cand <- names(e1_datos)[gsub("\r\n|\n", " ", names(e1_datos)) == h2]
  if (length(cand) == 1) cand else NA_character_
})
cmp_e1 <- comparar(d, e1_datos, as.list(setNames(enc_e1, orig_hip))[!is.na(enc_e1)], "Etapa1 Datos_trabajo (815)")
write_csv(cmp_e1, file.path(SALIDA4, "tablas", "A2_comparacion_por_ID_vs_Etapa1.csv"), na = "")
aud("Respuestas originales usadas en H1-H4 iguales a Etapa 1 (Datos_trabajo), por ID",
    sprintf("%d columnas iguales", length(orig_hip)),
    sprintf("%d iguales de %d comparables", sum(cmp_e1$distintas %in% 0), nrow(cmp_e1)),
    all(cmp_e1$distintas %in% 0) && nrow(cmp_e1) == length(orig_hip))

AUDDF <- do.call(rbind, AUD)
write_csv(AUDDF, file.path(SALIDA4, "tablas", "A0_auditoria_controles.csv"), na = "")
write_csv(QC_codigo, file.path(SALIDA4, "tablas", "A3_controles_internos_codigoR.csv"), na = "")
if (any(AUDDF$resultado == "REVISAR")) {
  print(AUDDF[AUDDF$resultado == "REVISAR", ])
  stop("Algún control de la auditoría falló: revisar antes de analizar.")
}

# =============================================================================
# 3. REGISTRO DE REGLAS DE LA ETAPA 4 (variables derivadas nuevas, prefijo E4_)
# =============================================================================
REG4 <- list()
regla <- function(variable, regla, motivo, ids, tipo) {
  REG4[[length(REG4) + 1L]] <<- data.frame(
    paso = length(REG4) + 1L, variable = variable, regla = regla, motivo = motivo,
    casos_en_muestra = sum(M & ids, na.rm = TRUE),
    ids_afectados_muestra = if (sum(M & ids, na.rm = TRUE) <= 40) paste(d$ID[M & ids %in% TRUE], collapse = " ") else "(más de 40: ver base)",
    tipo_decision = tipo, stringsAsFactors = FALSE)
}
es <- E$es
alguno_1 <- E$alguno_1
P17_LISTA <- paste0("P17_", c("entrada_calor", "fortalecimiento", "elongacion", "calzado",
                              "alimentacion", "salud_mental", "descanso"))
P18_PROF  <- paste0("P18_", c("medico", "kinesiologo", "psicologo", "nutricionista", "prof_ef"))

# =============================================================================
# 4. PUNTAJE PROPUESTO DE AUTOCUIDADO (0 a 9)
# =============================================================================
# Cada componente vale 1, 0 o NA. NA significa «no se puede saber» (omisión en una
# pregunta que correspondía); «no correspondía» por una pregunta filtro vale 0,
# porque la conducta no se realiza (p. ej., quien no trabaja su salud mental no la
# trabaja con un psicólogo). Las contradicciones no se corrigen: siguen la regla de
# la Devolución («en las preguntas de seguimiento considerar solo a quienes dijeron
# Sí en la anterior») y quedan marcadas en E4_rev_*.
sino01 <- function(x) unname(c("Sí" = 1, "No" = 0)[x])

# C1. P02 planifica regularmente
d$E4_C1_P02_planifica <- unname(c("Regularmente" = 1, "Ocasionalmente" = 0)[d$P02_planifica])
# C2. Apto físico al día
d$E4_C2_apto_fisico <- sino01(d$U_apto_fisico)
# C3. P10 consulta o acompañamiento profesional
d$E4_C3_P10_consulta <- sino01(d$U_P10_acompanamiento)
# C4. P17 al menos una medida de la lista (P16 es la pregunta filtro)
p17_lista <- rowSums(d[P17_LISTA] == 1, na.rm = TRUE) > 0
d$E4_C4_P17_medidas <- dplyr::case_when(
  es(d$U_P16_medidas, "No") ~ 0,                                  # no correspondía: no toma medidas
  es(d$U_P16_medidas, "Sí") & p17_lista ~ 1,
  es(d$U_P16_medidas, "Sí") & is.na(d$P17_medidas_cuales) ~ NA_real_, # omisión: puntaje faltante
  es(d$U_P16_medidas, "Sí") ~ 0,                                   # solo texto libre: sin medida de la lista
  TRUE ~ NA_real_)
regla("E4_C4_P17_medidas", "P16 = Sí y P17 vacía -> NA (el puntaje total queda faltante)",
      "Dijo que toma medidas pero no indicó cuáles: no se inventa la respuesta (Devolución, sección 2).",
      es(d$U_P16_medidas, "Sí") & is.na(d$P17_medidas_cuales), "Decisión de la Devolución")
regla("E4_C4_P17_medidas", "P16 = No -> 0 aunque P17 tenga opciones marcadas (marca E4_rev_P16no_P17)",
      "Regla de la Devolución para preguntas de seguimiento. Contradicción conservada como marca.",
      es(d$U_P16_medidas, "No") & !is.na(d$P17_medidas_cuales), "Decisión de la Devolución (contradicción marcada)")
regla("E4_C4_P17_medidas", "P16 = Sí y P17 solo con texto libre -> 0 (y se verifica el caso)",
      "El componente pide «al menos una medida de la lista».",
      es(d$U_P16_medidas, "Sí") & !p17_lista & !is.na(d$P17_medidas_cuales), "Estadística (verificar)")
# C5. P18 nombra a un profesional como fuente sobre prevención
r18 <- !is.na(d$P18_fuente_info)
d$E4_C5_P18_fuente_prof <- ifelse(r18, as.numeric(alguno_1(d, P18_PROF)), 0)
regla("E4_C5_P18_fuente_prof", "Médico, kinesiólogo, psicólogo, nutricionista o profesor de EF = 1; coach, running team, internet, ChatGPT o texto libre = 0",
      "Lista de la Devolución. El profesor de EF cuenta como profesional (confirmado por el equipo el 05/12/2026).",
      r18 & alguno_1(d, "P18_prof_ef") & !alguno_1(d, setdiff(P18_PROF, "P18_prof_ef")), "Decisión del equipo (confirmada 05/12/2026)")
regla("E4_C5_P18_fuente_prof", "P18 vacía -> 0 en el puntaje principal; NA en la sensibilidad estricta",
      "La Devolución informa un solo faltante (P17). P18 se preguntó a todas: vacío = no declara una fuente profesional.",
      !r18 & d$completo_seccion_principal, "Decisión del equipo (confirmada 05/12/2026); NA solo en la sensibilidad estricta")
regla("E4_C5_P18_fuente_prof", "Texto libre de P18 (osteópata, quiropráctico, «soy profesional de la salud») no suma",
      "No está en la lista de profesionales de la Devolución; no se recodifica texto libre.",
      r18 & !is.na(d$P18_texto_libre) & !alguno_1(d, P18_PROF), "Estadística (a validar)")
# C6. P21 psicólogo clínico o deportivo (P20 es la pregunta filtro)
psico21 <- alguno_1(d, c("P21_psicologo_clinico", "P21_psicologo_deporte"))
d$E4_C6_P21_psicologo <- dplyr::case_when(
  es(d$U_P20_salud_mental, "No") ~ 0,
  es(d$U_P20_salud_mental, "Sí") & psico21 ~ 1,
  es(d$U_P20_salud_mental, "Sí") & !is.na(d$P21_con_quien) ~ 0,
  es(d$U_P20_salud_mental, "Sí") ~ 0,          # omisión en P21: 0 en el principal, NA en la estricta
  TRUE ~ NA_real_)
regla("E4_C6_P21_psicologo", "P20 = No -> 0 aunque P21 tenga respuesta (marca E4_rev_P20no_P21)",
      "Regla de la Devolución para preguntas de seguimiento.",
      es(d$U_P20_salud_mental, "No") & !is.na(d$P21_con_quien), "Decisión de la Devolución (contradicción marcada)")
regla("E4_C6_P21_psicologo", "P20 = Sí y P21 vacía -> 0 en el principal; NA en la sensibilidad estricta",
      "Omisión en pregunta aplicable. La Devolución no la trata como faltante.",
      es(d$U_P20_salud_mental, "Sí") & is.na(d$P21_con_quien), "Decisión del equipo (confirmada 05/12/2026); NA solo en la sensibilidad estricta")
regla("E4_C6_P21_psicologo", "«Psiquiatra» escrito en Otros no suma",
      "El componente pide psicólogo clínico o deportivo.",
      es(d$U_P20_salud_mental, "Sí") & str_detect(coalesce(d$P21_texto_libre, ""), "Psiquiatra") & !psico21,
      "Decisión de la Devolución")
# C7-C8. P24 hidratación y alimentación
d$E4_C7_P24_hidratacion  <- sino01(d$U_P24_hidratacion)
d$E4_C8_P24_alimentacion <- sino01(d$U_P24_alimentacion)
# C9. P26 indicado por nutricionista o médico
d$E4_C9_P26_prof <- ifelse(!is.na(d$FUE_P26_salud), d$FUE_P26_salud, 0)
regla("E4_C9_P26_prof", "Nutricionista, Médico, Deportólogo, Traumatólogo-Nutricionista y «MEDICO, PROFESOR» = 1",
      "Indicación de un profesional de la salud, según la recodificación de codigo.R.",
      es(d$FUE_P26_salud, 1), "Decisión de la Devolución")
regla("E4_C9_P26_prof", "P26 vacía -> 0 en el principal (no usa suplementos o no fue indicado); NA en la estricta solo si P24 suplementos = Sí",
      "P26 no tiene pregunta filtro explícita. Vacío con P24 suplementos = Sí es una posible omisión.",
      is.na(d$P26_indicado_por) & es(d$U_P24_suplementos, "Sí"), "Decisión del equipo (confirmada 05/12/2026); NA solo en la sensibilidad estricta")

C9N <- c("E4_C1_P02_planifica", "E4_C2_apto_fisico", "E4_C3_P10_consulta", "E4_C4_P17_medidas",
         "E4_C5_P18_fuente_prof", "E4_C6_P21_psicologo", "E4_C7_P24_hidratacion",
         "E4_C8_P24_alimentacion", "E4_C9_P26_prof")
ETQ9 <- c("1. Planifica el entrenamiento regularmente (P02)", "2. Apto físico al día",
          "3. Consulta a profesionales (P10)", "4. Toma al menos una medida preventiva (P17)",
          "5. Se informa con un profesional (P18)", "6. Trabaja su salud mental con psicólogo/a (P21)",
          "7. Planifica la hidratación (P24)", "8. Planifica la alimentación (P24)",
          "9. Suplemento indicado por nutricionista o médico (P26)")
names(ETQ9) <- C9N
# Control: cada componente aporta como máximo 1 punto
stopifnot(all(unlist(d[C9N]) %in% c(0, 1, NA)))
for (cc in C9N) d[[cc]][!d$completo_seccion_principal] <- NA

d$E4_AUT9_puntaje <- rowSums(d[C9N])                 # NA si falta algún componente
d$E4_AUT9_n_componentes <- rowSums(!is.na(d[C9N]))
CORTES <- function(x) cut(x, breaks = c(-Inf, 5, 7, Inf), labels = c("Bajo (0-5)", "Medio (6-7)", "Alto (8-9)"))
d$E4_AUT9_nivel <- as.character(CORTES(d$E4_AUT9_puntaje))
# Sensibilidad sin P10 (evita la superposición con la variable de H2)
d$E4_AUT8_sin_P10 <- rowSums(d[setdiff(C9N, "E4_C3_P10_consulta")])
# Sensibilidad estricta: omisiones en preguntas aplicables = NA
estricto <- d[C9N]
estricto$E4_C5_P18_fuente_prof[!r18] <- NA
estricto$E4_C6_P21_psicologo[es(d$U_P20_salud_mental, "Sí") & is.na(d$P21_con_quien)] <- NA
estricto$E4_C9_P26_prof[is.na(d$P26_indicado_por) & es(d$U_P24_suplementos, "Sí")] <- NA
d$E4_AUT9_estricto <- rowSums(estricto); d$E4_AUT9_estricto[!d$completo_seccion_principal] <- NA
# Marcas de revisión (no cambian ninguna respuesta)
d$E4_rev_P16no_P17  <- as.integer(es(d$U_P16_medidas, "No") & !is.na(d$P17_medidas_cuales))
d$E4_rev_P16si_sinP17 <- as.integer(es(d$U_P16_medidas, "Sí") & is.na(d$P17_medidas_cuales))
d$E4_rev_P20no_P21  <- as.integer(es(d$U_P20_salud_mental, "No") & !is.na(d$P21_con_quien))
d$E4_rev_P10no_P11  <- as.integer(es(d$U_P10_acompanamiento, "No") & !is.na(d$P11_prof_acomp))

w <- d[M, ]
n_validos <- sum(!is.na(w$E4_AUT9_puntaje))
niv <- table(factor(w$E4_AUT9_nivel, levels = c("Bajo (0-5)", "Medio (6-7)", "Alto (8-9)")))
cat("Puntaje 0-9: válidos ", n_validos, "; niveles ", paste(names(niv), niv, collapse = ", "), "\n", sep = "")

# Conciliación con la Devolución (35 / 77 / 93 y 204 válidos) ------------------
# HIST_AUT_s9 (codigo.R) reconstruye el cálculo que dio 35/77/93.
hist_niv <- table(CORTES(w$HIST_AUT_s9))
dif <- w$E4_AUT9_puntaje != w$HIST_AUT_s9 | xor(is.na(w$E4_AUT9_puntaje), is.na(w$HIST_AUT_s9))
motivo_dif <- function(i) {
  r <- w[i, ]; m <- character(0)
  if (r$E4_rev_P16si_sinP17 == 1) m <- c(m, "P16 Sí y P17 vacía: la Devolución pide faltante, el cálculo previo sumó 0")
  if (r$E4_rev_P16no_P17 == 1) m <- c(m, "P16 No con P17 marcada: el cálculo previo sumó P17")
  if (es(r$P18_prof_ef, 1) && !alguno_1(r, setdiff(P18_PROF, "P18_prof_ef"))) m <- c(m, "P18 solo profesor de EF: ahora suma (el cálculo previo no lo incluía)")
  if (r$E4_rev_P20no_P21 == 1 && alguno_1(r, c("P21_psicologo_clinico", "P21_psicologo_deporte"))) m <- c(m, "P20 No con psicólogo en P21: el cálculo previo sumó P21")
  if (length(m) == 0) m <- "Otra diferencia (revisar)"
  paste(m, collapse = " | ")
}
conc <- data.frame(ID = w$ID[which(dif)], puntaje_previo_HIST_s9 = w$HIST_AUT_s9[which(dif)],
                   puntaje_nuevo_E4 = w$E4_AUT9_puntaje[which(dif)],
                   motivo = vapply(which(dif), motivo_dif, character(1)))
write_csv(conc, file.path(SALIDA4, "tablas", "B2_conciliacion_puntaje_vs_Devolucion.csv"), na = "")
conc_niv <- data.frame(
  nivel = c(names(niv), "Faltante", "Total"),
  Devolucion_informada = c(35, 77, 93, NA, 205),
  calculo_previo_HIST_s9 = c(as.integer(hist_niv), sum(is.na(w$HIST_AUT_s9)), nrow(w)),
  puntaje_nuevo_E4 = c(as.integer(niv), sum(is.na(w$E4_AUT9_puntaje)), nrow(w)),
  sensibilidad_estricta = c(as.integer(table(CORTES(w$E4_AUT9_estricto))), sum(is.na(w$E4_AUT9_estricto)), nrow(w)))
write_csv(conc_niv, file.path(SALIDA4, "tablas", "B1_niveles_puntaje_conciliacion.csv"), na = "")
print(conc_niv)

# Tabla de componentes -----------------------------------------------------
comp_tab <- do.call(rbind, lapply(C9N, function(cc) {
  x <- w[[cc]]
  data.frame(componente = ETQ9[[cc]], variable = cc, cumple_1 = sum(x == 1, na.rm = TRUE),
             no_cumple_0 = sum(x == 0, na.rm = TRUE), faltante_NA = sum(is.na(x)),
             denominador = sum(!is.na(x)), porcentaje_cumple = round(100 * mean(x, na.rm = TRUE), 1))
}))
write_csv(comp_tab, file.path(SALIDA4, "tablas", "B3_componentes_puntaje.csv"), na = "")
dist_punt <- data.frame(puntaje = 0:9, n = sapply(0:9, function(k) sum(w$E4_AUT9_puntaje == k, na.rm = TRUE)))
dist_punt$porcentaje_validos <- round(100 * dist_punt$n / n_validos, 1)
write_csv(dist_punt, file.path(SALIDA4, "tablas", "B4_distribucion_puntaje.csv"), na = "")
resumen_punt <- data.frame(
  indicador = c("Puntaje 0-9 (principal)", "Puntaje 0-8 sin P10", "Puntaje 0-9 estricto", "Índice previo 0-6 (codigo.R)", "Cálculo previo 9 conductas (HIST_s9)"),
  variable = c("E4_AUT9_puntaje", "E4_AUT8_sin_P10", "E4_AUT9_estricto", "AUT_indice_exploratorio", "HIST_AUT_s9"))
resumen_punt <- cbind(resumen_punt, do.call(rbind, lapply(resumen_punt$variable, function(v) {
  x <- w[[v]]
  data.frame(validos = sum(!is.na(x)), faltantes = sum(is.na(x)), media = round(mean(x, na.rm = TRUE), 2),
             de = round(sd(x, na.rm = TRUE), 2), mediana = median(x, na.rm = TRUE),
             p25 = quantile(x, .25, na.rm = TRUE, names = FALSE), p75 = quantile(x, .75, na.rm = TRUE, names = FALSE),
             minimo = min(x, na.rm = TRUE), maximo = max(x, na.rm = TRUE))
})))
write_csv(resumen_punt, file.path(SALIDA4, "tablas", "B5_resumen_indicadores.csv"), na = "")

# =============================================================================
# 5. FUNCIONES DE APOYO PARA TABLAS, GRÁFICOS Y PRUEBAS
# =============================================================================
AZUL <- E$AZUL; NARANJA <- E$NARANJA; GRIS <- E$GRIS; TEXTO2 <- E$TEXTO2
tema <- E$tema
NIV_COL <- c("Bajo (0-5)" = "#b7d3f5", "Medio (6-7)" = "#6aa6ec", "Alto (8-9)" = "#1f5fae")
guardar4 <- function(g, nombre, alto = 4.8, ancho = 8) {
  if (!is.null(g$labels$caption)) g$labels$caption <- stringr::str_wrap(g$labels$caption, width = 120)
  ggsave(file.path(SALIDA4, "graficos", paste0(nombre, ".png")), g, width = ancho, height = alto,
         units = "in", dpi = 150, bg = "white")
  invisible(g)
}
fmt_p <- function(p) ifelse(is.na(p), "", ifelse(p < 0.001, "< 0,001", formatC(p, format = "f", digits = 3, decimal.mark = ",")))
fmt <- function(x, k = 2) formatC(x, format = "f", digits = k, decimal.mark = ",")
pct <- function(a, b) { out <- round(100 * a / b, 1); out[!is.finite(out)] <- NA; out }

RES <- list()
resultado <- function(hip, tipo, analisis, variables, n, excluidos, prueba, estadistico, p, efecto, ic, lectura) {
  RES[[length(RES) + 1L]] <<- data.frame(
    hipotesis = hip, tipo = tipo, analisis = analisis, variables = variables, n_efectivo = n,
    faltantes_o_exclusiones = excluidos, prueba = prueba, estadistico = estadistico, valor_p = p,
    efecto = efecto, IC95 = ic, lectura = lectura, stringsAsFactors = FALSE)
}

spearman <- function(x, y) {
  ok <- !is.na(x) & !is.na(y); x <- x[ok]; y <- y[ok]; n <- length(x)
  r <- suppressWarnings(cor(x, y, method = "spearman"))
  p2 <- suppressWarnings(cor.test(x, y, method = "spearman", exact = FALSE)$p.value)
  p1 <- suppressWarnings(cor.test(x, y, method = "spearman", exact = FALSE, alternative = "greater")$p.value)
  se <- sqrt((1 + r^2 / 2) / (n - 3))                      # Bonett y Wright (2000)
  ic <- tanh(atanh(r) + c(-1, 1) * qnorm(0.975) * se)
  list(n = n, r = r, p2 = p2, p1 = p1, li = ic[1], ls = ic[2])
}
chi2 <- function(tab) {
  ct <- suppressWarnings(chisq.test(tab, correct = FALSE))
  ex <- ct$expected
  v <- sqrt(unname(ct$statistic) / (sum(tab) * (min(dim(tab)) - 1)))
  fi <- tryCatch(fisher.test(tab)$p.value, error = function(e) fisher.test(tab, simulate.p.value = TRUE, B = 1e5)$p.value)
  list(x2 = unname(ct$statistic), gl = unname(ct$parameter), p = ct$p.value, min_esp = min(ex),
       pct_menor5 = round(100 * mean(ex < 5), 1), v = v, p_fisher = fi,
       supuesto_ok = min(ex) >= 1 && mean(ex < 5) <= 0.2, esperadas = ex)
}
binom1 <- function(x, n) {
  b1 <- binom.test(x, n, p = 0.5, alternative = "greater")
  b2 <- binom.test(x, n, p = 0.5)
  list(x = x, n = n, prop = x / n, p1 = b1$p.value, li = b2$conf.int[1], ls = b2$conf.int[2])
}
tabla_cruzada <- function(fila, col, nombre_fila, nombre_col) {
  t <- table(fila, col)
  out <- as.data.frame.matrix(t)
  pc <- round(100 * prop.table(t, 1), 1)
  res <- data.frame(check.names = FALSE, x = rownames(out))
  names(res) <- nombre_fila
  for (k in colnames(out)) res[[paste0(k, " n")]] <- out[[k]]
  for (k in colnames(out)) res[[paste0(k, " %")]] <- pc[, k]
  res$Total <- rowSums(out)
  tot <- c(list("Total"), as.list(colSums(out)), as.list(round(100 * colSums(out) / sum(out), 1)), list(sum(out)))
  res <- rbind(res, setNames(as.data.frame(tot, check.names = FALSE), names(res)))
  attr(res, "nota") <- paste("Porcentajes dentro de cada", nombre_fila)
  res
}

# =============================================================================
# 6. DESCRIPTIVOS (tablas C y gráficos 12 en adelante)
# =============================================================================
N <- nrow(w)
w$E4_dist_P03 <- factor(paste(w$DIST_P03_km, "km"), levels = c("5 km", "10 km", "15 km", "21 km"))
w$E4_dist_grupo <- factor(ifelse(w$DIST_P03_km %in% c(5, 10), "5-10 km", "15-21 km"), levels = c("5-10 km", "15-21 km"))
w$E4_edad_rango <- factor(w$U_edad, levels = c("25 a 34 años", "35 a 44 años", "45 a 54 años", "55 a 60 años"))
w$E4_edad_2 <- factor(ifelse(w$EDAD_45_o_mas == 1, "45 años o más", "Hasta 44 años"), levels = c("Hasta 44 años", "45 años o más"))
w$E4_AUT9_nivel <- factor(w$E4_AUT9_nivel, levels = names(NIV_COL))

# Inventario de gráficos de codigo.R (01-11) -------------------------------------
inventario <- data.frame(
  grafico = c("01_flujo_seleccion", "02_registros_por_version", "03_faltantes_muestra", "04_inconsistencias_tipo",
              "05_antes_despues", "06_inclusion_motivos", "07_perfil_muestra", "08_conductas_autocuidado",
              "09_indice_autocuidado", "10_acompanamiento", "11_lesiones"),
  contenido = c("Flujo de selección 815 -> 668 -> 205", "Registros por versión del formulario",
                "Faltantes por variable en la muestra", "Inconsistencias según su tipo",
                "Antes y después del procesamiento", "Motivos de no inclusión", "Perfil de la muestra (edad, distancia, etc.)",
                "Seis conductas del índice previo 0-6", "Distribución del índice previo 0-6",
                "Acompañamiento P10 / P11 general y sanitario", "Lesiones P14 / P15"),
  estado = c(rep("Vigente: se reutiliza sin cambios", 7),
             "Antecedente: reemplazado para H1 por 12_conductas_9",
             "Antecedente: reemplazado para H1 por 13_puntaje_9",
             "Vigente (complementa 16_P10_por_distancia)", "Vigente"))
inventario$archivo_generado <- file.exists(file.path(SALIDA4, "salidas_codigoR", "graficos", paste0(inventario$grafico, ".png")))
write_csv(inventario, file.path(SALIDA4, "tablas", "C0_inventario_graficos_codigoR.csv"), na = "")

# Distancia y edad --------------------------------------------------------------
t_dist <- data.frame(distancia_P03 = levels(w$E4_dist_P03), n = as.integer(table(w$E4_dist_P03)))
t_dist$porcentaje <- pct(t_dist$n, N); t_dist$grupo <- ifelse(t_dist$distancia_P03 %in% c("5 km", "10 km"), "5-10 km", "15-21 km")
write_csv(t_dist, file.path(SALIDA4, "tablas", "C1_distancia_P03.csv"))
t_edad_dist <- tabla_cruzada(w$E4_dist_P03, w$E4_edad_rango, "distancia_P03", "edad")
write_csv(t_edad_dist, file.path(SALIDA4, "tablas", "C2_edad_por_distancia.csv"))
t_edad2_dist <- tabla_cruzada(w$E4_dist_P03, w$E4_edad_2, "distancia_P03", "edad")
write_csv(t_edad2_dist, file.path(SALIDA4, "tablas", "C3_edad_2grupos_por_distancia.csv"))

# Gráfico 12: nueve conductas
g12d <- comp_tab; g12d$componente <- factor(g12d$componente, levels = rev(ETQ9))
g12d$etq <- sprintf("%d de %d (%s %%)", g12d$cumple_1, g12d$denominador, fmt(g12d$porcentaje_cumple, 0))
g <- ggplot(g12d, aes(porcentaje_cumple, componente)) +
  geom_col(fill = AZUL, width = 0.65) +
  geom_text(aes(label = etq), hjust = -0.05, size = 3.1) +
  scale_x_continuous(limits = c(0, 125), breaks = seq(0, 100, 25), labels = function(x) paste0(x, " %")) +
  labs(title = "Frecuencia de las nueve conductas del puntaje de autocuidado",
       subtitle = sprintf("Muestra principal: %d participantes. Denominador = casos válidos de cada conducta", N),
       x = "Participantes que cumplen la conducta", y = NULL,
       caption = "Faltantes: 1 en la conducta 4 (dijo que toma medidas preventivas y no indicó cuáles). Las conductas 2 y 4 superan el 95 % y casi no diferencian.") +
  tema
guardar4(g, "12_conductas_9", alto = 4.6)

# Gráfico 13: distribución del puntaje y niveles
g13d <- dist_punt; g13d$nivel <- factor(as.character(CORTES(g13d$puntaje)), levels = names(NIV_COL))
g13d$etq <- ifelse(g13d$n > 0, sprintf("%d", g13d$n), "")
g <- ggplot(g13d, aes(factor(puntaje), n, fill = nivel)) +
  geom_col(width = 0.75) +
  geom_text(aes(label = etq), vjust = -0.4, size = 3.2) +
  scale_fill_manual(values = NIV_COL, drop = FALSE,
                    labels = sprintf("%s: %d (%s %%)", names(niv), as.integer(niv), fmt(100 * as.integer(niv) / n_validos, 1))) +
  scale_y_continuous(expand = expansion(mult = c(0, 0.15))) +
  labs(title = "Puntaje de autocuidado (0 a 9) y sus tres niveles",
       subtitle = sprintf("%d puntajes válidos de %d (1 faltante). Mediana %s; rango observado %d a %d",
                          n_validos, N, fmt(median(w$E4_AUT9_puntaje, na.rm = TRUE), 0),
                          min(w$E4_AUT9_puntaje, na.rm = TRUE), max(w$E4_AUT9_puntaje, na.rm = TRUE)),
       x = "Cantidad de conductas declaradas", y = "Participantes", fill = "Nivel",
       caption = "Cortes fijados por la Devolución antes de cruzar con la distancia. Indicador del estudio, no una escala validada.") +
  tema + theme(legend.position = "top", panel.grid.major.y = element_line(color = "#ececec"), panel.grid.major.x = element_blank())
guardar4(g, "13_puntaje_9_distribucion")

# Gráfico 14: distancia P03
g14d <- t_dist; g14d$distancia_P03 <- factor(g14d$distancia_P03, levels = rev(levels(w$E4_dist_P03)))
g14d$etq <- sprintf("%d (%s %%)", g14d$n, fmt(g14d$porcentaje, 0))
g <- ggplot(g14d, aes(n, distancia_P03, fill = grupo)) + geom_col(width = 0.65) +
  geom_text(aes(label = etq), hjust = -0.1, size = 3.2) +
  scale_fill_manual(values = c("5-10 km" = AZUL, "15-21 km" = NARANJA)) +
  scale_x_continuous(expand = expansion(mult = c(0, 0.2))) +
  labs(title = "Distancia competitiva habitual (P03)", subtitle = sprintf("Muestra principal: %d participantes, sin faltantes", N),
       x = "Participantes", y = NULL, fill = "Grupo para H2",
       caption = sprintf("Grupos: 5-10 km = %d; 15-21 km = %d.", sum(t_dist$n[1:2]), sum(t_dist$n[3:4]))) +
  tema + theme(legend.position = "top")
guardar4(g, "14_distancia_P03", alto = 3.8)

# Gráfico 15: edad por distancia (posible confusión)
g15d <- as.data.frame(table(dist = w$E4_dist_P03, edad = w$E4_edad_rango))
g15d <- g15d %>% group_by(dist) %>% mutate(tot = sum(Freq), p = Freq / tot) %>% ungroup()
g15d$dist_lab <- factor(sprintf("%s (n = %d)", g15d$dist, g15d$tot), levels = unique(sprintf("%s (n = %d)", g15d$dist, g15d$tot)))
EDAD_COL <- c("25 a 34 años" = "#cfe1f7", "35 a 44 años" = "#8dbbef", "45 a 54 años" = "#3f86d9", "55 a 60 años" = "#1a4f91")
g <- ggplot(g15d, aes(p, forcats_rev <- factor(dist_lab, levels = rev(levels(dist_lab))), fill = edad)) +
  geom_col(width = 0.65, color = "white", linewidth = 0.4, position = position_stack(reverse = TRUE)) +
  geom_text(aes(label = ifelse(p >= 0.07, sprintf("%d", Freq), "")), position = position_stack(vjust = 0.5, reverse = TRUE), size = 3,
            color = ifelse(g15d$edad %in% c("45 a 54 años", "55 a 60 años"), "white", "#191919")) +
  scale_fill_manual(values = EDAD_COL) +
  scale_x_continuous(labels = function(x) paste0(100 * x, " %")) +
  labs(title = "Rango de edad según la distancia habitual (P03)",
       subtitle = sprintf("Porcentaje dentro de cada distancia. 45 años o más: %s",
                          paste(sprintf("%s %s %%", levels(w$E4_dist_P03),
                                        fmt(100 * tapply(w$EDAD_45_o_mas, w$E4_dist_P03, mean), 0)), collapse = " · ")),
       x = NULL, y = NULL, fill = "Edad", caption = "Las etiquetas muestran el número de participantes. La edad se preguntó por rangos.") +
  tema + theme(legend.position = "top")
guardar4(g, "15_edad_por_distancia", alto = 3.8)

# P10 por grupo de distancia -----------------------------------------------------
t_p10 <- tabla_cruzada(w$E4_dist_grupo, factor(w$U_P10_acompanamiento, levels = c("Sí", "No")), "grupo_distancia", "P10")
write_csv(t_p10, file.path(SALIDA4, "tablas", "C4_P10_por_grupo_distancia.csv"))
t_p10_4 <- tabla_cruzada(w$E4_dist_P03, factor(w$U_P10_acompanamiento, levels = c("Sí", "No")), "distancia_P03", "P10")
write_csv(t_p10_4, file.path(SALIDA4, "tablas", "C5_P10_por_distancia_4.csv"))
g16d <- w %>% group_by(grupo = E4_dist_grupo) %>% summarise(si = sum(U_P10_acompanamiento == "Sí"), n = n()) %>%
  mutate(p = si / n, li = mapply(function(a, b) binom.test(a, b)$conf.int[1], si, n),
         ls = mapply(function(a, b) binom.test(a, b)$conf.int[2], si, n))
g <- ggplot(g16d, aes(p, grupo, color = grupo)) +
  geom_errorbarh(aes(xmin = li, xmax = ls), height = 0.15, linewidth = 0.8) + geom_point(size = 3.5) +
  geom_text(aes(label = sprintf("%d de %d (%s %%)", si, n, fmt(100 * p, 1))), vjust = -1.3, size = 3.3, color = "#191919") +
  scale_color_manual(values = c("5-10 km" = AZUL, "15-21 km" = NARANJA), guide = "none") +
  scale_x_continuous(limits = c(0.5, 1), labels = function(x) paste0(100 * x, " %")) +
  labs(title = "Consulta a profesionales (P10 = Sí) según el grupo de distancia",
       subtitle = "Proporción con intervalo de confianza del 95 % (Clopper-Pearson). Sin faltantes en P10",
       x = "Participantes que consultan a profesionales", y = NULL,
       caption = "P10 incluye profesionales de la salud y del deporte según la Devolución. 10 participantes respondieron No en P10 y nombraron profesionales en P11: se respeta P10.") +
  tema
guardar4(g, "16_P10_por_distancia", alto = 3.4)

# P13: propósito declarado por participante -----------------------------------------
lab_p13 <- function(tipo, estado) {
  dplyr::case_when(
    tipo == "Solo prevención" ~ "Solo prevención",
    tipo == "Solo rehabilitación" ~ "Solo rehabilitación",
    tipo == "Prevención y rehabilitación" ~ "Ambas",
    grepl("^Ningún profesional", tipo) & grepl("Ninguno", estado) ~ "Ninguna: marcó solo la fila «Ninguno» (ambigua)",
    grepl("^Ningún profesional", tipo) ~ "Ninguna: solo profesionales fuera del alcance",
    grepl("^Indeterminado", tipo) ~ "Indeterminada: solo la fila «Otro»",
    grepl("^Contradicción", estado) ~ "Indeterminada: «Ninguno» junto con profesionales",
    grepl("^Grilla vacía", estado) ~ "Sin respuesta (grilla vacía)",
    TRUE ~ "Revisar")
}
w$E4_P13_clase_general <- lab_p13(w$PYR_general_tipo, w$PYR_estado_P13)
w$E4_P13_clase_salud   <- lab_p13(w$PYR_salud_tipo, w$PYR_estado_P13)
ORD13 <- c("Solo prevención", "Solo rehabilitación", "Ambas", "Ninguna: marcó solo la fila «Ninguno» (ambigua)",
           "Ninguna: solo profesionales fuera del alcance", "Indeterminada: solo la fila «Otro»",
           "Indeterminada: «Ninguno» junto con profesionales", "Sin respuesta (grilla vacía)")
stopifnot(!any(w$E4_P13_clase_general == "Revisar"), !any(w$E4_P13_clase_salud == "Revisar"))
t_p13 <- data.frame(clase = ORD13,
                    salud_y_prof_EF_n = sapply(ORD13, function(k) sum(w$E4_P13_clase_general == k)),
                    solo_salud_n = sapply(ORD13, function(k) sum(w$E4_P13_clase_salud == k)), row.names = NULL)
t_p13$salud_y_prof_EF_pct <- pct(t_p13$salud_y_prof_EF_n, N); t_p13$solo_salud_pct <- pct(t_p13$solo_salud_n, N)
write_csv(t_p13, file.path(SALIDA4, "tablas", "C6_P13_proposito_por_participante.csv"))
# Menciones por profesional (descriptivo, como en «Variables e hipótesis»)
PROF13 <- c(kinesiologo = "Kinesiólogo", psicologo = "Psicólogo", nutricionista = "Nutricionista", psiquiatria = "Psiquiatría",
            medico = "Médico", prof_ef = "Profesor de EF", otro = "Otro", ninguno = "Fila «Ninguno»")
t_p13_prof <- do.call(rbind, lapply(names(PROF13), function(p) {
  pv <- w[[paste0("P13_", p, "_prev")]]; rh <- w[[paste0("P13_", p, "_rehab")]]
  data.frame(profesional = PROF13[[p]], solo_prevencion = sum(pv == 1 & rh == 0, na.rm = TRUE),
             solo_rehabilitacion = sum(pv == 0 & rh == 1, na.rm = TRUE), ambas = sum(pv == 1 & rh == 1, na.rm = TRUE),
             participantes_que_lo_marcan = sum(pv == 1 | rh == 1, na.rm = TRUE))
}))
write_csv(t_p13_prof, file.path(SALIDA4, "tablas", "C7_P13_por_profesional.csv"))

g17d <- t_p13; g17d$clase <- factor(g17d$clase, levels = rev(ORD13))
g17d$grupo <- ifelse(g17d$clase %in% c("Solo prevención", "Solo rehabilitación", "Ambas"), "Indica algún propósito", "Sin propósito clasificable")
g <- ggplot(g17d, aes(salud_y_prof_EF_n, clase, fill = grupo)) + geom_col(width = 0.65) +
  geom_text(aes(label = sprintf("%d (%s %%)", salud_y_prof_EF_n, fmt(salud_y_prof_EF_pct, 0))), hjust = -0.1, size = 3.1) +
  scale_fill_manual(values = c("Indica algún propósito" = AZUL, "Sin propósito clasificable" = GRIS)) +
  scale_x_continuous(expand = expansion(mult = c(0, 0.2))) +
  labs(title = "Propósito declarado de consulta en P13, por participante",
       subtitle = sprintf("Alcance: profesionales de la salud y profesor de EF. N = %d; cada participante se cuenta una vez", N),
       x = "Participantes", y = NULL, fill = NULL,
       caption = "La fila «Ninguno» de la grilla admitía marcar prevención/rehabilitación: esos casos se tratan como «sin profesional» y se señalan como ambiguos. «Otro» no permite saber si es un profesional.") +
  tema + theme(legend.position = "top")
guardar4(g, "17_P13_proposito", alto = 4.4)

# Fuentes: P18 (participantes vs menciones), P21, P26 ------------------------------
P18_OPC <- c(medico = "Médico", kinesiologo = "Kinesiólogo", psicologo = "Psicólogo", nutricionista = "Nutricionista",
             prof_ef = "Profesor de EF", coach = "Coach", running_team = "Running team", internet = "Páginas de internet",
             chatgpt = "ChatGPT")
r18w <- !is.na(w$P18_fuente_info); n18 <- sum(r18w)
menc <- sapply(names(P18_OPC), function(k) sum(w[[paste0("P18_", k)]][r18w] == 1, na.rm = TRUE))
t_p18 <- data.frame(opcion = unname(P18_OPC), participantes = unname(menc),
                    pct_participantes = pct(unname(menc), n18), pct_menciones = pct(unname(menc), sum(menc)))
t_p18 <- rbind(t_p18, data.frame(opcion = c("Texto libre (no se recodifica)", "Total de menciones de la lista"),
                                 participantes = c(sum(!is.na(w$P18_texto_libre)), sum(menc)),
                                 pct_participantes = c(pct(sum(!is.na(w$P18_texto_libre)), n18), NA),
                                 pct_menciones = c(NA, 100)))
attr(t_p18, "nota") <- sprintf("Respondieron P18: %d de %d (%d sin respuesta). Menciones de la lista: %d.", n18, N, N - n18, sum(menc))
write_csv(t_p18, file.path(SALIDA4, "tablas", "C8_P18_fuentes_participantes_y_menciones.csv"))
g18d <- t_p18[seq_along(P18_OPC), ] %>% pivot_longer(c(pct_participantes, pct_menciones), names_to = "base", values_to = "p") %>%
  mutate(base = factor(ifelse(base == "pct_participantes", sprintf("%% de participantes (base %d)", n18),
                              sprintf("%% de menciones (base %d)", sum(menc))),
                       levels = c(sprintf("%% de participantes (base %d)", n18), sprintf("%% de menciones (base %d)", sum(menc)))),
         opcion = factor(opcion, levels = rev(t_p18$opcion[order(-t_p18$participantes[seq_along(P18_OPC)])])))
g <- ggplot(g18d, aes(p, opcion, fill = base)) +
  geom_col(position = position_dodge(width = 0.75), width = 0.7) +
  geom_text(aes(label = paste0(fmt(p, 0), " %")), position = position_dodge(width = 0.75), hjust = -0.15, size = 2.9) +
  scale_fill_manual(values = setNames(c(AZUL, NARANJA), levels(g18d$base))) +
  scale_x_continuous(expand = expansion(mult = c(0, 0.15)), labels = function(x) paste0(x, " %")) +
  labs(title = "P18. Fuente de información sobre prevención de lesiones",
       subtitle = sprintf("Selección múltiple. Los %% de participantes suman más de 100; los de menciones suman 100. %d sin respuesta", N - n18),
       x = NULL, y = NULL, fill = NULL,
       caption = sprintf("Coach o running team, contando a cada participante una vez: %d de %d (%s %%). Como parte de todas las menciones: %d de %d (%s %%).",
                         sum(w$FUE_P18_rt_o_coach, na.rm = TRUE), n18, fmt(100 * mean(w$FUE_P18_rt_o_coach, na.rm = TRUE), 1),
                         menc[["coach"]] + menc[["running_team"]], sum(menc), fmt(100 * (menc[["coach"]] + menc[["running_team"]]) / sum(menc), 1))) +
  tema + theme(legend.position = "top")
guardar4(g, "18_P18_fuentes", alto = 4.8)

apl21w <- es(w$U_P20_salud_mental, "Sí") & !is.na(w$P21_con_quien); n21 <- sum(apl21w)
P21_OPC <- c(psicologo_clinico = "Psicólogo/a", psicologo_deporte = "Psicólogo/a del deporte", coach_mental = "Coach mental / mentoría",
             entrenador = "Entrenador")
m21 <- sapply(names(P21_OPC), function(k) sum(w[[paste0("P21_", k)]][apl21w] == 1, na.rm = TRUE))
t_p21 <- data.frame(opcion = c(unname(P21_OPC), "Texto libre"), participantes = c(unname(m21), sum(!is.na(w$P21_texto_libre[apl21w]))))
t_p21$pct_participantes <- pct(t_p21$participantes, n21)
attr(t_p21, "nota") <- sprintf("Denominador: P20 = Sí y P21 respondida (%d). P20 = Sí sin P21: %d. P20 = No con P21: %d (no se cuentan).",
                               n21, sum(es(w$U_P20_salud_mental, "Sí") & is.na(w$P21_con_quien)), sum(w$E4_rev_P20no_P21))
write_csv(t_p21, file.path(SALIDA4, "tablas", "C9_P21_con_quien.csv"))

r26w <- !is.na(w$FUE_P26_cat); n26 <- sum(r26w)
t_p26 <- as.data.frame(table(categoria = w$FUE_P26_cat[r26w])); names(t_p26)[2] <- "participantes"
t_p26 <- t_p26[order(-t_p26$participantes), ]; t_p26$pct_participantes <- pct(t_p26$participantes, n26)
write_csv(t_p26, file.path(SALIDA4, "tablas", "C10_P26_indicado_por.csv"))

barras_pct <- function(df, x, n, den, titulo, subt, cap, col = AZUL) {
  df[[x]] <- factor(df[[x]], levels = rev(df[[x]]))
  ggplot(df, aes(.data[[n]], .data[[x]])) + geom_col(fill = col, width = 0.65) +
    geom_text(aes(label = sprintf("%d (%s %%)", .data[[n]], fmt(100 * .data[[n]] / den, 0))), hjust = -0.1, size = 3.1) +
    scale_x_continuous(expand = expansion(mult = c(0, 0.22))) +
    labs(title = titulo, subtitle = subt, x = "Participantes", y = NULL, caption = cap) + tema
}
guardar4(barras_pct(t_p21, "opcion", "participantes", n21, "P21. ¿Con quién trabaja su salud mental?",
                    sprintf("Entre quienes respondieron Sí en P20 y contestaron P21: %d. Selección múltiple", n21),
                    attr(t_p21, "nota")), "19_P21_con_quien", alto = 3.6)
guardar4(barras_pct(t_p26, "categoria", "participantes", n26, "P26. ¿Quién indicó el suplemento?",
                    sprintf("Respondieron P26: %d de %d. Respuesta única (textos de «Otro» agrupados por codigo.R)", n26, N),
                    "«MEDICO, PROFESOR» deja indeterminado si el profesor es el entrenador."), "20_P26_indicado_por", alto = 4.2)

# =============================================================================
# 7. H1. A mayor distancia competitiva habitual, mayor puntaje de autocuidado
# =============================================================================
h1 <- spearman(w$DIST_P03_ord, w$E4_AUT9_puntaje)
resultado("H1", "Principal", "Spearman: distancia P03 (5<10<15<21) y puntaje 0-9",
          "DIST_P03_ord; E4_AUT9_puntaje", h1$n, sprintf("%d sin puntaje (P16 Sí, P17 vacía)", N - h1$n),
          "Correlación de Spearman", sprintf("rho = %s", fmt(h1$r, 3)), fmt_p(h1$p2),
          sprintf("rho = %s (p unilateral = %s)", fmt(h1$r, 3), fmt_p(h1$p1)), sprintf("%s a %s", fmt(h1$li, 3), fmt(h1$ls, 3)),
          ifelse(h1$p2 < 0.05 & h1$r > 0, "Apoya H1 (asociación positiva)", "No apoya H1: no hay evidencia de asociación positiva"))

# Tabla distancia x nivel (porcentajes dentro de cada distancia)
wv <- w[!is.na(w$E4_AUT9_puntaje), ]
t_h1 <- tabla_cruzada(wv$E4_dist_P03, wv$E4_AUT9_nivel, "distancia_P03", "nivel")
write_csv(t_h1, file.path(SALIDA4, "tablas", "H1_1_nivel_por_distancia.csv"))
c4 <- chi2(table(wv$E4_dist_P03, wv$E4_AUT9_nivel))
t_h1g <- tabla_cruzada(wv$E4_dist_grupo, wv$E4_AUT9_nivel, "grupo_distancia", "nivel")
write_csv(t_h1g, file.path(SALIDA4, "tablas", "H1_2_nivel_por_grupo_distancia.csv"))
c2 <- chi2(table(wv$E4_dist_grupo, wv$E4_AUT9_nivel))
esp <- rbind(data.frame(tabla = "4 distancias x 3 niveles", round(as.data.frame.matrix(c4$esperadas), 1), check.names = FALSE) %>% tibble::rownames_to_column("fila"),
             data.frame(tabla = "2 grupos x 3 niveles", round(as.data.frame.matrix(c2$esperadas), 1), check.names = FALSE) %>% tibble::rownames_to_column("fila"))
write_csv(esp, file.path(SALIDA4, "tablas", "H1_3_frecuencias_esperadas.csv"))
resultado("H1", "Complementario", "Chi-cuadrado 4 distancias x 3 niveles", "E4_dist_P03; E4_AUT9_nivel", c4$n <- nrow(wv), "1 sin puntaje",
          "Chi-cuadrado de asociación", sprintf("X2 = %s; gl = %d", fmt(c4$x2), c4$gl), fmt_p(c4$p),
          sprintf("V de Cramér = %s", fmt(c4$v, 3)), "",
          sprintf("Supuesto %s: esperada mínima %s; %s %% de celdas < 5. Fisher exacta p = %s. Se usa la agrupación 2 x 3.",
                  ifelse(c4$supuesto_ok, "cumplido", "NO cumplido"), fmt(c4$min_esp, 1), fmt(c4$pct_menor5, 0), fmt_p(c4$p_fisher)))
resultado("H1", "Complementario", "Chi-cuadrado 5-10 vs 15-21 km x 3 niveles", "E4_dist_grupo; E4_AUT9_nivel", nrow(wv), "1 sin puntaje",
          "Chi-cuadrado de asociación", sprintf("X2 = %s; gl = %d", fmt(c2$x2), c2$gl), fmt_p(c2$p),
          sprintf("V de Cramér = %s", fmt(c2$v, 3)), "",
          sprintf("Supuesto %s: esperada mínima %s; %s %% de celdas < 5.", ifelse(c2$supuesto_ok, "cumplido", "NO cumplido"),
                  fmt(c2$min_esp, 1), fmt(c2$pct_menor5, 0)))

# Misma comparación por edad (hasta 44 / 45 o más)
t_h1_edad <- do.call(rbind, lapply(levels(wv$E4_edad_2), function(e) {
  s <- wv[wv$E4_edad_2 == e, ]
  tt <- tabla_cruzada(s$E4_dist_P03, s$E4_AUT9_nivel, "distancia_P03", "nivel")
  cbind(edad = e, tt)
}))
write_csv(t_h1_edad, file.path(SALIDA4, "tablas", "H1_4_nivel_por_distancia_segun_edad.csv"))
for (e in levels(wv$E4_edad_2)) {
  s <- wv[wv$E4_edad_2 == e, ]; h <- spearman(s$DIST_P03_ord, s$E4_AUT9_puntaje)
  resultado("H1", "Sensibilidad", sprintf("Spearman dentro de %s", e), "DIST_P03_ord; E4_AUT9_puntaje", h$n, "",
            "Correlación de Spearman", sprintf("rho = %s", fmt(h$r, 3)), fmt_p(h$p2), sprintf("rho = %s", fmt(h$r, 3)),
            sprintf("%s a %s", fmt(h$li, 3), fmt(h$ls, 3)), "Control simple de la edad (posible confusión)")
}
# Medianas y medias por distancia
t_h1_med <- w %>% group_by(distancia_P03 = E4_dist_P03) %>%
  summarise(n_validos = sum(!is.na(E4_AUT9_puntaje)), faltantes = sum(is.na(E4_AUT9_puntaje)),
            media = round(mean(E4_AUT9_puntaje, na.rm = TRUE), 2), de = round(sd(E4_AUT9_puntaje, na.rm = TRUE), 2),
            mediana = median(E4_AUT9_puntaje, na.rm = TRUE), p25 = quantile(E4_AUT9_puntaje, .25, na.rm = TRUE),
            p75 = quantile(E4_AUT9_puntaje, .75, na.rm = TRUE), media_sin_P10_0a8 = round(mean(E4_AUT8_sin_P10, na.rm = TRUE), 2))
write_csv(t_h1_med, file.path(SALIDA4, "tablas", "H1_5_puntaje_por_distancia.csv"))

# Sensibilidades del indicador y de la población
w$E4_AUT8_sin_P26 <- rowSums(w[setdiff(C9N, "E4_C9_P26_prof")])
sens_h1 <- list(
  c("Puntaje 0-8 sin P10 (sin superposición con H2)", "E4_AUT8_sin_P10", "SEL_muestra_analitica"),
  c("Puntaje 0-8 sin P26 (conducta que más difiere por distancia)", "E4_AUT8_sin_P26", "SEL_muestra_analitica"),
  c("Puntaje 0-9 estricto (omisiones = faltante)", "E4_AUT9_estricto", "SEL_muestra_analitica"),
  c("Índice previo 0-6 (codigo.R, antecedente)", "AUT_indice_exploratorio", "SEL_muestra_analitica"),
  c("Cálculo previo de 9 conductas (HIST_s9, base de 35/77/93)", "HIST_AUT_s9", "SEL_muestra_analitica"),
  c("Puntaje 0-9 en la submuestra 25-50 estricta (121; coincide con «hasta 44 años»)", "E4_AUT9_puntaje", "SEL_sens_25_50_estricta"),
  c("Puntaje 0-9 en la submuestra 25-50 amplia (180)", "E4_AUT9_puntaje", "SEL_sens_25_50_amplia"))
for (s in sens_h1) {
  sub <- w[w[[s[3]]] %in% 1, ]; h <- spearman(sub$DIST_P03_ord, sub[[s[2]]])
  resultado("H1", "Sensibilidad", s[1], paste("DIST_P03_ord;", s[2]), h$n, sprintf("%d faltantes", nrow(sub) - h$n),
            "Correlación de Spearman", sprintf("rho = %s", fmt(h$r, 3)), fmt_p(h$p2), sprintf("rho = %s", fmt(h$r, 3)),
            sprintf("%s a %s", fmt(h$li, 3), fmt(h$ls, 3)), "")
}
# Spearman por componente (descriptivo, para ver qué conducta mueve el resultado)
t_h1_comp <- do.call(rbind, lapply(C9N, function(cc) {
  h <- spearman(w$DIST_P03_ord, w[[cc]])
  cbind(componente = ETQ9[[cc]], data.frame(t(sapply(levels(w$E4_dist_P03), function(k) {
    x <- w[[cc]][w$E4_dist_P03 == k]; sprintf("%s %%", fmt(100 * mean(x, na.rm = TRUE), 0)) }))),
    rho = round(h$r, 3), p = fmt_p(h$p2))
}))
names(t_h1_comp)[2:5] <- paste("%", levels(w$E4_dist_P03))
write_csv(t_h1_comp, file.path(SALIDA4, "tablas", "H1_6_componentes_por_distancia.csv"))

# Gráficos H1
g21d <- as.data.frame(table(dist = wv$E4_dist_P03, nivel = wv$E4_AUT9_nivel)) %>% group_by(dist) %>%
  mutate(tot = sum(Freq), p = Freq / tot) %>% ungroup() %>%
  mutate(dist_lab = factor(sprintf("%s (n = %d)", dist, tot), levels = rev(unique(sprintf("%s (n = %d)", dist, tot)))))
g <- ggplot(g21d, aes(p, dist_lab, fill = nivel)) + geom_col(width = 0.65, color = "white", linewidth = 0.4, position = position_stack(reverse = TRUE)) +
  geom_text(aes(label = ifelse(Freq > 0, sprintf("%d (%s %%)", Freq, fmt(100 * p, 0)), "")), position = position_stack(vjust = 0.5, reverse = TRUE),
            size = 2.9, color = ifelse(g21d$nivel == "Alto (8-9)", "white", "#191919")) +
  scale_fill_manual(values = NIV_COL) + scale_x_continuous(labels = function(x) paste0(100 * x, " %")) +
  labs(title = "H1. Nivel de autocuidado según la distancia habitual (P03)",
       subtitle = sprintf("Porcentaje dentro de cada distancia. %d puntajes válidos.\nSpearman rho = %s (IC 95 %% %s a %s), p = %s",
                          h1$n, fmt(h1$r, 2), fmt(h1$li, 2), fmt(h1$ls, 2), fmt_p(h1$p2)),
       x = NULL, y = NULL, fill = "Nivel", caption = "Estudio transversal con muestra no aleatoria: una asociación no implica causa.") +
  tema + theme(legend.position = "top")
guardar4(g, "21_H1_nivel_por_distancia", alto = 3.9)

set.seed(2026)
g <- ggplot(wv, aes(E4_dist_P03, E4_AUT9_puntaje)) +
  geom_jitter(width = 0.18, height = 0.15, alpha = 0.45, color = AZUL, size = 1.6) +
  stat_summary(fun = median, geom = "crossbar", width = 0.5, color = "#191919", linewidth = 0.35) +
  stat_summary(fun = mean, geom = "point", shape = 23, size = 2.8, fill = NARANJA, color = "white") +
  scale_y_continuous(breaks = 0:9, limits = c(-0.3, 9.3)) +
  labs(title = "H1. Puntaje de autocuidado (0 a 9) por distancia habitual",
       subtitle = "Cada punto es una participante (con leve dispersión para que no se superpongan). Línea = mediana; rombo = media",
       x = "Distancia P03", y = "Puntaje",
       caption = paste(sprintf("%s: n = %d, media %s, mediana %s.", t_h1_med$distancia_P03, t_h1_med$n_validos,
                               fmt(t_h1_med$media, 1), fmt(t_h1_med$mediana, 0)), collapse = " ")) +
  tema + theme(panel.grid.major.y = element_line(color = "#ececec"), panel.grid.major.x = element_blank())
guardar4(g, "22_H1_puntaje_por_distancia")

g23d <- as.data.frame(table(edad = wv$E4_edad_2, dist = wv$E4_dist_P03, nivel = wv$E4_AUT9_nivel)) %>%
  group_by(edad, dist) %>% mutate(tot = sum(Freq), p = ifelse(tot > 0, Freq / tot, 0)) %>% ungroup() %>%
  mutate(dist_lab = factor(paste0(dist, "\n(n = ", tot, ")")))
g <- ggplot(g23d, aes(dist, p, fill = nivel)) + geom_col(width = 0.7, color = "white", linewidth = 0.4, position = position_stack(reverse = TRUE)) +
  geom_text(data = distinct(g23d, edad, dist, tot), aes(dist, 1.04, label = paste0("n = ", tot)), inherit.aes = FALSE, size = 2.9) +
  facet_wrap(~edad) + scale_fill_manual(values = NIV_COL) +
  scale_y_continuous(labels = function(x) paste0(100 * x, " %"), breaks = seq(0, 1, .25)) +
  labs(title = "H1 por edad: nivel de autocuidado según la distancia",
       subtitle = "Porcentaje dentro de cada distancia y grupo de edad (control descriptivo de la edad)",
       x = NULL, y = NULL, fill = "Nivel", caption = "Las celdas con pocas participantes (p. ej. 5 km) son inestables.") +
  tema + theme(legend.position = "top", panel.grid.major.y = element_line(color = "#ececec"))
guardar4(g, "23_H1_por_edad", alto = 4.4)

# =============================================================================
# 8. H2. Mayor proporción de runners de 15-21 km consulta a profesionales
# =============================================================================
h2_tabla <- function(grupo, consulta) {
  t <- table(factor(grupo, levels = c("15-21 km", "5-10 km")), factor(consulta, levels = c(1, 0), labels = c("Sí", "No")))
  a <- t[1, 1]; b <- t[1, 2]; c_ <- t[2, 1]; d_ <- t[2, 2]
  n1 <- a + b; n2 <- c_ + d_; p1 <- a / n1; p2 <- c_ / n2
  dif <- p1 - p2; se <- sqrt(p1 * (1 - p1) / n1 + p2 * (1 - p2) / n2)
  or <- (a * d_) / (b * c_); se_or <- sqrt(1 / a + 1 / b + 1 / c_ + 1 / d_)
  cc <- chi2(t)
  list(t = t, p1 = p1, p2 = p2, n1 = n1, n2 = n2, a = a, c = c_, dif = dif, dli = dif - 1.96 * se, dls = dif + 1.96 * se,
       or = or, orli = exp(log(or) - 1.96 * se_or), orls = exp(log(or) + 1.96 * se_or), chi = cc,
       p_yates = suppressWarnings(chisq.test(t, correct = TRUE)$p.value),
       p_unilateral = if (p1 > p2) cc$p / 2 else 1 - cc$p / 2,
       phi = (a * d_ - b * c_) / sqrt(n1 * n2 * (a + c_) * (b + d_)))
}
H2 <- h2_tabla(as.character(w$E4_dist_grupo), w$E4_C3_P10_consulta)
t_h2 <- data.frame(grupo = c("15-21 km", "5-10 km"), consulta_Si = c(H2$t[1, 1], H2$t[2, 1]), consulta_No = c(H2$t[1, 2], H2$t[2, 2]),
                   total = c(H2$n1, H2$n2), pct_consulta = round(100 * c(H2$p1, H2$p2), 1))
t_h2_esp <- round(H2$chi$esperadas, 1)
write_csv(t_h2, file.path(SALIDA4, "tablas", "H2_1_tabla_2x2_P10.csv"))
write_csv(cbind(grupo = rownames(t_h2_esp), as.data.frame.matrix(t_h2_esp)), file.path(SALIDA4, "tablas", "H2_2_frecuencias_esperadas.csv"))
resultado("H2", "Principal", "Chi-cuadrado 2x2: grupo de distancia (P03) x consulta a profesionales (P10)",
          "E4_dist_grupo; U_P10_acompanamiento", H2$n1 + H2$n2, "Sin faltantes",
          "Chi-cuadrado de Pearson sin corrección (como Jamovi)",
          sprintf("X2 = %s; gl = 1", fmt(H2$chi$x2, 3)), fmt_p(H2$chi$p),
          sprintf("15-21 km %s %% vs 5-10 km %s %%; diferencia %s puntos; OR = %s; phi = %s",
                  fmt(100 * H2$p1, 1), fmt(100 * H2$p2, 1), fmt(100 * H2$dif, 1), fmt(H2$or, 2), fmt(H2$phi, 3)),
          sprintf("Diferencia %s a %s puntos; OR %s a %s", fmt(100 * H2$dli, 1), fmt(100 * H2$dls, 1), fmt(H2$orli, 2), fmt(H2$orls, 2)),
          sprintf("%s. Esperada mínima %s (supuesto cumplido). Yates p = %s; Fisher p = %s; p unilateral = %s.",
                  ifelse(H2$chi$p < 0.05 & H2$dif > 0, "Apoya H2", "No apoya H2: la diferencia no es estadísticamente significativa"),
                  fmt(H2$chi$min_esp, 1), fmt_p(H2$p_yates), fmt_p(H2$chi$p_fisher), fmt_p(H2$p_unilateral)))
sens_h2 <- list(
  list("Consulta según P11 (general, incluye prof. EF; indeterminados fuera)", w$ACP_general_P11, rep(TRUE, N)),
  list("Consulta según P19 (general, incluye prof. EF; contradicciones fuera)", w$ACP_general_P19, rep(TRUE, N)),
  list("P10 excluyendo a quienes dijeron No y nombraron profesionales en P11", w$E4_C3_P10_consulta, w$E4_rev_P10no_P11 == 0),
  list("P10 en la submuestra 25-50 estricta (121; coincide con «hasta 44 años»)", w$E4_C3_P10_consulta, w$SEL_sens_25_50_estricta == 1),
  list("P10 solo hasta 44 años", w$E4_C3_P10_consulta, w$E4_edad_2 == "Hasta 44 años"),
  list("P10 solo 45 años o más", w$E4_C3_P10_consulta, w$E4_edad_2 == "45 años o más"))
for (s in sens_h2) {
  ok <- s[[3]] & !is.na(s[[2]])
  h <- h2_tabla(as.character(w$E4_dist_grupo[ok]), s[[2]][ok])
  resultado("H2", "Sensibilidad", s[[1]], "", sum(ok), sprintf("%d fuera", N - sum(ok)),
            "Chi-cuadrado de Pearson", sprintf("X2 = %s; gl = 1", fmt(h$chi$x2, 3)), fmt_p(h$chi$p),
            sprintf("15-21 km %s %% (%d/%d) vs 5-10 km %s %% (%d/%d); OR = %s", fmt(100 * h$p1, 1), h$a, h$n1,
                    fmt(100 * h$p2, 1), h$c, h$n2, fmt(h$or, 2)),
            sprintf("Diferencia %s a %s puntos", fmt(100 * h$dli, 1), fmt(100 * h$dls, 1)),
            sprintf("Esperada mínima %s; Fisher p = %s", fmt(h$chi$min_esp, 1), fmt_p(h$chi$p_fisher)))
}
# Complemento descriptivo: P11 por grupo y casos P10 No con profesionales en P11
P11_OPC <- c(kinesiologo = "Kinesiólogo", psicologo = "Psicólogo", nutricionista = "Nutricionista", psiquiatra = "Psiquiatra",
             medico = "Médico", prof_ef = "Profesor de EF", otros = "Otros")
t_p11 <- do.call(rbind, lapply(names(P11_OPC), function(k) {
  x <- w[[paste0("P11_", k)]]
  data.frame(profesional = P11_OPC[[k]],
             `5-10 km n` = sum(x[w$E4_dist_grupo == "5-10 km"] == 1, na.rm = TRUE),
             `5-10 km % del grupo` = pct(sum(x[w$E4_dist_grupo == "5-10 km"] == 1, na.rm = TRUE), H2$n2),
             `15-21 km n` = sum(x[w$E4_dist_grupo == "15-21 km"] == 1, na.rm = TRUE),
             `15-21 km % del grupo` = pct(sum(x[w$E4_dist_grupo == "15-21 km"] == 1, na.rm = TRUE), H2$n1), check.names = FALSE)
}))
write_csv(t_p11, file.path(SALIDA4, "tablas", "H2_3_P11_por_grupo_descriptivo.csv"))
casos_p10 <- w[w$E4_rev_P10no_P11 == 1, c("ID", "E4_dist_grupo", "U_P10_acompanamiento", "P11_prof_acomp", "ACP_estado_P11")]
write_csv(casos_p10, file.path(SALIDA4, "tablas", "H2_4_P10_No_con_profesionales_P11.csv"))

# =============================================================================
# 9. H3. Entre quienes indican algún propósito, la mayoría consulta solo para rehabilitación
# =============================================================================
h3_test <- function(clase, etiqueta, tipo, sub = rep(TRUE, length(clase)), nota = "") {
  cl <- clase[sub]
  sr <- sum(cl == "Solo rehabilitación"); sp <- sum(cl == "Solo prevención"); am <- sum(cl == "Ambas")
  den <- sr + sp + am; b <- binom1(sr, den)
  resultado("H3", tipo, etiqueta, "P13 (grilla) por participante", den,
            sprintf("Fuera del denominador: %d sin propósito clasificable. %s", length(cl) - den, nota),
            "Binomial unilateral contra 0,50", sprintf("solo rehabilitación %d de %d", sr, den), fmt_p(b$p1),
            sprintf("%s %% solo rehabilitación (solo prevención %d; ambas %d)", fmt(100 * b$prop, 1), sp, am),
            sprintf("%s %% a %s %%", fmt(100 * b$li, 1), fmt(100 * b$ls, 1)),
            ifelse(b$p1 < 0.05, "Apoya H3", "No apoya H3: «solo rehabilitación» no supera el 50 %"))
  data.frame(analisis = etiqueta, solo_prevencion = sp, solo_rehabilitacion = sr, ambas = am, denominador = den,
             pct_solo_rehab = round(100 * sr / den, 1), pct_solo_prev = round(100 * sp / den, 1), pct_ambas = round(100 * am / den, 1))
}
n_ninguno13 <- sum(w$E4_P13_clase_general == "Ninguna: marcó solo la fila «Ninguno» (ambigua)")
regla("E4_P13_clase_general", "Fila «Ninguno» de P13 marcada (sin otros profesionales) -> «Ninguna», fuera del denominador de H3; se informa aparte",
      "Decisión confirmada por el equipo el 07/12/2026.",
      d$ID %in% w$ID[w$E4_P13_clase_general == "Ninguna: marcó solo la fila «Ninguno» (ambigua)"], "Decisión del equipo (confirmada 07/12/2026)")
t_h3 <- rbind(
  h3_test(w$E4_P13_clase_general, "Principal: profesionales de la salud + profesor de EF", "Principal",
          nota = sprintf("Fila «Ninguno» (decisión del equipo 07/12): %d, informada aparte.", n_ninguno13)),
  h3_test(w$E4_P13_clase_salud, "Solo profesionales de la salud (sin profesor de EF)", "Sensibilidad"))
# Sensibilidad: contar la fila «Otro» como profesional y resolver la contradicción con «Ninguno» por los profesionales
LIS_OT <- c("kinesiologo", "psicologo", "nutricionista", "psiquiatria", "medico", "prof_ef", "otro")
pv_o <- rowSums(w[paste0("P13_", LIS_OT, "_prev")], na.rm = TRUE) > 0
rh_o <- rowSums(w[paste0("P13_", LIS_OT, "_rehab")], na.rm = TRUE) > 0
clase_otro <- dplyr::case_when(pv_o & rh_o ~ "Ambas", pv_o ~ "Solo prevención", rh_o ~ "Solo rehabilitación", TRUE ~ "Ninguna")
t_h3 <- rbind(t_h3, h3_test(clase_otro, "Incluye la fila «Otro» como profesional y resuelve «Ninguno + profesionales»", "Sensibilidad"))
t_h3 <- rbind(t_h3, h3_test(w$E4_P13_clase_general, "Complemento: solo quienes respondieron Sí en P14 (lesión)", "Complementario",
                            sub = es(w$U_P14_lesion, "Sí"), nota = sprintf("P14 «Sí, No»: %d (fuera).", sum(w$U_P14_lesion == "Sí, No", na.rm = TRUE))))
t_h3 <- rbind(t_h3, h3_test(w$E4_P13_clase_general, "Complemento: quienes respondieron No en P14", "Complementario",
                            sub = es(w$U_P14_lesion, "No"), nota = "Rehabilitación sin lesión declarada: ver INC_rehab_sin_lesion."))
write_csv(t_h3, file.path(SALIDA4, "tablas", "H3_1_proposito_resumen.csv"))
t_h3_p14 <- tabla_cruzada(factor(w$U_P14_lesion, levels = c("Sí", "No", "Sí, No")), factor(w$E4_P13_clase_general, levels = ORD13), "P14", "clase_P13")
write_csv(t_h3_p14, file.path(SALIDA4, "tablas", "H3_2_P13_por_P14.csv"))
amb13 <- w[!(w$E4_P13_clase_general %in% c("Solo prevención", "Solo rehabilitación", "Ambas")) |
             w$INC_rehab_sin_lesion %in% 1, c("ID", "E4_P13_clase_general", "PYR_estado_P13", "P13_ninguno", "P13_otro", "U_P14_lesion", "INC_rehab_sin_lesion")]
write_csv(amb13, file.path(SALIDA4, "tablas", "H3_3_casos_ambiguos_o_sin_proposito.csv"), na = "")

# =============================================================================
# 10. H4. La mayoría menciona al running team o al entrenador como fuente, por tema
# =============================================================================
h4 <- list()
# P18: coach o running team, entre quienes respondieron P18
x18 <- w$FUE_P18_rt_o_coach; h4$P18 <- binom1(sum(x18, na.rm = TRUE), sum(!is.na(x18)))
# P21: entrenador, entre P20 = Sí con P21 respondida
x21 <- w$FUE_P21_entrenador; h4$P21 <- binom1(sum(x21, na.rm = TRUE), sum(!is.na(x21)))
# P26: entrenador/a o compañeros del running team, entre quienes respondieron P26 (indeterminado fuera)
x26 <- w$FUE_P26_rt_o_entrenador; ind26 <- sum(!is.na(w$FUE_P26_cat) & is.na(x26))
h4$P26 <- binom1(sum(x26, na.rm = TRUE), sum(!is.na(x26)))
TEMAS <- c(P18 = "P18 Prevención de lesiones: coach o running team", P21 = "P21 Salud mental: entrenador",
           P26 = "P26 Suplementos: entrenador/a o compañeros del running team")
notas4 <- c(P18 = sprintf("%d sin respuesta en P18 fuera. Referencia de la Devolución: 121 de 196.", N - sum(!is.na(x18))),
            P21 = sprintf("Denominador: P20 = Sí y P21 respondida. Fuera: %d con P20 = No (%d de ellas respondieron P21) y %d con P20 = Sí sin P21.",
                          sum(es(w$U_P20_salud_mental, "No")), sum(w$E4_rev_P20no_P21), sum(es(w$U_P20_salud_mental, "Sí") & is.na(w$P21_con_quien))),
            P26 = sprintf("%d sin respuesta en P26 fuera; %d indeterminada («MEDICO, PROFESOR») fuera del denominador.", N - sum(!is.na(w$FUE_P26_cat)), ind26))
p_holm <- p.adjust(sapply(h4, `[[`, "p1"), method = "holm")
for (k in names(h4)) {
  b <- h4[[k]]
  resultado("H4", "Principal", TEMAS[[k]], k, b$n, notas4[[k]], "Binomial unilateral contra 0,50",
            sprintf("%d de %d", b$x, b$n), fmt_p(b$p1), sprintf("%s %% (Holm p = %s)", fmt(100 * b$prop, 1), fmt_p(p_holm[[k]])),
            sprintf("%s %% a %s %%", fmt(100 * b$li, 1), fmt(100 * b$ls, 1)),
            ifelse(b$p1 < 0.05, "Apoya la mayoría en este tema", "No apoya la mayoría en este tema"))
}
n_apoyan <- sum(sapply(h4, function(b) b$p1 < 0.05))
# Criterio confirmado por el equipo (07/12/2026): H4 se apoya solo si los tres temas superan el 50 %.
resultado("H4", "Principal", "Conjunto de los tres temas (criterio del equipo: apoyada solo si lo está en los tres)",
          "P18; P21; P26", NA, "", "Regla de decisión sobre las tres binomiales", sprintf("%d de 3 temas", n_apoyan), "",
          "", "", ifelse(n_apoyan == 3, "H4 apoyada", sprintf("H4 no apoyada: solo %d de 3 temas superan el 50 %%", n_apoyan)))
regla("H4", "H4 se declara apoyada solo si los tres temas (P18, P21, P26) superan el 50 % (binomial unilateral, p < 0,05)",
      "Decisión confirmada por el equipo el 07/12/2026 (antes: mayoría de los temas, según la Devolución).",
      rep(FALSE, nrow(d)), "Decisión del equipo (confirmada 07/12/2026)")
# Sensibilidades
comp_p18 <- str_detect(str_to_lower(coalesce(w$P18_texto_libre, "")), "compa")
x18s <- ifelse(!is.na(x18) & comp_p18, 1, x18); b <- binom1(sum(x18s, na.rm = TRUE), sum(!is.na(x18s)))
resultado("H4", "Sensibilidad", "P18 contando «compañeros» escrito en texto libre como running team", "P18", b$n,
          sprintf("%d textos con «compañeros»; %d ya contaban por la lista", sum(comp_p18), sum(comp_p18 & x18 %in% 1)),
          "Binomial unilateral contra 0,50", sprintf("%d de %d", b$x, b$n), fmt_p(b$p1), sprintf("%s %%", fmt(100 * b$prop, 1)),
          sprintf("%s %% a %s %%", fmt(100 * b$li, 1), fmt(100 * b$ls, 1)), "")
x21s <- ifelse(!is.na(w$P21_con_quien), as.numeric(es(w$P21_entrenador, 1)), NA); b <- binom1(sum(x21s, na.rm = TRUE), sum(!is.na(x21s)))
resultado("H4", "Sensibilidad", "P21 entre todas las que respondieron P21 (incluye P20 = No)", "P21", b$n, "",
          "Binomial unilateral contra 0,50", sprintf("%d de %d", b$x, b$n), fmt_p(b$p1), sprintf("%s %%", fmt(100 * b$prop, 1)),
          sprintf("%s %% a %s %%", fmt(100 * b$li, 1), fmt(100 * b$ls, 1)), "")
x21c <- ifelse(!is.na(x21), as.numeric(x21 == 1 | w$FUE_P21_coach_mental %in% 1), NA); b <- binom1(sum(x21c, na.rm = TRUE), sum(!is.na(x21c)))
resultado("H4", "Sensibilidad", "P21 contando también «coach mental/mentoría» (no es el entrenador)", "P21", b$n, "",
          "Binomial unilateral contra 0,50", sprintf("%d de %d", b$x, b$n), fmt_p(b$p1), sprintf("%s %%", fmt(100 * b$prop, 1)),
          sprintf("%s %% a %s %%", fmt(100 * b$li, 1), fmt(100 * b$ls, 1)), "")
for (v in c(1, 0)) {
  x26s <- ifelse(!is.na(w$FUE_P26_cat) & is.na(x26), v, x26); b <- binom1(sum(x26s, na.rm = TRUE), sum(!is.na(x26s)))
  resultado("H4", "Sensibilidad", sprintf("P26 contando la respuesta indeterminada como %s", ifelse(v == 1, "entrenador", "no entrenador")),
            "P26", b$n, "", "Binomial unilateral contra 0,50", sprintf("%d de %d", b$x, b$n), fmt_p(b$p1),
            sprintf("%s %%", fmt(100 * b$prop, 1)), sprintf("%s %% a %s %%", fmt(100 * b$li, 1), fmt(100 * b$ls, 1)), "")
}
t_h4 <- data.frame(tema = unname(TEMAS), menciona = sapply(h4, `[[`, "x"), denominador = sapply(h4, `[[`, "n"),
                   porcentaje = round(100 * sapply(h4, `[[`, "prop"), 1), IC95_inf = round(100 * sapply(h4, `[[`, "li"), 1),
                   IC95_sup = round(100 * sapply(h4, `[[`, "ls"), 1), p_unilateral = sapply(h4, function(b) fmt_p(b$p1)),
                   p_Holm = fmt_p(p_holm), apoya_mayoria = ifelse(sapply(h4, `[[`, "p1") < 0.05, "Sí", "No"), nota = unname(notas4))
write_csv(t_h4, file.path(SALIDA4, "tablas", "H4_1_resumen_por_tema.csv"))
g24d <- t_h4; g24d$tema <- str_wrap(g24d$tema, 28); g24d$tema <- factor(g24d$tema, levels = rev(g24d$tema))
g <- ggplot(g24d, aes(porcentaje, tema)) +
  geom_vline(xintercept = 50, linetype = "dashed", color = TEXTO2) +
  geom_errorbarh(aes(xmin = IC95_inf, xmax = IC95_sup), height = 0.15, color = AZUL, linewidth = 0.8) +
  geom_point(size = 3.5, color = AZUL) +
  geom_text(aes(label = sprintf("%d de %d (%s %%)", menciona, denominador, fmt(porcentaje, 1))), vjust = -1.2, size = 3.2) +
  scale_x_continuous(limits = c(0, 100), labels = function(x) paste0(x, " %")) +
  labs(title = "H4. Participantes que mencionan al running team o al entrenador, por tema",
       subtitle = "Proporción con IC 95 % (Clopper-Pearson). Línea punteada: 50 %. Cada participante se cuenta una vez",
       x = NULL, y = NULL,
       caption = sprintf("Temas que superan el 50 %% (binomial unilateral, p < 0,05): %d de 3. Criterio del equipo: H4 se apoya solo si lo hacen los tres. Los tres temas no representan todas las recomendaciones de autocuidado.", n_apoyan)) +
  tema
guardar4(g, "24_H4_fuentes_por_tema", alto = 3.6)

RESDF <- do.call(rbind, RES)
write_csv(RESDF, file.path(SALIDA4, "tablas", "R0_resultados_H1_H4.csv"), na = "")
REG4DF <- do.call(rbind, REG4)
write_csv(REG4DF, file.path(SALIDA4, "tablas", "B0_reglas_puntaje_y_registros_afectados.csv"), na = "")
print(RESDF[, c("hipotesis", "tipo", "analisis", "n_efectivo", "estadistico", "valor_p", "efecto", "IC95")])

# =============================================================================
# 11. BASE ANALÍTICA PARA JAMOVI
# =============================================================================
# Una fila por participante (205), sin datos identificatorios. Celdas vacías = faltante.
jam <- data.frame(
  ID = w$ID,
  edad_rango = as.character(w$E4_edad_rango),
  edad_2grupos = as.character(w$E4_edad_2),
  distancia_P03 = as.character(w$E4_dist_P03),
  distancia_P03_ord = w$DIST_P03_ord,
  distancia_grupo = as.character(w$E4_dist_grupo),
  sens_25_50_estricta = w$SEL_sens_25_50_estricta,
  sens_25_50_amplia = w$SEL_sens_25_50_amplia,
  C1_P02_planifica = w$E4_C1_P02_planifica, C2_apto_fisico = w$E4_C2_apto_fisico,
  C3_P10_consulta = w$E4_C3_P10_consulta, C4_P17_medidas = w$E4_C4_P17_medidas,
  C5_P18_fuente_prof = w$E4_C5_P18_fuente_prof, C6_P21_psicologo = w$E4_C6_P21_psicologo,
  C7_P24_hidratacion = w$E4_C7_P24_hidratacion, C8_P24_alimentacion = w$E4_C8_P24_alimentacion,
  C9_P26_prof = w$E4_C9_P26_prof,
  autocuidado_0a9 = w$E4_AUT9_puntaje,
  autocuidado_nivel = as.character(w$E4_AUT9_nivel),
  autocuidado_0a8_sin_P10 = w$E4_AUT8_sin_P10,
  autocuidado_0a8_sin_P26 = w$E4_AUT8_sin_P26,
  autocuidado_0a9_estricto = w$E4_AUT9_estricto,
  indice_previo_0a6 = w$AUT_indice_exploratorio,
  P10_consulta = w$U_P10_acompanamiento,
  P11_consulta_general = w$ACP_general_P11,
  P19_consulta_general = w$ACP_general_P19,
  rev_P10no_con_P11 = w$E4_rev_P10no_P11,
  P13_proposito = w$E4_P13_clase_general,
  P13_proposito_solo_salud = w$E4_P13_clase_salud,
  H3_solo_rehab = ifelse(w$E4_P13_clase_general %in% c("Solo prevención", "Solo rehabilitación", "Ambas"),
                         ifelse(w$E4_P13_clase_general == "Solo rehabilitación", "Solo rehabilitación", "Otro propósito"), NA),
  P14_lesion = w$U_P14_lesion,
  H4_P18_coach_o_RT = ifelse(is.na(w$FUE_P18_rt_o_coach), NA, ifelse(w$FUE_P18_rt_o_coach == 1, "Menciona", "No menciona")),
  H4_P21_entrenador = ifelse(is.na(w$FUE_P21_entrenador), NA, ifelse(w$FUE_P21_entrenador == 1, "Menciona", "No menciona")),
  H4_P26_entrenador_o_RT = ifelse(is.na(w$FUE_P26_rt_o_entrenador), NA, ifelse(w$FUE_P26_rt_o_entrenador == 1, "Menciona", "No menciona")),
  stringsAsFactors = FALSE)
write_csv(jam, file.path(SALIDA4, "datos", "base_analitica_jamovi.csv"), na = "")
dic_jam <- data.frame(variable = names(jam), descripcion = c(
  "Identificador del registro (fila del Excel original). No identifica a la persona.",
  "Rango de edad (V3)", "Hasta 44 años / 45 años o más", "Distancia competitiva habitual P03",
  "P03 ordenada: 1 = 5 km, 2 = 10 km, 3 = 15 km, 4 = 21 km", "P03 en dos grupos: 5-10 km / 15-21 km",
  "1 = dentro de la submuestra 25-50 estricta (121)", "1 = dentro de la submuestra 25-50 amplia (180)",
  "Conducta 1 (0/1)", "Conducta 2 (0/1)", "Conducta 3 (0/1)", "Conducta 4 (0/1; vacío = P16 Sí y P17 vacía)",
  "Conducta 5 (0/1)", "Conducta 6 (0/1)", "Conducta 7 (0/1)", "Conducta 8 (0/1)", "Conducta 9 (0/1)",
  "Puntaje de autocuidado 0-9 (principal, H1)", "Nivel: Bajo (0-5) / Medio (6-7) / Alto (8-9)",
  "Sensibilidad: puntaje sin la conducta 3 (P10)", "Sensibilidad: puntaje sin la conducta 9 (P26)",
  "Sensibilidad: omisiones en preguntas aplicables = faltante", "Índice previo 0-6 de codigo.R (antecedente)",
  "P10 Sí/No (H2, principal)", "Consulta según P11 (1/0; vacío = indeterminado)", "Consulta según P19 (1/0; vacío = sin dato o contradicción)",
  "1 = respondió No en P10 y nombró profesionales en P11", "Clasificación de P13 por participante (salud + prof. EF)",
  "Clasificación de P13 solo con profesionales de la salud", "H3: «Solo rehabilitación» vs «Otro propósito»; vacío = sin propósito clasificable",
  "P14 lesión (Sí / No / «Sí, No»)", "H4 P18: menciona coach o running team (vacío = no respondió P18)",
  "H4 P21: menciona entrenador (vacío = P20 No o P21 vacía)", "H4 P26: entrenador/a o compañeros del RT (vacío = sin respuesta o indeterminada)"))
write_csv(dic_jam, file.path(SALIDA4, "datos", "diccionario_base_jamovi.csv"))
# Base completa con las columnas nuevas (815 filas), por si se necesita rastrear
write_csv(d[, c("ID", "SEL_muestra_analitica", C9N, "E4_AUT9_puntaje", "E4_AUT9_n_componentes", "E4_AUT9_nivel",
                "E4_AUT8_sin_P10", "E4_AUT9_estricto", grep("^E4_rev_", names(d), value = TRUE))],
          file.path(SALIDA4, "datos", "columnas_nuevas_E4_815.csv"), na = "")

# =============================================================================
# 12. EXCEL DE RESULTADOS
# =============================================================================
hojas <- list(
  LEEME = data.frame(Nota = c(
    "Etapa 4: contrastes H1 a H4 (exploratorios provisionales). Generado por Contrastes_H1_H4.R.",
    sprintf("Muestra principal: %d participantes (V3 desde el 19/06/2026, filtros de ingreso, sección completa, 25-60 años).", N),
    sprintf("Puntaje 0-9: %d válidos; Bajo %d, Medio %d, Alto %d. La Devolución informó 35/77/93 con un cálculo que no aplicaba sus propias reglas (ver B1 y B2).",
            n_validos, niv[[1]], niv[[2]], niv[[3]]),
    "Las asociaciones son relaciones, no causas: estudio transversal y muestra no aleatoria.",
    "El puntaje es un indicador del estudio, no una escala validada. Confirmado por el equipo (05/12): 9 conductas, profesor de EF, cortes, edad 25-60, redacciones de H2-H4 y omisiones = 0. Confirmado el 07/12: fila «Ninguno» de P13 fuera del denominador de H3; H4 apoyada solo si lo está en los tres temas.")),
  Resultados = RESDF, Auditoria = AUDDF, Comparacion_ID = comp_id,
  Reglas_puntaje = REG4DF, Niveles_conciliacion = conc_niv, Conciliacion_casos = conc, Componentes = comp_tab,
  Distribucion_puntaje = dist_punt, Indicadores = resumen_punt,
  H1_nivel_distancia = t_h1, H1_nivel_grupo = t_h1g, H1_esperadas = esp, H1_por_edad = t_h1_edad, H1_puntaje_dist = t_h1_med,
  H1_componentes = t_h1_comp, H2_tabla = t_h2, H2_P11 = t_p11, H2_P10no_P11 = casos_p10,
  H3_resumen = t_h3, H3_P13_P14 = t_h3_p14, H3_por_profesional = t_p13_prof, H3_casos_ambiguos = amb13,
  H4_resumen = t_h4, P13_clases = t_p13, P18_fuentes = t_p18, P21 = t_p21, P26 = t_p26,
  Distancia = t_dist, Edad_distancia = t_edad_dist, P10_distancia = t_p10_4, Inventario_graficos = inventario,
  Diccionario_Jamovi = dic_jam)
writexl::write_xlsx(hojas, file.path(SALIDA4, "Resultados_H1_H4.xlsx"))
cat("Listo. Salidas en ", normalizePath(SALIDA4), "\n", sep = "")
cat(sprintf("H1 rho = %s (p = %s) | H2 p = %s | H3 %s %% (p = %s) | H4 temas que apoyan: %d de 3\n",
            fmt(h1$r, 3), fmt_p(h1$p2), fmt_p(H2$chi$p), fmt(t_h3$pct_solo_rehab[1], 1),
            RESDF$valor_p[RESDF$hipotesis == "H3" & RESDF$tipo == "Principal"], n_apoyan))
