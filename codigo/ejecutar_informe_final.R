# =============================================================================
# ejecutar_informe_final.R
# Reproduce todas las cifras, tablas y gráficos del informe final a partir de
# la base publicada de las 205 participantes.
#
# USO (desde la carpeta raíz del repositorio):
#   Rscript codigo/ejecutar_informe_final.R
# o en RStudio, con el directorio de trabajo en la raíz del repositorio:
#   source("codigo/ejecutar_informe_final.R", encoding = "UTF-8")
#
# Entrada:  datos/Encuesta (respuestas) (1).xlsx  (205 participantes, una hoja)
#           Se puede usar otra ruta con la variable de entorno RUTA_ENCUESTA.
# Salidas:  salidas/ (o la carpeta de la variable de entorno SALIDA)
#             tablas/*.csv, tablas/valores_informe.csv, graficos/*.png,
#             Resultados_H1_H4.xlsx y log_preparacion.txt
# Paquetes: readxl, dplyr, tidyr, stringr, ggplot2, writexl, readr.
# Probado con R 4.3.3 (Linux, locale UTF-8).
# =============================================================================

if (!interactive()) pdf(NULL)

# R necesita un locale UTF-8: el código compara textos con tildes y eñes.
if (!isTRUE(l10n_info()[["UTF-8"]])) {
  ok_loc <- suppressWarnings(Sys.setlocale("LC_ALL", "C.UTF-8")) != "" ||
    suppressWarnings(Sys.setlocale("LC_ALL", "en_US.UTF-8")) != "" ||
    suppressWarnings(Sys.setlocale("LC_ALL", "Spanish_Argentina.utf8")) != ""
  if (!ok_loc || !isTRUE(l10n_info()[["UTF-8"]])) stop("La sesión de R no usa UTF-8. Usar R >= 4.2 o configurar un locale UTF-8.")
}

paquetes <- c("readxl", "dplyr", "tidyr", "stringr", "ggplot2", "writexl", "readr")
faltan <- paquetes[!paquetes %in% rownames(installed.packages())]
if (length(faltan) > 0) stop("Faltan paquetes: ", paste(faltan, collapse = ", "),
                             ". Instalarlos antes con install.packages().")

RUTA_ENCUESTA <- Sys.getenv("RUTA_ENCUESTA", file.path("datos", "Encuesta (respuestas) (1).xlsx"))
SALIDA        <- Sys.getenv("SALIDA", "salidas")
dir.create(SALIDA, showWarnings = FALSE, recursive = TRUE)

# 1. Base de trabajo. Su salida por consola va a un log.
log_prep <- capture.output(source(file.path("codigo", "01_preparacion_base.R"), encoding = "UTF-8"))
writeLines(log_prep, file.path(SALIDA, "log_preparacion.txt"), useBytes = TRUE)
cat("Base de trabajo: ", nrow(d), " registros x ", ncol(d), " columnas. Controles: ",
    paste(names(table(QCDF$resultado)), table(QCDF$resultado), collapse = ", "), "\n", sep = "")
if (any(QCDF$resultado == "REVISAR")) {
  print(QCDF[QCDF$resultado == "REVISAR", ])
  stop("Algún control de calidad de la preparación falló: revisar antes de analizar.")
}

# 2. Puntaje de autocuidado y variables derivadas (205 participantes)
source(file.path("codigo", "02_puntaje_autocuidado.R"), encoding = "UTF-8")

# 3. EDA y contrastes H1-H4
source(file.path("codigo", "03_contrastes_informe_final.R"), encoding = "UTF-8")
