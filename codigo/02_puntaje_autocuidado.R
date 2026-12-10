# =============================================================================
# 02_puntaje_autocuidado.R
# Puntaje de autocuidado (0 a 9) y variables derivadas que usan los contrastes.
#
# Parte de la base `d` que arma 01_preparacion_base.R. Crea variables nuevas con
# prefijo E4_ (no modifica respuestas originales) y deja en `w` las 205
# participantes de la muestra analítica.
#
# Decisiones del equipo que se respetan: 9 conductas; profesor de EF como
# profesional; omisiones en P18/P21/P26 = 0 (la versión estricta las deja como NA,
# solo como sensibilidad); cortes 0-5 / 6-7 / 8-9 (solo descriptivos); edad 25-60;
# la fila «Ninguno» de P13 queda fuera del denominador de H3.
# =============================================================================

M <- d$SEL_muestra_analitica %in% 1       # muestra analítica (205)
stopifnot(sum(M) == 205)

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
# es() y alguno_1() vienen de 01_preparacion_base.R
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
cat("Puntaje 0-9: válidos ", sum(!is.na(w$E4_AUT9_puntaje)), "; niveles ",
    paste(names(table(w$E4_AUT9_nivel)), table(w$E4_AUT9_nivel), collapse = ", "), "\n", sep = "")

# =============================================================================
# VARIABLES DERIVADAS PARA LOS CONTRASTES (sobre las 205 participantes)
# =============================================================================
NIVELES9 <- c("Bajo (0-5)", "Medio (6-7)", "Alto (8-9)")
w$E4_dist_P03 <- factor(paste(w$DIST_P03_km, "km"), levels = c("5 km", "10 km", "15 km", "21 km"))
w$E4_dist_grupo <- factor(ifelse(w$DIST_P03_km %in% c(5, 10), "5-10 km", "15-21 km"), levels = c("5-10 km", "15-21 km"))
w$E4_edad_rango <- factor(w$U_edad, levels = c("25 a 34 años", "35 a 44 años", "45 a 54 años", "55 a 60 años"))
w$E4_edad_2 <- factor(ifelse(w$EDAD_45_o_mas == 1, "45 años o más", "Hasta 44 años"), levels = c("Hasta 44 años", "45 años o más"))
w$E4_AUT9_nivel <- factor(w$E4_AUT9_nivel, levels = NIVELES9)
# Sensibilidad del puntaje sin P26 (0-8)
w$E4_AUT8_sin_P26 <- rowSums(w[setdiff(C9N, "E4_C9_P26_prof")])

# P13: propósito declarado por participante (base de H3) -------------------------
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
ORD13 <- c("Solo prevención", "Solo rehabilitación", "Ambas", "Ninguna: marcó solo la fila «Ninguno» (ambigua)",
           "Ninguna: solo profesionales fuera del alcance", "Indeterminada: solo la fila «Otro»",
           "Indeterminada: «Ninguno» junto con profesionales", "Sin respuesta (grilla vacía)")
stopifnot(!any(w$E4_P13_clase_general == "Revisar"))
