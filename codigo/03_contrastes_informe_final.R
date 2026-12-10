# =============================================================================
# 03_contrastes_informe_final.R
# EDA y contrastes de hipótesis H1 a H4 del informe final.
#
# Parte de `w` (205 participantes) que dejan 01_preparacion_base.R y
# 02_puntaje_autocuidado.R. Produce las tablas, los gráficos y el archivo de
# valores (valores_informe.csv) con las cifras que se citan en el informe.
#
# Contrastes (todos unilaterales, alfa = 0,05, sin ajuste por comparaciones múltiples):
#   H1  correlación de Spearman (4 distancias, puntaje 0-9)
#   H2  prueba Z de dos proporciones independientes (15-21 km vs 5-10 km)
#   H3  prueba exacta de McNemar (binomial sobre los pares discordantes)
#   H4  tres binomiales exactas contra 0,50 (P18, P21, P26) + regla de los tres temas
# =============================================================================

options(warn = 1, width = 200, scipen = 6)
suppressPackageStartupMessages({
  library(dplyr); library(tidyr); library(stringr); library(ggplot2); library(writexl); library(readr)
})

# ---- RUTAS DE SALIDA ---------------------------------------------------------
if (!exists("SALIDA")) SALIDA <- "salidas"
GRAFICOS <- file.path(SALIDA, "graficos")
for (sub in c("tablas", "graficos")) dir.create(file.path(SALIDA, sub), showWarnings = FALSE, recursive = TRUE)
SALIDA <- normalizePath(SALIDA); GRAFICOS <- normalizePath(GRAFICOS)
ALFA <- 0.05
# Semilla de la prueba de permutación de H1 (único paso aleatorio del análisis).
# Reproduce el estado del generador con el que se calculó la cifra del informe final
# (p por permutación = 0,0010): set.seed(2026) seguido de dos extracciones, que en el
# código anterior consumía un gráfico con dispersión aleatoria antes de este análisis.
# Con otra semilla el p por permutación varía levemente (por ejemplo 0,0012), lo que es
# esperable en una simulación de 20.000 permutaciones; no cambia ninguna otra cifra.
set.seed(2026); invisible(runif(2))

# 3. FUNCIONES DE APOYO
# =============================================================================
fmt  <- function(x, k = 1) formatC(x, format = "f", digits = k, decimal.mark = ",", big.mark = ".")
fmtp <- function(p) ifelse(p < 0.001, "< 0,001",                      # presentación; el valor numérico se conserva aparte
                     ifelse(p >= 1, "1",
                     ifelse(p > 0.999, "> 0,999", formatC(p, format = "f", digits = 3, decimal.mark = ","))))
pc   <- function(a, b, k = 1) paste0(fmt(100 * a / b, k), " %")
VAL <- list()                                   # valores que usa el informe (clave -> valor)
val <- function(clave, valor) { VAL[[clave]] <<- as.character(valor); invisible(valor) }
TAB <- list()
guardar_tabla <- function(df, nombre) {
  write_csv(df, file.path(SALIDA, "tablas", paste0(nombre, ".csv")), na = "")
  TAB[[nombre]] <<- df
  invisible(df)
}
AZUL <- "#257de0"; NARANJA <- "#f47230"; GRIS <- "#9c9c9c"; TXT <- "#191919"; TXT2 <- "#666666"
NIV_COL <- c("Bajo (0-5)" = "#b6d5f8", "Medio (6-7)" = "#519ced", "Alto (8-9)" = "#1757ac")
tema <- theme_minimal(base_size = 11) +
  theme(panel.grid.minor = element_blank(), panel.grid.major.y = element_line(color = "#e6e6e6", linewidth = 0.3),
        panel.grid.major.x = element_blank(), axis.text = element_text(color = TXT2), plot.title = element_text(face = "bold", color = TXT, size = 12),
        plot.subtitle = element_text(color = TXT2, size = 10), plot.caption = element_text(color = TXT2, size = 8, hjust = 0),
        legend.position = "top", legend.title = element_blank(), plot.title.position = "plot", plot.caption.position = "plot")
guardar_graf <- function(g, nombre, alto = 4.2, ancho = 7.5) {
  if (!is.null(g$labels$caption)) g$labels$caption <- str_wrap(g$labels$caption, 125)
  ggsave(file.path(GRAFICOS, paste0(nombre, ".png")), g, width = ancho, height = alto, dpi = 200, bg = "white")
}

# Etiquetas y niveles
w$dist4 <- w$E4_dist_P03                         # 5 km < 10 km < 15 km < 21 km
w$dist2 <- factor(as.character(w$E4_dist_grupo), levels = c("15-21 km", "5-10 km"))
w$puntaje <- w$E4_AUT9_puntaje
w$nivel <- factor(w$E4_AUT9_nivel, levels = names(NIV_COL))

# =============================================================================
# 4. MUESTRA Y VARIABLES COMUNES
# =============================================================================
N <- nrow(w); val("N", N)
t_dist <- w %>% count(distancia = dist4) %>% mutate(pct = pc(n, N))
edad45 <- tapply(w$EDAD_45_o_mas, w$dist4, sum)
t_dist$mayores_45_n <- as.integer(edad45[as.character(t_dist$distancia)])
t_dist$mayores_45_pct <- pc(t_dist$mayores_45_n, t_dist$n, 0)
t_dist <- bind_rows(mutate(t_dist, distancia = as.character(distancia)),
                    data.frame(distancia = "Total", n = N, pct = "100,0 %", mayores_45_n = sum(w$EDAD_45_o_mas), mayores_45_pct = pc(sum(w$EDAD_45_o_mas), N, 0)))
guardar_tabla(t_dist, "M1_distancia_y_edad45")
for (k in levels(w$dist4)) { val(paste0("n_", gsub(" ", "", k)), sum(w$dist4 == k)) }
t_edad <- as.data.frame.matrix(table(w$dist4, w$E4_edad_rango)); t_edad <- cbind(distancia = rownames(t_edad), t_edad)
guardar_tabla(t_edad, "M2_edad_por_distancia")

g <- w %>% count(dist4, edad = E4_edad_rango) %>% group_by(dist4) %>% mutate(p = n / sum(n), tot = sum(n)) %>% ungroup() %>%
  mutate(dlab = factor(sprintf("%s\n(n = %d)", dist4, tot), levels = unique(sprintf("%s\n(n = %d)", levels(w$dist4), as.integer(table(w$dist4)))))) %>%
  ggplot(aes(dlab, p, fill = edad)) + geom_col(width = 0.65, color = "white", linewidth = 0.6) +
  geom_text(aes(label = ifelse(p >= 0.07, paste0(round(100 * p), " %"), ""), color = edad), position = position_stack(vjust = 0.5), size = 3, show.legend = FALSE) +
  scale_color_manual(values = c(TXT, "white", "white", "white")) +
  scale_fill_manual(values = c("#9dc8f7", "#519ced", "#1b64be", "#0e3d7e")) +
  scale_y_continuous(labels = function(x) paste0(100 * x, " %"), expand = c(0, 0)) +
  labs(title = "Rango de edad según la distancia competitiva habitual (P03)", x = NULL, y = "% dentro de cada distancia",
       caption = paste0("Base: ", N, " participantes. Las mayores de 45 años son más frecuentes en las distancias largas; por eso la edad se examina como posible factor de confusión en H1.")) + tema
guardar_graf(g, "01_edad_por_distancia", alto = 4)

# Puntaje 0-9 y conductas
ok9 <- !is.na(w$puntaje); n9 <- sum(ok9); val("n_puntaje", n9); val("n_puntaje_falta", N - n9)
q9 <- quantile(w$puntaje, c(.25, .5, .75), na.rm = TRUE, type = 7)
val("media9", fmt(mean(w$puntaje, na.rm = TRUE), 2)); val("de9", fmt(sd(w$puntaje, na.rm = TRUE), 2))
val("med9", q9[2]); val("p25_9", q9[1]); val("p75_9", q9[3])
val("min9", min(w$puntaje, na.rm = TRUE)); val("max9", max(w$puntaje, na.rm = TRUE))
t_punt <- as.data.frame(table(puntaje = factor(w$puntaje, levels = 0:9))) %>% rename(n = Freq) %>% mutate(pct = pc(n, n9))
guardar_tabla(t_punt, "M3_distribucion_puntaje")
t_niv <- as.data.frame(table(nivel = w$nivel)) %>% rename(n = Freq) %>% mutate(pct = pc(n, n9))
guardar_tabla(t_niv, "M4_niveles")
for (i in 1:3) { val(paste0("niv", i, "_n"), t_niv$n[i]); val(paste0("niv", i, "_pct"), t_niv$pct[i]) }
val("pct_8o9", pc(sum(w$puntaje >= 8, na.rm = TRUE), n9)); val("pct_6omas", pc(sum(w$puntaje >= 6, na.rm = TRUE), n9))

t_comp <- data.frame(conducta = unname(ETQ9[C9N]),
                     cumplen = sapply(C9N, function(v) sum(w[[v]] == 1, na.rm = TRUE)),
                     denominador = sapply(C9N, function(v) sum(!is.na(w[[v]]))), row.names = NULL) %>%
  mutate(pct = pc(cumplen, denominador), orden = 100 * cumplen / denominador) %>% arrange(desc(orden)) %>% select(-orden)
guardar_tabla(t_comp, "M5_conductas_9")

g <- ggplot(t_punt, aes(as.integer(as.character(puntaje)), n, fill = cut(as.integer(as.character(puntaje)), c(-Inf, 5, 7, Inf), labels = names(NIV_COL)))) +
  geom_col(width = 0.75) + geom_text(aes(label = ifelse(n > 0, n, "")), vjust = -0.4, size = 3, color = TXT2) +
  scale_fill_manual(values = NIV_COL, drop = FALSE) + scale_x_continuous(breaks = 0:9) +
  scale_y_continuous(expand = expansion(mult = c(0, .1))) +
  labs(title = "Distribución del puntaje de autocuidado (0 a 9)", subtitle = sprintf("n = %d; media %s; mediana %s", n9, VAL$media9, VAL$med9),
       x = "Puntaje (cantidad de conductas)", y = "Participantes",
       caption = sprintf("Colores: niveles operativos del estudio (no son puntos de corte clínicos). %d participante sin puntaje (dijo que toma medidas preventivas pero no indicó cuáles).", N - n9)) + tema
guardar_graf(g, "02_puntaje_distribucion", alto = 3.8)

g <- t_comp %>% mutate(conducta = factor(conducta, levels = rev(conducta)), p = cumplen / denominador) %>%
  ggplot(aes(p, conducta)) + geom_col(fill = AZUL, width = 0.6) +
  geom_text(aes(label = sprintf("%s (%d de %d)", pct, cumplen, denominador)), hjust = -0.05, size = 3, color = TXT2) +
  scale_x_continuous(labels = function(x) paste0(100 * x, " %"), limits = c(0, 1.32), breaks = seq(0, 1, .25), expand = c(0, 0)) +
  labs(title = "Conductas que componen el puntaje", x = "% de participantes que cumplen", y = NULL,
       caption = sprintf("Denominador: participantes con dato en esa conducta (%d, salvo P17: %d).", N, sum(!is.na(w$E4_C4_P17_medidas)))) + tema +
  theme(panel.grid.major.x = element_line(color = "#e6e6e6", linewidth = 0.3), panel.grid.major.y = element_blank())
guardar_graf(g, "03_conductas_9", alto = 3.8)

# =============================================================================
# 5. H1: DISTANCIA (4 categorías) Y PUNTAJE 0-9 -- SPEARMAN UNILATERAL
# =============================================================================
h1 <- w[ok9, ]
t_h1 <- h1 %>% group_by(distancia = dist4) %>%
  summarise(n = n(), media = mean(puntaje), de = sd(puntaje), mediana = median(puntaje),
            p25 = quantile(puntaje, .25), p75 = quantile(puntaje, .75), ric = p75 - p25,
            bajo = sum(nivel == "Bajo (0-5)"), medio = sum(nivel == "Medio (6-7)"), alto = sum(nivel == "Alto (8-9)"), .groups = "drop") %>%
  mutate(bajo_pct = pc(bajo, n, 0), medio_pct = pc(medio, n, 0), alto_pct = pc(alto, n, 0))
guardar_tabla(t_h1 %>% mutate(across(c(media, de), ~ round(.x, 2))), "H1_1_puntaje_y_niveles_por_distancia")
for (i in seq_len(nrow(t_h1))) {
  k <- gsub(" ", "", t_h1$distancia[i])
  val(paste0("h1_n_", k), t_h1$n[i]); val(paste0("h1_media_", k), fmt(t_h1$media[i], 2)); val(paste0("h1_med_", k), t_h1$mediana[i])
  val(paste0("h1_alto_", k), t_h1$alto_pct[i])
}
t_h1c <- data.frame(conducta = unname(ETQ9[C9N]), sapply(levels(w$dist4), function(k) {
  x <- w[w$dist4 == k, C9N]; sapply(C9N, function(v) sprintf("%s (%d/%d)", pc(sum(x[[v]] == 1, na.rm = TRUE), sum(!is.na(x[[v]])), 0), sum(x[[v]] == 1, na.rm = TRUE), sum(!is.na(x[[v]]))))
}), check.names = FALSE, row.names = NULL)
guardar_tabla(t_h1c, "H1_2_conductas_por_distancia")
t_h1e <- as.data.frame.matrix(table(h1$dist4, h1$E4_edad_2)); t_h1e <- cbind(distancia = rownames(t_h1e), t_h1e)

# Rangos promedio (ejemplo de empates para el informe)
r_dist <- rank(h1$DIST_P03_ord); r_punt <- rank(h1$puntaje)
t_rangos_d <- data.frame(distancia = levels(w$dist4), n = as.integer(table(h1$dist4)),
                         posiciones = NA, rango_promedio = tapply(r_dist, h1$dist4, mean), row.names = NULL)
ini <- cumsum(c(1, head(t_rangos_d$n, -1))); fin <- cumsum(t_rangos_d$n)
t_rangos_d$posiciones <- paste(ini, "a", fin)
guardar_tabla(t_rangos_d, "H1_3_rangos_promedio_distancia")
t_rangos_p <- data.frame(puntaje = sort(unique(h1$puntaje)), n = as.integer(table(h1$puntaje)),
                         rango_promedio = as.numeric(tapply(r_punt, h1$puntaje, mean)))
guardar_tabla(t_rangos_p, "H1_4_rangos_promedio_puntaje")
for (i in 1:4) val(paste0("rango_d", i), fmt(t_rangos_d$rango_promedio[i], 1))
val("rango_p9", fmt(t_rangos_p$rango_promedio[t_rangos_p$puntaje == 9], 1)); val("n_p9", t_rangos_p$n[t_rangos_p$puntaje == 9])
val("rango_p8", fmt(t_rangos_p$rango_promedio[t_rangos_p$puntaje == 8], 1)); val("n_p8", t_rangos_p$n[t_rangos_p$puntaje == 8])
val("n_valores_puntaje", nrow(t_rangos_p))

spearman_uni <- function(x, y) {
  ok <- !is.na(x) & !is.na(y); x <- x[ok]; y <- y[ok]; n <- length(x)
  r <- cor(rank(x), rank(y))                                  # Pearson sobre rangos promedio = Spearman con empates
  ct <- suppressWarnings(cor.test(x, y, method = "spearman", exact = FALSE, alternative = "greater"))
  tt <- r * sqrt((n - 2) / (1 - r^2))                         # aproximación t que usa cor.test(exact = FALSE)
  se <- sqrt((1 + r^2 / 2) / (n - 3))                         # Bonett y Wright (2000)
  ic <- tanh(atanh(r) + c(-1, 1) * qnorm(0.975) * se)
  li1 <- tanh(atanh(r) - qnorm(0.95) * se)                    # límite inferior unilateral 95 %
  stopifnot(abs(r - unname(ct$estimate)) < 1e-12, abs(ct$p.value - pt(tt, n - 2, lower.tail = FALSE)) < 1e-12)
  list(n = n, r = r, t = tt, gl = n - 2, p1 = ct$p.value, li = ic[1], ls = ic[2], li1 = li1, x = x, y = y)
}
S1 <- spearman_uni(h1$DIST_P03_ord, h1$puntaje)
# Fórmula simplificada sin empates (solo para mostrar que NO debe usarse)
d2 <- (rank(S1$x) - rank(S1$y))^2; r_simpl <- 1 - 6 * sum(d2) / (S1$n * (S1$n^2 - 1))
# Comprobación de la aproximación t con una prueba de permutación (mismo estadístico, sin aproximación)
B <- 20000
perm <- replicate(B, cor(rank(S1$x), sample(rank(S1$y))))
p_perm <- (sum(perm >= S1$r) + 1) / (B + 1)
val("h1_n", S1$n); val("h1_rho", fmt(S1$r, 3)); val("h1_t", fmt(S1$t, 2)); val("h1_gl", S1$gl)
val("h1_p1", fmtp(S1$p1)); val("h1_p1_4d", formatC(S1$p1, format = "f", digits = 4, decimal.mark = ","))
val("h1_li", fmt(S1$li, 3)); val("h1_ls", fmt(S1$ls, 3)); val("h1_li1", fmt(S1$li1, 3))
val("h1_r2_auxiliar", fmt(100 * S1$r^2, 1));                     # cálculo auxiliar: NO se presenta como variabilidad explicada
 val("h1_r_simpl", fmt(r_simpl, 3)); val("h1_p_perm", formatC(p_perm, format = "f", digits = 4, decimal.mark = ","))
val("h1_B", formatC(B, format = "d", big.mark = "."))
val("h1_decision", ifelse(S1$p1 < ALFA, "Se rechaza H₀", "No se rechaza H₀"))
t_emp_d <- table(h1$DIST_P03_ord); t_emp_p <- table(h1$puntaje)
val("h1_pct_empates_max_d", pc(max(t_emp_d), S1$n, 0))

# Complementarios de H1 que se conservan (rho, IC y p unilateral, sin decisión)
SENS <- list(
  list("Hasta 44 años", h1$E4_edad_2 == "Hasta 44 años", "puntaje"),
  list("45 años o más", h1$E4_edad_2 == "45 años o más", "puntaje"),
  list("Puntaje sin P10 (0-8)", rep(TRUE, nrow(h1)), "E4_AUT8_sin_P10"),
  list("Puntaje sin P26 (0-8)", rep(TRUE, nrow(h1)), "E4_AUT8_sin_P26"))
t_h1s <- do.call(rbind, lapply(SENS, function(s) {
  k <- s[[2]]; S <- spearman_uni(h1$DIST_P03_ord[k], h1[[s[[3]]]][k])
  data.frame(analisis = s[[1]], n = S$n, rho = fmt(S$r, 3), IC95 = paste(fmt(S$li, 3), "a", fmt(S$ls, 3)), p_unilateral = fmtp(S$p1),
             rho_num = S$r, IC95_li_num = S$li, IC95_ls_num = S$ls, p_unilateral_num = S$p1)
}))
Sest <- spearman_uni(w$DIST_P03_ord, w$E4_AUT9_estricto)
t_h1s <- rbind(t_h1s, data.frame(analisis = "Omisiones en P18/P21/P26 como faltante", n = Sest$n, rho = fmt(Sest$r, 3),
                                 IC95 = paste(fmt(Sest$li, 3), "a", fmt(Sest$ls, 3)), p_unilateral = fmtp(Sest$p1),
                                 rho_num = Sest$r, IC95_li_num = Sest$li, IC95_ls_num = Sest$ls, p_unilateral_num = Sest$p1))
guardar_tabla(t_h1s, "H1_5_complementarios")
guardar_tabla(t_h1e, "H1_6_edad2_por_distancia")

# Gráficos H1
g <- h1 %>% count(dist4, nivel) %>% group_by(dist4) %>% mutate(p = n / sum(n), tot = sum(n)) %>% ungroup() %>%
  mutate(dlab = factor(sprintf("%s\n(n = %d)", dist4, tot), levels = unique(sprintf("%s\n(n = %d)", t_h1$distancia, t_h1$n)))) %>%
  ggplot(aes(dlab, p, fill = nivel)) + geom_col(width = 0.65, color = "white", linewidth = 0.6) +
  geom_text(aes(label = paste0(round(100 * p), " %"), color = nivel), position = position_stack(vjust = 0.5), size = 3, show.legend = FALSE) +
  scale_color_manual(values = c("Bajo (0-5)" = TXT, "Medio (6-7)" = "white", "Alto (8-9)" = "white")) +
  scale_fill_manual(values = NIV_COL) + scale_y_continuous(labels = function(x) paste0(100 * x, " %"), expand = c(0, 0)) +
  labs(title = "Nivel de autocuidado según la distancia (descriptivo)", x = NULL, y = "% dentro de cada distancia",
       caption = paste0("n = ", n9, ". Los niveles son categorías operativas del estudio; el contraste usa el puntaje 0-9, no los niveles.")) + tema
guardar_graf(g, "05_H1_nivel_por_distancia", alto = 4)

res_h1 <- t_h1 %>% transmute(dist4 = factor(distancia, levels = levels(w$dist4)), media, mediana)
g <- ggplot(h1, aes(dist4, puntaje)) +
  geom_count(aes(size = after_stat(n)), color = AZUL, alpha = 0.35) +
  geom_line(data = res_h1, aes(dist4, media, group = 1), color = NARANJA, linewidth = 0.8) +
  geom_point(data = res_h1, aes(dist4, media), color = NARANJA, size = 2.6) +
  geom_point(data = res_h1, aes(dist4, mediana), shape = 95, size = 12, color = TXT) +
  scale_size_area(max_size = 11, breaks = c(5, 15, 30)) + scale_y_continuous(breaks = 0:9, limits = c(0.5, 9.5)) +
  labs(title = "Puntaje de autocuidado por distancia: ¿la tendencia es creciente?", x = "Distancia competitiva habitual (P03)", y = "Puntaje (0 a 9)",
       size = "Participantes", caption = paste0("Círculos: cantidad de participantes con cada puntaje. Línea naranja: media. Raya negra: mediana. n = ", n9, ".")) +
  tema + theme(legend.position = "right", legend.title = element_text(size = 9, color = TXT2))
guardar_graf(g, "04_H1_puntaje_por_distancia", alto = 4.2)

# =============================================================================
# 6. H2: PRUEBA Z UNILATERAL DE DOS PROPORCIONES INDEPENDIENTES
# =============================================================================
tab2 <- table(grupo = w$dist2, P10 = factor(w$U_P10_acompanamiento, levels = c("Sí", "No")))
x1 <- tab2["15-21 km", "Sí"]; n1 <- sum(tab2["15-21 km", ]); x2 <- tab2["5-10 km", "Sí"]; n2 <- sum(tab2["5-10 km", ])
p1 <- x1 / n1; p2 <- x2 / n2; pbar <- (x1 + x2) / (n1 + n2)
se0 <- sqrt(pbar * (1 - pbar) * (1 / n1 + 1 / n2)); z <- (p1 - p2) / se0; p_z <- pnorm(z, lower.tail = FALSE)
se1 <- sqrt(p1 * (1 - p1) / n1 + p2 * (1 - p2) / n2)
ic2 <- (p1 - p2) + c(-1, 1) * qnorm(0.975) * se1; li2_1 <- (p1 - p2) - qnorm(0.95) * se1
pt2 <- prop.test(c(x1, x2), c(n1, n2), alternative = "greater", correct = FALSE)
chi2 <- suppressWarnings(chisq.test(tab2, correct = FALSE))
stopifnot(abs(pt2$p.value - p_z) < 1e-10, abs(unname(chi2$statistic) - z^2) < 1e-10)
esp <- chi2$expected
t_h2 <- data.frame(grupo = rownames(tab2), consulta_si = as.integer(tab2[, "Sí"]), consulta_no = as.integer(tab2[, "No"]), total = as.integer(rowSums(tab2))) %>%
  mutate(pct_si = pc(consulta_si, total)) %>%
  bind_rows(data.frame(grupo = "Total", consulta_si = sum(tab2[, "Sí"]), consulta_no = sum(tab2[, "No"]), total = sum(tab2), pct_si = pc(sum(tab2[, "Sí"]), sum(tab2)))) %>%
  mutate(proporcion_si_num = consulta_si / total)
guardar_tabla(t_h2, "H2_1_tabla_2x2_P10")
t_h2e <- data.frame(grupo = rownames(esp), esperada_si = round(esp[, "Sí"], 1), esperada_no = round(esp[, "No"], 1), row.names = NULL)
guardar_tabla(t_h2e, "H2_2_frecuencias_esperadas")
t_h24 <- w %>% group_by(distancia = dist4) %>% summarise(n = n(), consulta = sum(U_P10_acompanamiento == "Sí"), .groups = "drop") %>% mutate(pct = pc(consulta, n, 0))
guardar_tabla(t_h24, "H2_3_P10_por_4_distancias")
P11V <- c(Nutricionista = "P11_nutricionista", "Profesor/a de EF" = "P11_prof_ef", Kinesiólogo = "P11_kinesiologo",
          Médico = "P11_medico", Psicólogo = "P11_psicologo", Psiquiatra = "P11_psiquiatra", Otros = "P11_otros")
t_h2p <- data.frame(profesional = names(P11V),
                    `15-21 km` = sapply(P11V, function(v) { k <- w$dist2 == "15-21 km"; sprintf("%d (%s)", sum(w[[v]][k] == 1, na.rm = TRUE), pc(sum(w[[v]][k] == 1, na.rm = TRUE), n1, 0)) }),
                    `5-10 km` = sapply(P11V, function(v) { k <- w$dist2 == "5-10 km"; sprintf("%d (%s)", sum(w[[v]][k] == 1, na.rm = TRUE), pc(sum(w[[v]][k] == 1, na.rm = TRUE), n2, 0)) }),
                    menciones_total = sapply(P11V, function(v) sum(w[[v]] == 1, na.rm = TRUE)), check.names = FALSE, row.names = NULL)
guardar_tabla(t_h2p, "H2_4_P11_profesionales_por_grupo")
val("h2_menciones_P11", sum(t_h2p$menciones_total)); val("h2_resp_P11", sum(!is.na(w$P11_prof_acomp)))
# P10 frente a P11 y P19 (descriptivo; sin contrastes nuevos)
t_h2c <- data.frame(definicion = c("P10 (principal)", "P11: nombra algún profesional (general, con prof. EF)", "P19: trabaja con algún profesional (general, con prof. EF)"),
  `15-21 km` = c(sprintf("%d/%d (%s)", x1, n1, pc(x1, n1)),
                 with(w[w$dist2 == "15-21 km" & !is.na(w$ACP_general_P11), ], sprintf("%d/%d (%s)", sum(ACP_general_P11 == 1), length(ACP_general_P11), pc(sum(ACP_general_P11 == 1), length(ACP_general_P11)))),
                 with(w[w$dist2 == "15-21 km" & !is.na(w$ACP_general_P19), ], sprintf("%d/%d (%s)", sum(ACP_general_P19 == 1), length(ACP_general_P19), pc(sum(ACP_general_P19 == 1), length(ACP_general_P19))))),
  `5-10 km` = c(sprintf("%d/%d (%s)", x2, n2, pc(x2, n2)),
                with(w[w$dist2 == "5-10 km" & !is.na(w$ACP_general_P11), ], sprintf("%d/%d (%s)", sum(ACP_general_P11 == 1), length(ACP_general_P11), pc(sum(ACP_general_P11 == 1), length(ACP_general_P11)))),
                with(w[w$dist2 == "5-10 km" & !is.na(w$ACP_general_P19), ], sprintf("%d/%d (%s)", sum(ACP_general_P19 == 1), length(ACP_general_P19), pc(sum(ACP_general_P19 == 1), length(ACP_general_P19))))),
  check.names = FALSE)
guardar_tabla(t_h2c, "H2_5_P10_P11_P19_descriptivo")
val("h2_p10no_p11", sum(w$E4_rev_P10no_P11 == 1)); val("h2_P11_vacios_fuera", sum(is.na(w$ACP_general_P11))); val("h2_P19_fuera", sum(is.na(w$ACP_general_P19)))

val("h2_x1", x1); val("h2_n1", n1); val("h2_x2", x2); val("h2_n2", n2); val("h2_xt", x1 + x2); val("h2_nt", n1 + n2)
val("h2_p1", pc(x1, n1)); val("h2_p2", pc(x2, n2)); val("h2_pbar", pc(x1 + x2, n1 + n2)); val("h2_pbar_dec", fmt(pbar, 4))
val("h2_dif", fmt(100 * (p1 - p2), 1)); val("h2_se0", fmt(se0, 4)); val("h2_z", fmt(z, 3)); val("h2_z2", fmt(z^2, 3)); val("h2_p", fmtp(p_z))
val("h2_ic_li", fmt(100 * ic2[1], 1)); val("h2_ic_ls", fmt(100 * ic2[2], 1)); val("h2_li1", fmt(100 * li2_1, 1))
val("h2_chi2", fmt(unname(chi2$statistic), 3)); val("h2_p_chi2_bil", fmtp(chi2$p.value))
val("h2_esp_min", fmt(min(esp), 1)); val("h2_esp_11", fmt(esp["15-21 km", "Sí"], 1)); val("h2_esp_12", fmt(esp["15-21 km", "No"], 1))
val("h2_esp_21", fmt(esp["5-10 km", "Sí"], 1)); val("h2_esp_22", fmt(esp["5-10 km", "No"], 1))
val("h2_no_t", sum(tab2[, "No"])); val("h2_decision", ifelse(p_z < ALFA, "Se rechaza H₀", "No se rechaza H₀"))
for (i in 1:4) val(paste0("h2_pct_d", i), t_h24$pct[i])

g <- data.frame(grupo = factor(c("5-10 km", "15-21 km"), levels = c("5-10 km", "15-21 km")), x = c(x2, x1), n = c(n2, n1)) %>%
  mutate(p = x / n, li = mapply(function(a, b) binom.test(a, b)$conf.int[1], x, n), ls = mapply(function(a, b) binom.test(a, b)$conf.int[2], x, n)) %>%
  ggplot(aes(grupo, p)) + geom_col(width = 0.5, fill = AZUL) + geom_errorbar(aes(ymin = li, ymax = ls), width = 0.12, color = TXT2) +
  geom_text(aes(y = 0.05, label = sprintf("%s\n(%d de %d)", pc(x, n), x, n)), color = "white", size = 3.3, vjust = 0) +
  scale_y_continuous(labels = function(x) paste0(100 * x, " %"), limits = c(0, 1), expand = c(0, 0)) +
  labs(title = "Acompañamiento profesional (P10 = Sí) según grupo de distancia", x = NULL, y = "% del grupo",
       caption = "Barras de error: IC 95 % de cada proporción (Clopper-Pearson), solo como referencia visual. El contraste compara las dos proporciones con la prueba Z.") + tema
guardar_graf(g, "06_H2_P10_por_grupo", alto = 3.8, ancho = 6.5)

# =============================================================================
# 7. H3: PREVENCIÓN Y REHABILITACIÓN -- McNEMAR EXACTA UNILATERAL
# =============================================================================
CLAS <- c("Solo prevención", "Solo rehabilitación", "Ambas")
w$H3_clasificable <- as.integer(w$E4_P13_clase_general %in% CLAS)
w$H3_prevencion <- ifelse(w$H3_clasificable == 1, as.integer(w$E4_P13_clase_general %in% c("Solo prevención", "Ambas")), NA_integer_)
w$H3_rehabilitacion <- ifelse(w$H3_clasificable == 1, as.integer(w$E4_P13_clase_general %in% c("Solo rehabilitación", "Ambas")), NA_integer_)
w$H3_par <- ifelse(w$H3_clasificable == 1, ifelse(w$H3_prevencion == w$H3_rehabilitacion, "Concordante", "Discordante"), NA_character_)
# Control de la regla de construcción
stopifnot(all(w$H3_prevencion[w$E4_P13_clase_general == "Ambas"] == 1), all(w$H3_rehabilitacion[w$E4_P13_clase_general == "Ambas"] == 1),
          all(is.na(w$H3_prevencion[w$H3_clasificable == 0])))

t_h3f <- data.frame(categoria = ORD13, n = sapply(ORD13, function(k) sum(w$E4_P13_clase_general == k)), row.names = NULL) %>%
  mutate(pct_205 = pc(n, N), en_denominador_H3 = ifelse(categoria %in% CLAS, "Sí", "No"),
         pct_clasificables = ifelse(categoria %in% CLAS, pc(n, sum(w$H3_clasificable)), ""))
guardar_tabla(t_h3f, "H3_1_flujo_205_a_clasificables")
for (i in seq_along(ORD13)) val(paste0("h3_cat", i), t_h3f$n[i])

h3 <- w[w$H3_clasificable == 1, ]
n3 <- nrow(h3); tab3 <- table(Prevencion = factor(h3$H3_prevencion, 1:0, c("Sí", "No")), Rehabilitacion = factor(h3$H3_rehabilitacion, 1:0, c("Sí", "No")))
a <- tab3["Sí", "Sí"]; b_solo_prev <- tab3["Sí", "No"]; c_solo_rehab <- tab3["No", "Sí"]; d0 <- tab3["No", "No"]
nP <- a + b_solo_prev; nR <- a + c_solo_rehab; nd <- b_solo_prev + c_solo_rehab
pP <- nP / n3; pR <- nR / n3; dif3 <- pR - pP
mc <- binom.test(c_solo_rehab, nd, p = 0.5, alternative = "greater")
p_mc_cola <- pbinom(c_solo_rehab - 1, nd, 0.5, lower.tail = FALSE)          # P(X >= 22)
stopifnot(abs(mc$p.value - p_mc_cola) < 1e-12)
ic_cond <- binom.test(c_solo_rehab, nd, p = 0.5)$conf.int
se3 <- sqrt(nd - (c_solo_rehab - b_solo_prev)^2 / n3) / n3                 # Wald para proporciones apareadas
ic3 <- dif3 + c(-1, 1) * qnorm(0.975) * se3; li3_1 <- dif3 - qnorm(0.95) * se3
t_h3t <- data.frame(Prevencion = c("Sí", "No", "Total"), Rehab_Si = c(a, c_solo_rehab, nR), Rehab_No = c(b_solo_prev, d0, n3 - nR), Total = c(nP, n3 - nP, n3))
guardar_tabla(t_h3t, "H3_2_tabla_apareada_2x2")
guardar_tabla(data.frame(finalidad = c("Prevención", "Rehabilitación"), solo_esta = c(b_solo_prev, c_solo_rehab), ambas = c(a, a),
                         total = c(nP, nR), denominador = n3, pct = c(pc(nP, n3), pc(nR, n3)), proporcion_num = c(nP, nR) / n3), "H3_3_finalidades_agrupadas")
# Complementario descriptivo: según P14 (sin contraste)
t_h3l <- h3 %>% mutate(P14 = factor(U_P14_lesion, levels = c("Sí", "No", "Sí, No"))) %>% group_by(P14) %>%
  summarise(n = n(), prevencion = sum(H3_prevencion), rehabilitacion = sum(H3_rehabilitacion), solo_prev = sum(E4_P13_clase_general == "Solo prevención"),
            solo_rehab = sum(E4_P13_clase_general == "Solo rehabilitación"), ambas = sum(E4_P13_clase_general == "Ambas"), .groups = "drop") %>%
  mutate(pct_prev = pc(prevencion, n), pct_rehab = pc(rehabilitacion, n))
guardar_tabla(t_h3l, "H3_4_finalidades_segun_P14_descriptivo")
# Por profesional (menciones, descriptivo)
# P13 por profesional (menciones; descriptivo)
PROF13 <- c(kinesiologo = "Kinesiólogo", psicologo = "Psicólogo", nutricionista = "Nutricionista", psiquiatria = "Psiquiatría",
            medico = "Médico", prof_ef = "Profesor de EF", otro = "Otro", ninguno = "Fila «Ninguno»")
t_p13_prof <- do.call(rbind, lapply(names(PROF13), function(p) {
  pv <- w[[paste0("P13_", p, "_prev")]]; rh <- w[[paste0("P13_", p, "_rehab")]]
  data.frame(profesional = PROF13[[p]], solo_prevencion = sum(pv == 1 & rh == 0, na.rm = TRUE),
             solo_rehabilitacion = sum(pv == 0 & rh == 1, na.rm = TRUE), ambas = sum(pv == 1 & rh == 1, na.rm = TRUE),
             participantes_que_lo_marcan = sum(pv == 1 | rh == 1, na.rm = TRUE))
}))
guardar_tabla(t_p13_prof, "H3_5_P13_por_profesional")
# Nota: si las 23 de la fila «Ninguno» se sumaran como «ninguna finalidad», el p-valor no cambia
n3_con_ninguno <- n3 + sum(w$E4_P13_clase_general == ORD13[4])

val("h3_n", n3); val("h3_a", a); val("h3_b", b_solo_prev); val("h3_c", c_solo_rehab); val("h3_d", d0); val("h3_excl", N - n3)
val("h3_nP", nP); val("h3_nR", nR); val("h3_pP", pc(nP, n3)); val("h3_pR", pc(nR, n3)); val("h3_dif", fmt(100 * dif3, 1))
val("h3_nd", nd); val("h3_nconc", a + d0); val("h3_cond", pc(c_solo_rehab, nd)); val("h3_cond_dec", fmt(c_solo_rehab / nd, 3))
val("h3_ic_cond_li", pc(ic_cond[1] * nd, nd)); val("h3_ic_cond_ls", pc(ic_cond[2] * nd, nd))
val("h3_p", fmtp(mc$p.value)); val("h3_p_num", format(mc$p.value, digits = 15)); val("h3_p_exacto", format(signif(mc$p.value, 10), decimal.mark = ","))
val("h3_p_inferior", formatC(pbinom(c_solo_rehab, nd, 0.5), format = "e", digits = 1, decimal.mark = ","))
val("h3_esp_cond", fmt(nd / 2, 0)); val("h3_se", fmt(se3, 4))
val("h3_ic_li", fmt(100 * ic3[1], 1)); val("h3_ic_ls", fmt(100 * ic3[2], 1)); val("h3_li1", fmt(100 * li3_1, 1))
val("h3_decision", ifelse(mc$p.value < ALFA, "Se rechaza H₀", "No se rechaza H₀")); val("h3_n_con_ninguno", n3_con_ninguno)
val("h3_pR_con_ninguno", pc(nR, n3_con_ninguno)); val("h3_pP_con_ninguno", pc(nP, n3_con_ninguno))
val("h3_lesion_n", t_h3l$n[t_h3l$P14 == "Sí"]); val("h3_lesion_prev", t_h3l$pct_prev[t_h3l$P14 == "Sí"]); val("h3_lesion_rehab", t_h3l$pct_rehab[t_h3l$P14 == "Sí"])
val("h3_nolesion_n", t_h3l$n[t_h3l$P14 == "No"]); val("h3_nolesion_prev", t_h3l$pct_prev[t_h3l$P14 == "No"]); val("h3_nolesion_rehab", t_h3l$pct_rehab[t_h3l$P14 == "No"])

ETQ_AMBAS <- sprintf("Ambas finalidades (las mismas %d en las dos barras)", a)
g <- data.frame(finalidad = factor(rep(c("Prevención", "Rehabilitación"), each = 2), levels = c("Rehabilitación", "Prevención")),
                parte = factor(rep(c("Solo esta finalidad", ETQ_AMBAS), 2),
                               levels = c("Solo esta finalidad", ETQ_AMBAS)),
                n = c(b_solo_prev, a, c_solo_rehab, a)) %>%
  mutate(n = ifelse(grepl("^Ambas", parte), a, n)) %>%
  ggplot(aes(n / n3, finalidad, fill = parte)) + geom_col(width = 0.55, color = "white", linewidth = 0.6, position = position_stack(reverse = TRUE)) +
  geom_text(aes(label = n), position = position_stack(vjust = 0.5, reverse = TRUE), color = "white", size = 3.3) +
  annotate("text", x = c(nP, nR) / n3 + 0.01, y = c("Prevención", "Rehabilitación"), hjust = 0, size = 3.3, color = TXT,
           label = c(sprintf("%d de %d = %s", nP, n3, pc(nP, n3)), sprintf("%d de %d = %s", nR, n3, pc(nR, n3)))) +
  scale_fill_manual(values = setNames(c(AZUL, "#0e3d7e"), c("Solo esta finalidad", ETQ_AMBAS))) +
  scale_x_continuous(labels = function(x) paste0(100 * x, " %"), limits = c(0, 1.25), breaks = seq(0, 1, .25), expand = c(0, 0)) +
  labs(title = "Finalidad declarada de la consulta profesional (P13)", subtitle = sprintf("Base: %d participantes con algún propósito clasificable", n3),
       x = "% de participantes", y = NULL,
       caption = sprintf("Las dos barras comparten a las %d participantes que declaran ambas finalidades; por eso los porcentajes no suman 100 %%. La comparación entre finalidades depende solo de las barras claras (%d frente a %d).", a, b_solo_prev, c_solo_rehab)) +
  tema + theme(panel.grid.major.x = element_line(color = "#e6e6e6", linewidth = 0.3), panel.grid.major.y = element_blank())
guardar_graf(g, "07_H3_prevencion_vs_rehabilitacion", alto = 3.4)

# =============================================================================
# 8. H4: TRES BINOMIALES EXACTAS UNILATERALES (sin ajuste por comparaciones múltiples)
# =============================================================================
P18V <- c(Médico = "P18_medico", Kinesiólogo = "P18_kinesiologo", Psicólogo = "P18_psicologo", Nutricionista = "P18_nutricionista",
          "Profesor/a de EF" = "P18_prof_ef", Coach = "P18_coach", "Running team" = "P18_running_team", Internet = "P18_internet", ChatGPT = "P18_chatgpt")
r18 <- !is.na(w$P18_fuente_info); n18 <- sum(r18)
m18 <- sapply(P18V, function(v) sum(w[[v]][r18] == 1, na.rm = TRUE)); tot_m18 <- sum(m18)
t_h41 <- data.frame(fuente = names(P18V), participantes = m18, pct_participantes = pc(m18, n18), pct_menciones = pc(m18, tot_m18), row.names = NULL) %>%
  arrange(desc(participantes))
t_h41 <- rbind(t_h41, data.frame(fuente = "Coach o running team (al menos uno; cada participante una vez)", participantes = sum(w$FUE_P18_rt_o_coach == 1, na.rm = TRUE),
                                 pct_participantes = pc(sum(w$FUE_P18_rt_o_coach == 1, na.rm = TRUE), n18),
                                 pct_menciones = paste0(pc(m18["Coach"] + m18["Running team"], tot_m18), " (", m18["Coach"] + m18["Running team"], " menciones)")))
guardar_tabla(t_h41, "H4_1_P18_fuentes_participantes_y_menciones")
x41 <- sum(w$FUE_P18_rt_o_coach == 1, na.rm = TRUE); stopifnot(sum(!is.na(w$FUE_P18_rt_o_coach)) == n18)
val("h41_resp", n18); val("h41_sin", N - n18); val("h41_tot_menc", tot_m18); val("h41_menc_crt", m18["Coach"] + m18["Running team"])
val("h41_coach", m18["Coach"]); val("h41_rt", m18["Running team"]); val("h41_ambos", sum(w$P18_coach == 1 & w$P18_running_team == 1 & r18, na.rm = TRUE))
val("h41_profef_sin_crt", sum(r18 & w$P18_prof_ef == 1 & w$FUE_P18_rt_o_coach == 0, na.rm = TRUE)); val("h41_profef", m18["Profesor/a de EF"])
val("h41_kine", m18["Kinesiólogo"]); val("h41_texto", sum(!is.na(w$P18_texto_libre[r18])))
val("h41_pct_menc_crt", pc(m18["Coach"] + m18["Running team"], tot_m18)); val("h41_prom_menc", fmt(tot_m18 / n18, 1))

P21V <- c("Psicólogo/a (clínico)" = "P21_psicologo_clinico", "Psicólogo/a deportivo" = "P21_psicologo_deporte", Entrenador = "P21_entrenador", "Coach mental / mentoría" = "P21_coach_mental")
s21 <- w$U_P20_salud_mental == "Sí" & !is.na(w$P21_con_quien); n21 <- sum(s21)
m21 <- sapply(P21V, function(v) sum(w[[v]][s21] == 1, na.rm = TRUE))
t_h42 <- data.frame(con_quien = c(names(P21V), "Otra respuesta escrita (texto libre)"), participantes = c(m21, sum(!is.na(w$P21_texto_libre[s21]))), row.names = NULL) %>%
  mutate(pct_participantes = pc(participantes, n21))
guardar_tabla(t_h42, "H4_2_P21_con_quien")
t_h42a <- as.data.frame.matrix(table(P20 = w$U_P20_salud_mental, P21 = ifelse(is.na(w$P21_con_quien), "P21 vacía", "P21 respondida")))
t_h42a <- cbind(P20 = rownames(t_h42a), t_h42a); guardar_tabla(t_h42a, "H4_3_P20_por_P21_aplicabilidad")
x42 <- sum(w$FUE_P21_entrenador == 1, na.rm = TRUE); stopifnot(sum(!is.na(w$FUE_P21_entrenador)) == n21, x42 == m21["Entrenador"])
val("h42_n", n21); val("h42_p20si", sum(w$U_P20_salud_mental == "Sí")); val("h42_p20no", sum(w$U_P20_salud_mental == "No"))
val("h42_p20no_p21", sum(w$U_P20_salud_mental == "No" & !is.na(w$P21_con_quien))); val("h42_p20si_sin", sum(w$U_P20_salud_mental == "Sí" & is.na(w$P21_con_quien)))
val("h42_psico", sum(s21 & (w$P21_psicologo_clinico == 1 | w$P21_psicologo_deporte == 1))); val("h42_coachm", m21["Coach mental / mentoría"])
val("h42_coachm_sin_ent", sum(s21 & w$P21_coach_mental == 1 & w$P21_entrenador == 0)); val("h42_texto", sum(!is.na(w$P21_texto_libre[s21])))
val("h42_pct_psico", pc(sum(s21 & (w$P21_psicologo_clinico == 1 | w$P21_psicologo_deporte == 1)), n21))

r26 <- !is.na(w$P26_indicado_por)
t_h43 <- w[r26, ] %>% count(categoria_recodificada = FUE_P26_cat, respuesta_original = P26_indicado_por) %>% arrange(desc(n)) %>%
  mutate(en_denominador = ifelse(grepl("no se sabe", categoria_recodificada), "No (indeterminada)", "Sí"),
         cuenta_como_entrenador_o_RT = ifelse(categoria_recodificada %in% c("Entrenador/a", "Compañeros del running team"), "Sí", "No"))
guardar_tabla(t_h43, "H4_4_P26_indicado_por")
t_h43a <- as.data.frame.matrix(table(P24_suplementos = w$U_P24_suplementos, P26 = ifelse(r26, "P26 respondida", "P26 vacía")))
t_h43a <- cbind(P24_suplementos = rownames(t_h43a), t_h43a); guardar_tabla(t_h43a, "H4_5_P24_por_P26_aplicabilidad")
n43 <- sum(!is.na(w$FUE_P26_rt_o_entrenador)); x43 <- sum(w$FUE_P26_rt_o_entrenador == 1, na.rm = TRUE)
val("h43_resp", sum(r26)); val("h43_n", n43); val("h43_indet", sum(r26) - n43); val("h43_vacias", sum(!r26))
val("h43_ent", sum(w$FUE_P26_entrenador == 1, na.rm = TRUE)); val("h43_comp", sum(w$FUE_P26_companeros_rt == 1, na.rm = TRUE))
val("h43_nutri", sum(w$FUE_P26_cat == "Nutricionista", na.rm = TRUE)); val("h43_salud", sum(w$FUE_P26_salud == 1 & !is.na(w$FUE_P26_rt_o_entrenador), na.rm = TRUE))
val("h43_p24no_p26", sum(w$U_P24_suplementos == "No" & r26)); val("h43_p24si_sin", sum(w$U_P24_suplementos == "Sí" & !r26))
val("h43_pct_nutri", pc(sum(w$FUE_P26_cat == "Nutricionista", na.rm = TRUE), n43))

bin_uni <- function(x, n) {
  bt <- binom.test(x, n, p = 0.5, alternative = "greater"); b2 <- binom.test(x, n, p = 0.5)
  list(x = x, n = n, p = x / n, p1 = bt$p.value, li1 = bt$conf.int[1], li = b2$conf.int[1], ls = b2$conf.int[2])
}
B4 <- list(H4.1 = bin_uni(x41, n18), H4.2 = bin_uni(x42, n21), H4.3 = bin_uni(x43, n43))
TEMA <- c(H4.1 = "Prevención de lesiones (P18)", H4.2 = "Salud mental (P21)", H4.3 = "Suplementación (P26)")   # etiquetas del gráfico 09
TEMA_TAB <- c(H4.1 = "Fuente de información sobre prevención de lesiones (P18)", H4.2 = "Figura con la que trabaja su salud mental (P21)",
              H4.3 = "Persona que indicó el suplemento (P26)")
t_h4 <- do.call(rbind, lapply(names(B4), function(k) { b <- B4[[k]]
  data.frame(subhipotesis = k, tema = TEMA_TAB[[k]], numerador = b$x, denominador = b$n, proporcion = pc(b$x, b$n),
             IC95_bilateral = paste(pc(b$li * b$n, b$n), "a", pc(b$ls * b$n, b$n)), limite_inferior_unilateral_95 = pc(b$li1 * b$n, b$n),
             p_unilateral = fmtp(b$p1), decision_individual = ifelse(b$p1 < ALFA, "Se rechaza H₀", "No se rechaza H₀"),
             proporcion_num = b$p, IC95_li_num = b$li, IC95_ls_num = b$ls, li_unilateral_num = b$li1, p_unilateral_num = b$p1, row.names = NULL) }))
n_rech4 <- sum(sapply(B4, function(b) b$p1 < ALFA))
guardar_tabla(t_h4, "H4_6_binomiales_por_tema")
for (k in names(B4)) { b <- B4[[k]]; kk <- gsub("\\.", "", tolower(k))
  val(paste0(kk, "_x"), b$x); val(paste0(kk, "_n"), b$n); val(paste0(kk, "_p"), pc(b$x, b$n)); val(paste0(kk, "_pval"), fmtp(b$p1))
  val(paste0(kk, "_pval4"), ifelse(b$p1 > 0.999 & b$p1 < 1, "> 0,999", formatC(b$p1, format = "f", digits = 4, decimal.mark = ",")))
  val(paste0(kk, "_pval_num"), format(b$p1, digits = 15))
  val(paste0(kk, "_li"), pc(b$li * b$n, b$n)); val(paste0(kk, "_ls"), pc(b$ls * b$n, b$n)); val(paste0(kk, "_li1"), pc(b$li1 * b$n, b$n))
  val(paste0(kk, "_esp"), fmt(b$n / 2, 0)); val(paste0(kk, "_dec"), ifelse(b$p1 < ALFA, "Se rechaza H₀", "No se rechaza H₀")) }
val("h4_n_rech", n_rech4); val("h4_global", ifelse(n_rech4 == 3, "H4 recibe respaldo", "H4 no recibe respaldo"))
val("h41_min_rechazo", qbinom(0.95, n18, 0.5) + 1); val("h42_min_rechazo", qbinom(0.95, n21, 0.5) + 1); val("h43_min_rechazo", qbinom(0.95, n43, 0.5) + 1)

g <- t_h41 %>% filter(fuente %in% names(P18V)) %>%
  mutate(pp = participantes / n18, pm = participantes / tot_m18, fuente = factor(fuente, levels = rev(fuente)),
         grupo = ifelse(fuente %in% c("Coach", "Running team"), "Coach o running team", "Otras fuentes")) %>%
  select(fuente, grupo, pp, pm) %>% pivot_longer(c(pp, pm), names_to = "base", values_to = "p") %>%
  mutate(base = factor(ifelse(base == "pp", sprintf("%% de participantes (base %d)", n18), sprintf("%% del total de menciones (base %d)", tot_m18)),
                       levels = c(sprintf("%% de participantes (base %d)", n18), sprintf("%% del total de menciones (base %d)", tot_m18)))) %>%
  ggplot(aes(p, fuente, fill = grupo)) + geom_col(width = 0.6) + facet_wrap(~base) +
  geom_text(aes(label = paste0(round(100 * p), " %")), hjust = -0.1, size = 2.9, color = TXT2) +
  scale_fill_manual(values = c("Coach o running team" = NARANJA, "Otras fuentes" = AZUL)) +
  scale_x_continuous(labels = function(x) paste0(100 * x, " %"), limits = c(0, 0.68), expand = c(0, 0)) +
  labs(title = "P18: fuentes de información sobre prevención de lesiones", x = NULL, y = NULL,
       caption = "Izquierda: cuántas participantes eligen cada fuente (puede sumar más de 100 % porque se marcan varias). Derecha: qué parte de todas las marcas representa cada fuente (suma 100 %). H4.1 usa la base de participantes.") +
  tema + theme(panel.grid.major.y = element_blank(), strip.text = element_text(color = TXT, size = 9.5))
guardar_graf(g, "08_H4_P18_participantes_y_menciones", alto = 4.2, ancho = 8)

g <- data.frame(tema = factor(TEMA, levels = rev(TEMA)), p = sapply(B4, `[[`, "p"), li = sapply(B4, `[[`, "li"), ls = sapply(B4, `[[`, "ls"),
                lab = sapply(B4, function(b) sprintf("%d de %d = %s", b$x, b$n, pc(b$x, b$n)))) %>%
  ggplot(aes(p, tema)) + geom_vline(xintercept = 0.5, linetype = "dashed", color = TXT2) +
  geom_errorbarh(aes(xmin = li, xmax = ls), height = 0.15, color = TXT2) + geom_point(size = 3.2, color = NARANJA) +
  geom_text(aes(label = lab), vjust = -1.1, size = 3.1, color = TXT) +
  annotate("text", x = 0.505, y = 0.55, label = "50 %: umbral de «la mayoría»", hjust = 0, size = 2.9, color = TXT2) +
  scale_x_continuous(labels = function(x) paste0(100 * x, " %"), limits = c(0, 1), breaks = seq(0, 1, .25)) +
  labs(title = "Proporción que menciona al running team o al entrenador, por tema", x = NULL, y = NULL,
       caption = "Punto: proporción observada. Barra: IC 95 % bilateral (Clopper-Pearson). Cada tema tiene su propia pregunta y su propio denominador; no se combinan.") +
  tema + theme(panel.grid.major.x = element_line(color = "#e6e6e6", linewidth = 0.3), panel.grid.major.y = element_blank())
guardar_graf(g, "09_H4_proporcion_por_tema", alto = 3.4)

# =============================================================================
# 9. COMPROBACIÓN DE SUPUESTOS Y CONDICIONES (tablas resumen)
# =============================================================================
SUP <- rbind(
  data.frame(hipotesis = "H1", condicion = "Independencia entre observaciones", como = "Diseño: una respuesta por participante; anonimato", evidencia = "205 IDs sin duplicados; no puede descartarse respuesta repetida ni agrupamiento por running team", resultado = "Razonable, no verificable del todo"),
  data.frame(hipotesis = "H1", condicion = "Variables ordenables", como = "Valores posibles y observados", evidencia = sprintf("Distancia: 4 categorías ordenadas; puntaje: 0-9, observados %s a %s", VAL$min9, VAL$max9), resultado = "Cumple"),
  data.frame(hipotesis = "H1", condicion = "Tendencia monotónica (para interpretar)", como = "Medias y medianas por distancia; gráfico 04", evidencia = sprintf("Medias %s / %s / %s / %s; medianas %s / %s / %s / %s", VAL$h1_media_5km, VAL$h1_media_10km, VAL$h1_media_15km, VAL$h1_media_21km, VAL$h1_med_5km, VAL$h1_med_10km, VAL$h1_med_15km, VAL$h1_med_21km), resultado = "Creciente en medias; sin inversiones marcadas"),
  data.frame(hipotesis = "H1", condicion = "Empates", como = "Rangos promedio; cor.test(exact = FALSE); comprobación por permutación", evidencia = sprintf("4 valores de distancia y %s de puntaje para %d personas; p aproximado %s vs permutación %s", VAL$n_valores_puntaje, S1$n, VAL$h1_p1_4d, VAL$h1_p_perm), resultado = "Tratados correctamente"),
  data.frame(hipotesis = "H1", condicion = "Tamaño muestral y faltantes", como = "Casos completos en ambas variables", evidencia = sprintf("%d de %d (1 sin puntaje: P16 = Sí y P17 vacía)", S1$n, N), resultado = "Adecuado"),
  data.frame(hipotesis = "H1", condicion = "Normalidad", como = "No corresponde", evidencia = "Spearman no la requiere", resultado = "No se evalúa"),
  data.frame(hipotesis = "H2", condicion = "Independencia entre participantes y entre grupos", como = "Diseño", evidencia = "Cada participante está en un solo grupo según P03", resultado = "Razonable, no verificable del todo"),
  data.frame(hipotesis = "H2", condicion = "Respuesta dicotómica", como = "P10 Sí/No", evidencia = sprintf("205 de 205 con respuesta Sí o No"), resultado = "Cumple"),
  data.frame(hipotesis = "H2", condicion = "Frecuencias esperadas suficientes", como = "Totales de fila x columna / total", evidencia = sprintf("Mínima %s (todas > 5)", VAL$h2_esp_min), resultado = "Aproximación normal adecuada"),
  data.frame(hipotesis = "H3", condicion = "Variables dicotómicas", como = "Regla de construcción de H3_prevencion y H3_rehabilitacion", evidencia = "Control automático en el código (Ambas = 1 en las dos)", resultado = "Cumple"),
  data.frame(hipotesis = "H3", condicion = "Apareamiento", como = "Ambas variables en la misma fila (misma participante)", evidencia = sprintf("%d participantes, cada una con su par (prevención, rehabilitación)", n3), resultado = "Cumple"),
  data.frame(hipotesis = "H3", condicion = "Independencia entre participantes", como = "Diseño", evidencia = "Igual que H1", resultado = "Razonable, no verificable del todo"),
  data.frame(hipotesis = "H3", condicion = "Pares discordantes", como = "Conteo", evidencia = sprintf("%d discordantes (%d solo prevención, %d solo rehabilitación)", nd, b_solo_prev, c_solo_rehab), resultado = "Hay información para la prueba"),
  data.frame(hipotesis = "H3", condicion = "Versión exacta", como = "binom.test sobre discordantes", evidencia = "No usa aproximación chi-cuadrado", resultado = "Sin requisito de tamaño mínimo"),
  data.frame(hipotesis = "H4", condicion = "Respuesta dicotómica por tema", como = "Menciona / no menciona", evidencia = "Cada participante cuenta una vez por tema", resultado = "Cumple"),
  data.frame(hipotesis = "H4", condicion = "Numerador y denominador", como = "Reglas de aplicabilidad por pregunta", evidencia = sprintf("%d/%d; %d/%d; %d/%d", x41, n18, x42, n21, x43, n43), resultado = "Verificados"),
  data.frame(hipotesis = "H4", condicion = "Independencia y probabilidad común", como = "Diseño", evidencia = "Muestra por conveniencia; posible agrupamiento por running team", resultado = "Supuesto de trabajo, no verificable"))
guardar_tabla(SUP, "S1_supuestos_resumen")

# =============================================================================
# 11. SÍNTESIS
# =============================================================================
sint <- data.frame(
  hipotesis = c("H1", "H2", "H3", "H4.1", "H4.2", "H4.3", "H4 (global)"),
  parametro = c("ρs entre distancia (4 categorías) y puntaje 0-9", "p₁ − p₂: acompañamiento (P10) en 15-21 km menos 5-10 km",
                "Δ = pR − pP (rehabilitación menos prevención)", "π₁: menciona coach o running team (P18)", "π₂: menciona al entrenador (P21)",
                "π₃: entrenador/a o compañeros del running team indicaron el suplemento (P26)", "Regla: respaldo solo si se rechaza H₀ en los tres temas"),
  muestra = c(S1$n, n1 + n2, n3, n18, n21, n43, NA),
  estimacion_IC95 = c(sprintf("%s (%s a %s)", VAL$h1_rho, VAL$h1_li, VAL$h1_ls), sprintf("%s puntos (%s a %s)", VAL$h2_dif, VAL$h2_ic_li, VAL$h2_ic_ls),
                      sprintf("%s puntos (%s a %s)", VAL$h3_dif, VAL$h3_ic_li, VAL$h3_ic_ls),
                      sprintf("%s (%s a %s)", VAL$h41_p, VAL$h41_li, VAL$h41_ls), sprintf("%s (%s a %s)", VAL$h42_p, VAL$h42_li, VAL$h42_ls),
                      sprintf("%s (%s a %s)", VAL$h43_p, VAL$h43_li, VAL$h43_ls), sprintf("%d de 3 temas", n_rech4)),
  prueba = c("Spearman unilateral", "Z de dos proporciones, unilateral", "McNemar exacta unilateral", "Binomial exacta unilateral", "Binomial exacta unilateral", "Binomial exacta unilateral", "Regla de decisión (sin prueba adicional)"),
  p_unilateral = c(VAL$h1_p1, VAL$h2_p, VAL$h3_p, VAL$h41_pval, VAL$h42_pval, VAL$h43_pval, ""),
  decision = c(VAL$h1_decision, VAL$h2_decision, VAL$h3_decision, VAL$h41_dec, VAL$h42_dec, VAL$h43_dec, VAL$h4_global),
  # columnas numéricas: valores sin redondear; las diferencias de H2 y H3 en proporción (no en puntos)
  n_num = c(S1$n, n1 + n2, n3, n18, n21, n43, NA),
  estimacion_num = c(S1$r, p1 - p2, dif3, B4$H4.1$p, B4$H4.2$p, B4$H4.3$p, n_rech4),
  IC95_li_num = c(S1$li, ic2[1], ic3[1], B4$H4.1$li, B4$H4.2$li, B4$H4.3$li, NA),
  IC95_ls_num = c(S1$ls, ic2[2], ic3[2], B4$H4.1$ls, B4$H4.2$ls, B4$H4.3$ls, NA),
  estadistico = c("t (gl = 202)", "Z", "discordantes a favor de rehabilitación (de 84)", "x", "x", "x", NA),
  estadistico_num = c(S1$t, z, c_solo_rehab, B4$H4.1$x, B4$H4.2$x, B4$H4.3$x, NA),
  p_unilateral_num = c(S1$p1, p_z, mc$p.value, B4$H4.1$p1, B4$H4.2$p1, B4$H4.3$p1, NA))
sint$estadistico[3] <- sprintf("discordantes a favor de rehabilitación (de %d)", nd)
sint$estadistico[1] <- sprintf("t (gl = %d)", S1$gl)
guardar_tabla(sint, "R1_sintesis")


# =============================================================================
# 11. SALIDAS FINALES
# =============================================================================
valdf <- data.frame(clave = names(VAL), valor = unlist(VAL), row.names = NULL)
write_csv(valdf, file.path(SALIDA, "tablas", "valores_informe.csv"))
DESC_HOJA <- c(
  M1_distancia_y_edad45 = "Muestra: distancia (P03) y edad 45 o más", M2_edad_por_distancia = "Muestra: rangos de edad (columna BG) por distancia",
  M3_distribucion_puntaje = "Distribución del puntaje 0-9", M4_niveles = "Niveles descriptivos 0-5 / 6-7 / 8-9", M5_conductas_9 = "Frecuencia de cada una de las 9 conductas",
  H1_1_puntaje_y_niveles_por_distancia = "H1: puntaje y niveles por distancia", H1_2_conductas_por_distancia = "H1: conductas por distancia (descriptivo; no mide contribución)",
  H1_3_rangos_promedio_distancia = "H1: rangos promedio de la distancia", H1_4_rangos_promedio_puntaje = "H1: rangos promedio del puntaje",
  H1_5_complementarios = "H1: análisis complementarios (con columnas numéricas)", H1_6_edad2_por_distancia = "H1: edad en 2 grupos por distancia",
  H2_1_tabla_2x2_P10 = "H2: tabla 2x2 con P10", H2_2_frecuencias_esperadas = "H2: frecuencias esperadas", H2_3_P10_por_4_distancias = "H2: P10 en las 4 distancias (descriptivo)",
  H2_4_P11_profesionales_por_grupo = "H2: profesionales nombrados en P11", H2_5_P10_P11_P19_descriptivo = "H2: P10, P11 y P19 con sus denominadores (descriptivo)",
  H3_1_flujo_205_a_clasificables = "H3: de 205 a 162 clasificables", H3_2_tabla_apareada_2x2 = "H3: tabla apareada prevención x rehabilitación",
  H3_3_finalidades_agrupadas = "H3: proporciones marginales pP y pR", H3_4_finalidades_segun_P14_descriptivo = "H3: finalidades según lesión (P14), descriptivo",
  H3_5_P13_por_profesional = "H3: P13 por profesional", H4_1_P18_fuentes_participantes_y_menciones = "H4.1: fuentes de P18 (participantes y menciones)",
  H4_2_P21_con_quien = "H4.2: figura con la que trabaja su salud mental (P21)", H4_3_P20_por_P21_aplicabilidad = "H4.2: aplicabilidad P20 x P21",
  H4_4_P26_indicado_por = "H4.3: persona que indicó el suplemento (P26)", H4_5_P24_por_P26_aplicabilidad = "H4.3: aplicabilidad P24 x P26",
  H4_6_binomiales_por_tema = "H4: binomiales por subhipótesis (con columnas numéricas)", S1_supuestos_resumen = "Supuestos por prueba",
  R1_sintesis = "Síntesis H1-H4 (columnas formateadas + numéricas)")
nombres_completos <- c("LEEME", names(TAB))
nombres_hoja <- substr(nombres_completos, 1, 31)
stopifnot(!anyDuplicated(nombres_hoja))
lista_hojas <- data.frame(apartado = "Hoja", texto = sprintf("%s%s: %s", nombres_hoja,
  ifelse(nchar(nombres_completos) > 31, sprintf(" (nombre completo: %s; Excel corta a 31 caracteres)", nombres_completos), ""),
  ifelse(nombres_completos == "LEEME", "esta hoja", ifelse(is.na(DESC_HOJA[nombres_completos]), "", DESC_HOJA[nombres_completos]))))
leeme <- rbind(
  data.frame(apartado = "Archivo", texto = "Resultados del informe final, generados por codigo/ejecutar_informe_final.R."),
  data.frame(apartado = "Métodos", texto = c("Todos los contrastes son unilaterales con alfa = 0,05 y sin ajuste por comparaciones múltiples (decisión del equipo).",
    "H1 Spearman; H2 Z de dos proporciones; H3 McNemar exacta; H4 tres binomiales exactas + regla de los tres temas.")),
  data.frame(apartado = "Columnas", texto = c("Las columnas de texto (por ejemplo «p_unilateral», «IC95») son de presentación: p < 0,001 se muestra «< 0,001» y 0,999 < p < 1 se muestra «> 0,999».",
    "Las columnas terminadas en _num guardan el valor sin redondear (proporciones en escala 0-1, no en %). Usar esas columnas para cualquier cálculo posterior.")),
  data.frame(apartado = "Hojas", texto = sprintf("El archivo tiene %d hojas. Los nombres de más de 31 caracteres los recorta Excel; se mantienen completos en los CSV de tablas/.", length(nombres_hoja))),
  lista_hojas)
hojas <- c(list(LEEME = leeme), TAB)
names(hojas) <- nombres_hoja
write_xlsx(hojas, file.path(SALIDA, "Resultados_H1_H4.xlsx"))
writeLines(capture.output(sessionInfo()), file.path(SALIDA, "tablas", "log_sesion_R.txt"))
cat("\nListo. H1 rho =", VAL$h1_rho, "p =", VAL$h1_p1, "| H2 Z =", VAL$h2_z, "p =", VAL$h2_p,
    "| H3 McNemar p =", VAL$h3_p, "| H4:", n_rech4, "de 3 temas\n")
