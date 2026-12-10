# Autocuidado en mujeres runners

Análisis estadístico en R y Python de una encuesta a mujeres runners: limpieza y auditoría de datos, índice de autocuidado y contrastes de hipótesis (H1–H4).

## Contenido

| Carpeta | Archivo | Qué hace |
|---|---|---|
| `etapa1_auditoria/codigo/` | `auditoria_etapa1.py` | Auditoría inicial de la encuesta en Python. Genera `Base_trabajo_Etapa1.xlsx`. |
| `etapa_R/` | `Limpieza_base_runners.Rmd` / `.R` | Limpieza y transformación de la base en R. Genera `Base_trabajo_R.xlsx`. |
| `etapa4_contrastes/` | `Contrastes_H1_H4.R`, `codigo/codigo.R` | Puntaje de autocuidado (0–9), base analítica y primeros contrastes. |
| `etapa5_informe_v2/codigo/` | `Informe_v3_H1_H4.R` | **Script final.** Reconstruye la base, verifica las cifras y produce las tablas, gráficos y contrastes del informe final. |

## Contrastes del script final

Todos unilaterales, α = 0,05, sin ajuste por comparaciones múltiples.

- **H1:** correlación de Spearman entre distancia (4 categorías) y puntaje de autocuidado 0–9.
- **H2:** prueba Z de dos proporciones (15–21 km frente a 5–10 km).
- **H3:** prueba exacta de McNemar (prevención frente a rehabilitación).
- **H4:** tres binomiales exactas contra 0,50 y regla conjunta de los tres temas.

## Datos

Por confidencialidad, **el repositorio no incluye la encuesta ni las bases con respuestas**. Para reproducir los resultados hace falta la carpeta del proyecto con esta estructura:

```
Encuesta (respuestas) (1).xlsx
etapa1_auditoria/Base_trabajo_Etapa1.xlsx
etapa3/                          (solo para la comparación con Python en etapa_R)
etapa_R/Base_trabajo_R.xlsx
etapa4_contrastes/datos/  y  etapa4_contrastes/tablas/
etapa5_informe_v2/datos/  y  etapa5_informe_v2/tablas/
```

## Cómo ejecutar

1. Instalar R 4.3 o superior y los paquetes:
   ```r
   install.packages(c("readxl", "dplyr", "tidyr", "stringr", "ggplot2", "writexl", "readr"))
   ```
2. Desde la carpeta `etapa5_informe_v2`:
   ```
   Rscript codigo/Informe_v3_H1_H4.R
   ```
   Las salidas van a `etapa5_informe_v2/v3/`. Las rutas se pueden cambiar con las variables de entorno `RUTA_ETAPA4`, `SALIDA_V3` y `GRAFICOS_V3`.

Probado con R 4.3.3 en Linux (locale UTF-8).
