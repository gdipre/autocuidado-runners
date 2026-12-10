# Autocuidado en mujeres runners

Análisis estadístico en R de una encuesta a mujeres runners: limpieza y auditoría de datos, índice de autocuidado y contrastes de hipótesis (H1–H4).

Este repositorio contiene el informe final, la base de datos anónima de las 205 participantes y el código que produce todas las cifras, tablas y gráficos del informe.

📄 **Informe final:** [PDF](informe/Informe%20final.pdf) · [Word](informe/Informe%20final.docx)

## Estructura

| Archivo | Qué hace |
|---|---|
| `codigo/ejecutar_informe_final.R` | Punto de entrada: ejecuta los tres pasos en orden. |
| `codigo/01_preparacion_base.R` | Lee la base, la limpia y arma las variables de selección y analíticas, con controles de calidad. |
| `codigo/02_puntaje_autocuidado.R` | Puntaje de autocuidado (9 conductas, 0 a 9) y variables derivadas de las 205 participantes de la muestra analítica. |
| `codigo/03_contrastes_informe_final.R` | EDA y contrastes H1–H4; escribe tablas, gráficos y las cifras del informe. |
| `datos/Encuesta (respuestas) (1).xlsx` | Base anónima de las 205 participantes (una hoja). Ver [datos/LEEME.md](datos/LEEME.md). |
| `informe/` | Informe final en PDF y Word. |

## Contrastes

Todos unilaterales, α = 0,05, sin ajuste por comparaciones múltiples.

- **H1:** correlación de Spearman entre distancia habitual (5, 10, 15 y 21 km) y puntaje de autocuidado 0–9.
- **H2:** prueba Z de dos proporciones (15–21 km frente a 5–10 km).
- **H3:** prueba exacta de McNemar (prevención frente a rehabilitación).
- **H4:** tres binomiales exactas contra 0,50 y regla conjunta de los tres temas.

## Cómo ejecutar

1. Instalar R 4.3 o superior y los paquetes:
   ```r
   install.packages(c("readxl", "dplyr", "tidyr", "stringr", "ggplot2", "writexl", "readr"))
   ```
2. Desde la carpeta raíz del repositorio:
   ```
   Rscript codigo/ejecutar_informe_final.R
   ```

Las salidas quedan en `salidas/`:

- `tablas/*.csv`: tablas del informe.
- `tablas/valores_informe.csv`: cada cifra citada en el informe.
- `graficos/*.png`: gráficos.
- `Resultados_H1_H4.xlsx`: todas las tablas en un solo archivo.
- `log_preparacion.txt`: detalle del paso 1.

Para usar otras rutas, se pueden definir las variables de entorno `RUTA_ENCUESTA` y `SALIDA`.

Probado con R 4.3.3 en Linux (locale UTF-8).

## Datos y confidencialidad

La encuesta fue anónima. La base publicada incluye solo las 205 participantes del análisis y las preguntas que se usan en él. No tiene datos de contacto ni las preguntas sociodemográficas y de salud que no intervienen en el informe. Las salidas (`salidas/`) no se suben porque se regeneran al ejecutar el código.
