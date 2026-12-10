# Datos

`Encuesta (respuestas) (1).xlsx` tiene una sola hoja (`Datos_205`) con las respuestas de las **205 participantes** de la muestra analítica, que son las que usa el informe final. La encuesta fue anónima: la base no tiene nombres, correos, teléfonos ni otros datos de contacto.

- **Filas:** una por participante (205).
- **`ID`:** identificador de registro (R + número de fila en la planilla original de respuestas). Identifica registros, no personas.
- **Columnas:** solo las 31 preguntas del formulario que intervienen en el análisis. Las demás preguntas (datos sociodemográficos, antecedentes de salud, IMC y otras que no se usan en el informe) no se publican. El código las crea vacías al leer la base.
- **Valores:** tal como se respondieron en el formulario. Solo se cambiaron los saltos de línea de Windows por saltos simples. No hay correcciones, imputaciones ni recodificaciones: todo eso lo hace el código.

## Variables

| Variable | Pregunta del formulario |
|---|---|
| `ID` | Identificador de registro |
| `marca_temporal` | Marca temporal |
| `F_antiguedad` | ¿Hace cuánto tiempo corrés de forma regular? |
| `apto_fisico` | ¿Tenés tu apto físico al día? |
| `P02_planifica` | 2) ¿PLANIFICÁS TU ENTRENAMIENTO? |
| `P03_dist_habitual` | 3) ¿QUÉ DISTANCIA CORRÉS REGULARMENTE EN LAS COMPETENCIAS? |
| `P10_acompanamiento` | 10) ¿TENÉS ALGÚN TIPO DE ACOMPAÑAMIENTO Y SUPERVISIÓN CON PROFESIONALES DE LA SALUD PARA REALIZAR LA ACTIVIDAD DEPORTIVA? |
| `P11_prof_acomp` | 11) SI LA RESPUESTA ES AFIRMATIVA, ¿CUÁL O CUÁLES? |
| `P13_kinesiologo` | 13) ¿CON CUÁL/CUÁLES PROFESIONALES PREVENÍS Y/0 REHABILITÁS LESIONES? [Kinesiólogo] |
| `P13_psicologo` | 13) ¿CON CUÁL/CUÁLES PROFESIONALES PREVENÍS Y/0 REHABILITÁS LESIONES? [Psicólogo] |
| `P13_nutricionista` | 13) ¿CON CUÁL/CUÁLES PROFESIONALES PREVENÍS Y/0 REHABILITÁS LESIONES? [Nutricionista] |
| `P13_psiquiatria` | 13) ¿CON CUÁL/CUÁLES PROFESIONALES PREVENÍS Y/0 REHABILITÁS LESIONES? [Psiquiatría] |
| `P13_medico` | 13) ¿CON CUÁL/CUÁLES PROFESIONALES PREVENÍS Y/0 REHABILITÁS LESIONES? [Médico deportólogo/traumatólogo/clínico] |
| `P13_prof_ef` | 13) ¿CON CUÁL/CUÁLES PROFESIONALES PREVENÍS Y/0 REHABILITÁS LESIONES? [Profesor de Educación Física especialista en running] |
| `P13_otro` | 13) ¿CON CUÁL/CUÁLES PROFESIONALES PREVENÍS Y/0 REHABILITÁS LESIONES? [Otro:] |
| `P13_ninguno` | 13) ¿CON CUÁL/CUÁLES PROFESIONALES PREVENÍS Y/0 REHABILITÁS LESIONES? [Ninguno] |
| `P14_lesion` | 14) ¿TUVISTE ALGUNA LESIÓN COMO CONSECUENCIA DEL ENTRENAMIENTO Y/O CARRERA? |
| `P16_medidas` | 16) ¿TOMÁS MEDIDAS PARA PREVENIR LESIONES? |
| `P17_medidas_cuales` | 17) SI LA RESPUESTA FUE AFIRMATIVA, ¿CUÁLES? Seleccioná todas las que consideres: |
| `P18_fuente_info` | 18) ¿DE DÓNDE OBTUVISTE LA INFORMACIÓN SOBRE PREVENCIÓN DE LESIONES? |
| `P19_trabaja_con` | 19) ¿TRABAJÁS CON ALGUNOS DE ESTOS PROFESIONALES EN TORNO A TU PRÁCTICA DEPORTIVA? |
| `P20_salud_mental` | 20) ¿TRABAJÁS EN TU SALUD MENTAL? |
| `P21_con_quien` | 21) SI TU RESPUESTA ES AFIRMATIVA, ¿CON QUIÉN O QUIÉNES? |
| `P24_hidratacion` | 24) ¿PLANIFICÁS ANTES, DURANTE Y DESPUÉS EN LOS ENTRENAMIENTOS/CARRERAS? [Hidratación] |
| `P24_alimentacion` | 24) ¿PLANIFICÁS ANTES, DURANTE Y DESPUÉS EN LOS ENTRENAMIENTOS/CARRERAS? [Alimentación] |
| `P24_suplementos` | 24) ¿PLANIFICÁS ANTES, DURANTE Y DESPUÉS EN LOS ENTRENAMIENTOS/CARRERAS? [Suplementos deportivos] |
| `P26_indicado_por` | 26) EL SUPLEMENTO DEPORTIVO, ¿POR QUIÉN FUE INDICADO? |
| `F_edad_v23` | Edad 2 |
| `F_fin_v23` | ¿Con qué finalidad entrenás? |
| `F_tipo_v23` | ¿En qué tipo de carreras te inscribís con mayor frecuencia? |
| `F_dist_v23` | ¿Qué distancias corrés? 2 |
| `F_km_v23` | ¿Cuántos km entrenás por semana? 2 |
