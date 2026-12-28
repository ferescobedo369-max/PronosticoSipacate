# Validación del pronóstico de viento

Compara el pronóstico ECMWF que guarda `main` con 3 estaciones REDMET. Vive solo en la rama `validacion` y envía solo al chat personal.

## Cómo se corre
Editar en GitHub, dentro de esta rama, uno de estos archivos y guardar el cambio:

- `ORDEN.txt`: escribir `formato`, `descargar`, `analizar` o `entrenar` (en ese orden la primera vez).
- `CORRER_DIARIA.txt`: cualquier cambio lanza la imagen diaria. Por la mañana evalúa la ventana de ayer y sugiere la decisión de hoy; después de las 17:00, evalúa hoy y sugiere la de mañana.

Si la palabra ya era la misma, agregar o quitar una línea en blanco para que haya un cambio.

## Reglas
- Las lecturas se guardan cifradas (`datos/*.csv.enc`), un archivo por estación y mes.
- Los registros de Actions son públicos: ningún script imprime lecturas.
- `CLAVE_DATOS` no se puede recuperar. Si se pierde, hay que descargar todo otra vez.

## Pronóstico calibrado
Une las lecturas de las estaciones desde 2022 con el pronóstico ECMWF que guarda `main`. Examen de nov-dic 2026 en `resultados/mos_evaluacion.csv` y `mos_mejora.csv`.

- Cada mañana se guarda lo pronosticado antes de que ocurra (`resultados/prueba_diaria/`).
- Cada 28 días se ajusta una versión nueva, que reemplaza a la actual solo si tuvo menos error en los días de competencia.
- Durante la prueba no volver a correr `entrenar`: reinicia el modelo.

Para hacerlo oficial se propone: 30 días de prueba con menos error que el ECMWF original y que la climatología, y visto bueno del ICC.
