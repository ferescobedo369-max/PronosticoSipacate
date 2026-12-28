# Validación del pronóstico de viento

Compara el pronóstico ECMWF que guarda `main` con 3 estaciones REDMET. Vive solo en la rama `validacion` y envía solo al chat personal.

## Cómo se corre
Editar en GitHub, dentro de esta rama, uno de estos archivos y guardar el cambio:

- `ORDEN.txt`: escribir `formato`, `descargar`, `analizar` o `calibrar` (en ese orden la primera vez). `calibrar` evalúa la versión calibrada; está en prueba y no cambia el pronóstico ni la decisión.
- `CORRER_DIARIA.txt`: cualquier cambio lanza la imagen diaria. Por la mañana evalúa la ventana de ayer y sugiere la decisión de hoy; después de las 17:00, evalúa hoy y sugiere la de mañana.

Si la palabra ya era la misma, agregar o quitar una línea en blanco para que haya un cambio.

## Reglas
- Las lecturas se guardan cifradas (`datos/*.csv.enc`), un archivo por estación y mes.
- Los registros de Actions son públicos: ningún script imprime lecturas.
- `CLAVE_DATOS` no se puede recuperar. Si se pierde, hay que descargar todo otra vez.
