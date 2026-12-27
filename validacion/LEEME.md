# Validación del pronóstico de viento

Compara el pronóstico ECMWF que guarda `main` con 3 estaciones REDMET. Vive solo en la rama `validacion` y envía solo al chat personal.

## Cómo se corre
Editar en GitHub, dentro de esta rama, uno de estos archivos y guardar el cambio:

- `ORDEN.txt`: escribir `formato`, `descargar` o `analizar` (en ese orden la primera vez).
- `CORRER_DIARIA.txt`: cualquier cambio lanza la imagen diaria.

Si la palabra ya era la misma, agregar o quitar una línea en blanco para que haya un cambio.

## Reglas
- Las lecturas se guardan cifradas (`datos/*.csv.enc`), un archivo por estación y mes.
- Los registros de Actions son públicos: ningún script imprime lecturas.
- `CLAVE_DATOS` no se puede recuperar. Si se pierde, hay que descargar todo otra vez.
