"""Ejecuta un script sin que un error muestre datos: los registros de Actions son públicos."""
import sys
import traceback

from redmet import ErrorValidacion


def correr(main):
    try:
        main()
    except ErrorValidacion as e:
        print(f"ERROR: {e}")
        sys.exit(1)
    except Exception as e:     # solo tipo y lugar, nunca el texto del error (podría traer lecturas)
        t = traceback.extract_tb(e.__traceback__)
        print(f"ERROR {type(e).__name__} en " + " > ".join(f"{x.filename.split('/')[-1]}:{x.lineno}" for x in t[-4:]))
        sys.exit(1)
