"""Configuración de la validación (rama `validacion`). Todo lo ajustable está aquí."""
import os
from pathlib import Path

BASE = Path(__file__).resolve().parent
DATOS = BASE / "datos"              # lecturas CIFRADAS, un archivo por estación y mes
RESULTADOS = BASE / "resultados"    # solo métricas agregadas y probabilidad (público)
# Los pronósticos se siguen guardando en main: el workflow baja main aparte y pone aquí la ruta.
PRONOSTICOS = Path(os.environ.get("DIR_PRONOSTICOS") or BASE.parent / "2_Results")

TZ = "America/Guatemala"
ESTACIONES = {
    75: {"nombre": "La Joya", "color": "#e97132"},
    4:  {"nombre": "Bonanza", "color": "#0f9ed5"},
    8:  {"nombre": "San Antonio EV", "color": "#a02b93"},
}
INICIO_HISTORICO = "2022-01"
INICIO_PRONOSTICOS = "2026-03-01"

# --- Formato de REDMET, según la fase 0 del 27-dic-2026 (La Joya, 7 días). None = sin confirmar. ---
FECHA_EN = "local"          # "local" (hora de Guatemala) o "utc"
VEL_UNIDAD = "kmh"        # "kmh" o "ms"
DIR_DE_DONDE_VIENE = True  # True = convención meteorológica; False = hacia dónde va

# --- Criterios ---
FAVORABLE = (90.0, 270.0)     # de dónde viene (grados)
VENTANA = (12, 16)            # horas 12 a 16 inclusive, igual que 6_Alertas_Telegram.py
VENTANA_BUFFER = (12.5, 15.5)  # zona buffer, 0–8 km
LIMITE_VEL = 15.0             # km/h a 10 m
BRISA_DESDE, BRISA_HASTA, BRISA_SOSTENIDA = 6, 18, 3   # horas; 3 h favorables seguidas
MIN_HORAS = 3                 # mínimo de horas con dato en la ventana para calificar un día
GV_DESFASE, GV_ERROR_DIR, GV_HORAS_MAL = 2, 60.0, 2    # gran variación
HORAS_SIN_DATOS = 3
PROB_ALTA, PROB_MEDIA, ACIERTO_ALTO = 80.0, 50.0, 80.0

# --- API ---
REDMET_BASE = "https://redmet.icc.org.gt/ws/"
PUNTO = (13.987, -91.172)     # centro de los 2 puntos que usa el pronóstico de main
# (servidor, ¿usa clave?) y nombres posibles del modelo: se usa el primero que responda con miembros.
ENSAMBLE_URLS = [("https://customer-ensemble-api.open-meteo.com/v1/ensemble", True),
                 ("https://ensemble-api.open-meteo.com/v1/ensemble", False)]
ENSAMBLE_MODELOS = ["ecmwf_ifs025", "ecmwf_ifs025_ensemble"]
