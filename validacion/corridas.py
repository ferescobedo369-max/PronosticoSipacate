"""Pronósticos ECMWF ya guardados por main (2_Results). No descarga nada.
Cada archivo es la corrida de la madrugada, con 3 días: 0 = hoy, 1 = mañana y 2 = pasado mañana."""
import numpy as np
import pandas as pd

import config as c
import metricas

INICIO = c.INICIO_PRONOSTICOS


def _uv(vel, dire):
    """Componentes hacia dónde va el viento: u = este, v = norte (tierra adentro)."""
    r = np.deg2rad(dire)
    return -vel * np.sin(r), -vel * np.cos(r)


def leer(desde=None):
    res = []
    for p in sorted(c.PRONOSTICOS.glob("2*/Area_forecast_mean_median_*.csv")):
        dia = pd.Timestamp(p.parent.name)
        if desde is not None and dia < desde:
            continue
        d = pd.read_csv(p)
        t = pd.DatetimeIndex(pd.to_datetime(d["date"], utc=True)).tz_convert(c.TZ).tz_localize(None)
        x = pd.DataFrame({"fecha": t, "corrida": dia, "raf": d["wind_gusts_10m_mean"], "temp": d["temperature_2m_mean"],
                          "lluvia": d["rain_mean"]})
        for h in ("10", "100"):
            x[f"vel{h}"] = d[f"wind_speed_{h}m_mean"]
            x[f"u{h}"], x[f"v{h}"] = _uv(d[f"wind_speed_{h}m_mean"], d[f"wind_direction_{h}m_mean"])
        res.append(x)
    return pd.concat(res, ignore_index=True)


def dias_sin_pronostico(ini, fin):
    """Estructura vacía de pronósticos: para ajustar el modelo que solo usa estaciones."""
    d = pd.date_range(ini, fin, freq="D")
    x = pd.DataFrame({"corrida": np.repeat(d, 72)})
    x["fecha"] = x["corrida"] + pd.to_timedelta(np.tile(np.arange(72), len(d)), unit="h")
    for k in ("raf", "temp", "vel10", "u10", "v10", "vel100", "u100", "v100"):
        x[k] = np.nan
    return x
