"""Probabilidad de viento favorable con el ensamble ECMWF IFS (Open-Meteo)."""
import os
import re

import pandas as pd
import requests

import config as c
from metricas import favorable


def descargar():
    """Tabla horaria de 3 días: prob_favorable (%), miembros, vel_p50, raf_p90. None si no responde."""
    clave = os.environ.get("OPENMETEO_APIKEY", "").strip()
    for url, usa_clave in c.ENSAMBLE_URLS:
        if usa_clave and not clave:
            continue
        for modelo in c.ENSAMBLE_MODELOS:
            p = {"latitude": c.PUNTO[0], "longitude": c.PUNTO[1], "models": modelo, "forecast_days": 3,
                 "hourly": "wind_direction_10m,wind_speed_10m,wind_gusts_10m",
                 "timezone": c.TZ, "wind_speed_unit": "kmh"}
            if usa_clave:
                p["apikey"] = clave
            try:
                r = requests.get(url, params=p, timeout=60)
                h = r.json().get("hourly") if r.ok else None
            except (requests.RequestException, ValueError):
                h = None
            if not h:
                continue
            d = pd.DataFrame(h)
            t = pd.DatetimeIndex(pd.to_datetime(d.pop("time"))).tz_localize(c.TZ)
            def var(v):
                return d[[x for x in d if re.match(v + r"(_member\d+)?(_|$)", x)]].astype(float)
            dire = var("wind_direction_10m").dropna(axis=1, how="all")
            if dire.shape[1] < 10:
                continue
            ok = dire.notna().sum(axis=1)
            s = pd.DataFrame({"prob_favorable": (100 * favorable(dire).sum(axis=1) / ok).round(1), "miembros": ok,
                              "vel_p50": var("wind_speed_10m").quantile(.5, axis=1).round(1),
                              "raf_p90": var("wind_gusts_10m").quantile(.9, axis=1).round(1)})
            s.index = t
            print(f"Ensamble: modelo {modelo}, {dire.shape[1]} miembros, {len(s)} horas.")
            return s[ok.to_numpy() > 0]
    print("Ensamble: ninguna combinación de servidor y modelo respondió.")
    return None


def guardar(s, dia):
    c.RESULTADOS.mkdir(exist_ok=True)
    s.rename_axis("fecha").to_csv(c.RESULTADOS / f"prob_{dia:%Y%m%d}.csv")
