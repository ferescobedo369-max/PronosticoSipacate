"""Viento horario de Open-Meteo (ECMWF) en los dos puntos del pronóstico, para corregir el promedio de dirección."""
import requests, pandas as pd
P = [(13.986783384338214, -91.22830959113942), (13.986783384338214, -91.11672306298306)]
r = []
for nombre, url, var in (("historico", "https://historical-forecast-api.open-meteo.com/v1/forecast", "wind_speed_10m,wind_direction_10m"),
                         ("previas", "https://previous-runs-api.open-meteo.com/v1/forecast", "wind_speed_10m,wind_direction_10m,wind_speed_10m_previous_day1,wind_direction_10m_previous_day1")):
    for i, (la, lo) in enumerate(P):
        for modelo in ("ecmwf_ifs", "ecmwf_ifs025"):
            try:
                x = requests.get(url, params=dict(latitude=la, longitude=lo, hourly=var, models=modelo, timezone="America/Guatemala",
                                                  start_date="2026-12-26", end_date="2026-12-28"), timeout=90)
                print(nombre, i, modelo, x.status_code)
                if x.ok:
                    d = pd.DataFrame(x.json()["hourly"]); d.insert(0, "punto", i); d.insert(0, "modelo", modelo); d.insert(0, "fuente", nombre); r.append(d)
            except Exception as e:
                print(nombre, i, modelo, type(e).__name__)
pd.concat(r).to_csv("openmeteo_puntos.csv", index=False)
