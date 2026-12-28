"""Archivo de corridas ECMWF IFS (Open-Meteo Single Runs): la de las 00 UTC de cada día, tal como se emitió.
Es la que está disponible a las 8:00 de Guatemala. Dato público: se guarda sin cifrar, un archivo por mes.
Día 0 = fecha de la corrida; se guardan 3 días (0, 1 y 2) en hora de Guatemala."""
import os
import time

import numpy as np
import pandas as pd
import requests

import config as c
from redmet import ErrorValidacion

DIR = c.BASE / "corridas"
INICIO = "2024-03-14"
URL = "https://single-runs-api.open-meteo.com/v1/forecast"
AREA = [(13.987, -91.228), (13.987, -91.117)]      # los 2 puntos que usa main
GOLFO = (18.3, -94.3)                              # presión en el Golfo de México: empuje de los nortes
VARS = ["wind_speed_10m", "wind_direction_10m", "wind_speed_100m", "wind_direction_100m", "wind_gusts_10m",
        "temperature_2m", "pressure_msl", "shortwave_radiation", "cloud_cover"]


def ruta(mes):
    return DIR / f"ecmwf_{mes}.csv.gz"


def _uv(vel, dire):
    """Componentes hacia dónde va el viento: u = este, v = norte (tierra adentro)."""
    r = np.deg2rad(dire)
    return -vel * np.sin(r), -vel * np.cos(r)


def bajar(dia):
    """Una corrida → tabla de 72 h, con promedio VECTORIAL de los 2 puntos. None si no existe."""
    pts = AREA + [GOLFO]
    p = {"latitude": ",".join(str(x[0]) for x in pts), "longitude": ",".join(str(x[1]) for x in pts),
         "hourly": ",".join(VARS), "models": "ecmwf_ifs", "run": f"{dia:%Y-%m-%d}T00:00", "forecast_days": 5,
         "timezone": c.TZ, "wind_speed_unit": "kmh"}
    for i in range(5):
        try:
            r = requests.get(URL, params=p, timeout=60)
        except requests.RequestException:
            time.sleep(5 * (i + 1))
            continue
        if r.status_code == 429:
            time.sleep(65)
            continue
        if r.status_code >= 500:
            time.sleep(5 * (i + 1))
            continue
        if not r.ok:
            return None
        j = r.json()
        break
    else:
        return None
    ini = pd.Timestamp(f"{dia:%Y-%m-%d}")
    t = [pd.DataFrame(x["hourly"]).assign(time=lambda d: pd.to_datetime(d["time"])).set_index("time")
         .reindex(pd.date_range(ini, periods=72, freq="h")).astype(float) for x in j]
    a = pd.DataFrame(index=t[0].index)
    for h in ("10m", "100m"):
        uv = [_uv(x[f"wind_speed_{h}"], x[f"wind_direction_{h}"]) for x in t[:2]]
        a[f"u{h[:-1]}"], a[f"v{h[:-1]}"] = (sum(q[k] for q in uv) / 2 for k in (0, 1))
        a[f"vel{h[:-1]}"] = (t[0][f"wind_speed_{h}"] + t[1][f"wind_speed_{h}"]) / 2
    for n, v in (("raf", "wind_gusts_10m"), ("temp", "temperature_2m"), ("pres", "pressure_msl"),
                 ("rad", "shortwave_radiation"), ("nube", "cloud_cover")):
        a[n] = (t[0][v] + t[1][v]) / 2
    a["dpres"] = t[2]["pressure_msl"] - a["pres"]
    if a[["u10", "v10"]].isna().any(axis=1).sum() > 3:
        return None
    return a.round(2).rename_axis("fecha").reset_index().assign(corrida=f"{dia:%Y-%m-%d}")


def actualizar(hasta, maximo=2000):
    """Baja las corridas que falten. Devuelve las fechas que no se pudieron bajar."""
    DIR.mkdir(exist_ok=True)
    faltan, n = [], 0
    for mes in pd.period_range(INICIO, hasta, freq="M"):
        v = pd.read_csv(ruta(mes)) if ruta(mes).exists() else pd.DataFrame(columns=["corrida"])
        dias = pd.date_range(max(mes.start_time, pd.Timestamp(INICIO)), min(mes.end_time.normalize(), hasta))
        nuevas = []
        for d in dias:
            if f"{d:%Y-%m-%d}" in set(v["corrida"]) or n >= maximo:
                continue
            x = bajar(d)
            n += 1
            if x is None:
                faltan.append(f"{d:%Y-%m-%d}")
            else:
                nuevas.append(x)
            time.sleep(.25)
        if nuevas:
            pd.concat([z for z in [v, *nuevas] if len(z)]).sort_values(["corrida", "fecha"]).to_csv(ruta(mes), index=False)
        if len(dias):
            print(f"{mes}: {len(dias)} días, {len(nuevas)} corridas nuevas", flush=True)
    return faltan


def leer():
    f = sorted(DIR.glob("ecmwf_*.csv.gz"))
    if not f:
        raise ErrorValidacion("No hay corridas guardadas: correr primero la orden `corridas`.")
    d = pd.concat([pd.read_csv(x) for x in f])
    d["fecha"], d["corrida"] = pd.to_datetime(d["fecha"]), pd.to_datetime(d["corrida"])
    return d.reset_index(drop=True)
