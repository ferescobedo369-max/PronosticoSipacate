"""Archivo de pronósticos ECMWF IFS (Open-Meteo Previous Runs): lo que se había pronosticado 24, 48 y 72 h
antes de cada hora. Entrega meses completos por consulta. Dato público, un archivo por mes, sin cifrar.

Para el día D a las 8:00:  hoy = pronosticado 24 h antes · mañana = 48 h antes · pasado mañana = 72 h antes.
Todas esas corridas empezaron antes de las 00:00 de D, así que ya existían a las 8:00: no hay datos del futuro.
Día 0 = D; se guardan 3 días en hora de Guatemala."""
import time
from collections import Counter

import numpy as np
import pandas as pd
import requests

import config as c
from redmet import ErrorValidacion

ESTADO = Counter()
DIR = c.BASE / "corridas"
INICIO = "2024-01-05"
URL = "https://previous-runs-api.open-meteo.com/v1/forecast"
AREA = [(13.987, -91.228), (13.987, -91.117)]      # los 2 puntos que usa main
GOLFO = (18.3, -94.3)                              # presión en el Golfo de México: empuje de los nortes
MODELOS = ["ecmwf_ifs", "ecmwf_ifs025"]
VARS = ["wind_speed_10m", "wind_direction_10m", "wind_speed_100m", "wind_direction_100m", "wind_gusts_10m",
        "temperature_2m", "pressure_msl", "shortwave_radiation", "cloud_cover"]


def ruta(mes):
    return DIR / f"ecmwf_{mes}.csv.gz"


def _uv(vel, dire):
    """Componentes hacia dónde va el viento: u = este, v = norte (tierra adentro)."""
    r = np.deg2rad(dire)
    return -vel * np.sin(r), -vel * np.cos(r)


def _pedir(ini, fin, lead, modelo, variables):
    pts, suf = AREA + [GOLFO], f"_previous_day{lead + 1}"
    p = {"latitude": ",".join(str(x[0]) for x in pts), "longitude": ",".join(str(x[1]) for x in pts),
         "hourly": ",".join(v + suf for v in variables), "models": modelo, "start_date": f"{ini:%Y-%m-%d}",
         "end_date": f"{fin:%Y-%m-%d}", "timezone": c.TZ, "wind_speed_unit": "kmh"}
    for i in range(3):
        try:
            r = requests.get(URL, params=p, timeout=120)
        except requests.RequestException as e:
            ESTADO[type(e).__name__] += 1
            continue
        ESTADO[f"HTTP {r.status_code}"] += 1
        if r.status_code == 429 and "minut" in r.text.lower():
            time.sleep(61)
            continue
        if not r.ok:
            try:
                ESTADO["motivo: " + str(r.json().get("reason"))[:150]] += 1
            except ValueError:
                pass
            if r.status_code < 500:
                return None
            time.sleep(5)
            continue
        idx = pd.date_range(ini, fin + pd.Timedelta(hours=23), freq="h")
        res = []
        for x in r.json():
            d = pd.DataFrame(x["hourly"])
            d.index = pd.to_datetime(d.pop("time"))
            d.columns = [k.split("_previous_day")[0] for k in d.columns]
            res.append(d.astype(float).reindex(idx).reindex(columns=VARS))
        return res
    return None


def tramo(ini, fin):
    """Pronósticos emitidos para los días D entre ini y fin (hoy, mañana y pasado mañana de cada uno)."""
    partes = []
    for lead in range(3):
        a, b = ini + pd.Timedelta(days=lead), fin + pd.Timedelta(days=lead)
        t = None
        for modelo in MODELOS:
            t = _pedir(a, b, lead, modelo, VARS)
            if t is not None and t[0][["wind_speed_10m", "wind_direction_10m"]].notna().all(axis=1).mean() > .5:
                ESTADO["modelo " + modelo] += 1
                break
            t = None
        if t is None:
            return None
        x = pd.DataFrame(index=t[0].index)
        for h in ("10m", "100m"):
            uv = [_uv(q[f"wind_speed_{h}"], q[f"wind_direction_{h}"]) for q in t[:2]]
            x[f"u{h[:-1]}"], x[f"v{h[:-1]}"] = (sum(q[k] for q in uv) / 2 for k in (0, 1))     # promedio VECTORIAL
            x[f"vel{h[:-1]}"] = (t[0][f"wind_speed_{h}"] + t[1][f"wind_speed_{h}"]) / 2
        for n, v in (("raf", "wind_gusts_10m"), ("temp", "temperature_2m"), ("pres", "pressure_msl"),
                     ("rad", "shortwave_radiation"), ("nube", "cloud_cover")):
            x[n] = (t[0][v] + t[1][v]) / 2
        x["dpres"] = t[2]["pressure_msl"] - x["pres"]
        x = x.round(2).rename_axis("fecha").reset_index()
        partes.append(x.assign(corrida=x["fecha"].dt.normalize() - pd.Timedelta(days=lead)))
    d = pd.concat(partes)
    falta = d["u10"].isna().groupby(d["corrida"]).sum()
    return d[d["corrida"].isin(falta.index[falta <= 3])]


def actualizar(hasta, maximo=None):
    """Baja los días que falten, mes por mes. Devuelve las fechas no disponibles."""
    DIR.mkdir(exist_ok=True)
    faltan = []
    for mes in pd.period_range(INICIO, hasta, freq="M"):
        dias = pd.date_range(max(mes.start_time, pd.Timestamp(INICIO)), min(mes.end_time.normalize(), hasta))
        v = pd.read_csv(ruta(mes), parse_dates=["fecha", "corrida"]) if ruta(mes).exists() else None
        pedir = [d for d in dias if v is None or d not in set(v["corrida"])]
        if maximo:
            pedir = [d for d in pedir if d > hasta - pd.Timedelta(days=maximo)]
        if not pedir:
            continue
        n = tramo(min(pedir), max(pedir))
        if n is not None:
            n = n[n["corrida"].isin(pedir)]
            pd.concat([z for z in (v, n) if z is not None]).sort_values(["corrida", "fecha"]).to_csv(ruta(mes), index=False)
        ok = 0 if n is None else n["corrida"].nunique()
        faltan += [f"{d:%Y-%m-%d}" for d in pedir if n is None or d not in set(n["corrida"])]
        print(f"{mes}: {ok} de {len(pedir)} días. {dict(ESTADO)}", flush=True)
        if n is None and any(k.startswith("HTTP 4") for k in ESTADO):
            break
    return faltan


def leer():
    f = sorted(DIR.glob("ecmwf_*.csv.gz"))
    if not f:
        raise ErrorValidacion("No hay pronósticos archivados: correr primero la orden `corridas`.")
    return pd.concat([pd.read_csv(x, parse_dates=["fecha", "corrida"]) for x in f]).reset_index(drop=True)
