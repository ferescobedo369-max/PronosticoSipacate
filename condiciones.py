"""Corre el modelo calibrado (rama validacion, solo lectura) para las corridas de los últimos días.
Guarda solo pronósticos y probabilidades, igual que prueba_diaria en validacion. No imprime lecturas."""
import os, sys, traceback
from pathlib import Path
sys.path.insert(0, "v/validacion")
import numpy as np, pandas as pd, requests
P = [(13.986783384338214, -91.22830959113942), (13.986783384338214, -91.11672306298306)]
VAR = ["temperature_2m", "wind_speed_10m", "wind_speed_100m", "wind_direction_10m", "wind_direction_100m", "wind_gusts_10m", "rain"]
DESDE, HASTA = "2026-12-28", "2027-01-01"
CORRIDAS = ["2026-12-28", "2026-12-29", "2026-12-30"]


def openmeteo():
    """Valores de cada punto: sirven para promediar bien la dirección al dibujar."""
    r = []
    for i, (la, lo) in enumerate(P):
        x = requests.get("https://api.open-meteo.com/v1/forecast", timeout=90, params=dict(latitude=la, longitude=lo, hourly=",".join(VAR),
                         models="ecmwf_ifs", timezone="America/Guatemala", wind_speed_unit="kmh", start_date=DESDE, end_date=HASTA))
        x.raise_for_status()
        d = pd.DataFrame(x.json()["hourly"]); d["punto"] = i; r.append(d)
    d = pd.concat(r); d.to_csv("openmeteo_actual.csv", index=False)
    print("Open-Meteo:", len(d), "filas,", int(d["wind_speed_10m"].isna().sum()), "vacías")


def main():
    openmeteo()
    import mos, redmet
    a, b = (redmet.leer(e) for e in (75, 8))       # La Joya y San Antonio EV
    print("Últimas lecturas:", a.index.max(), b.index.max())
    j = a[["dir"]].join(b[["dir"]], rsuffix="_b", how="inner")
    eq = (j["dir"] == j["dir_b"]) & (j["dir"] % 360 > 0)
    cop = eq & (eq.groupby((~eq).cumsum()).transform("sum") >= 4)      # 4 o más direcciones seguidas idénticas: relleno
    horas = cop[cop].index.floor("h").tz_localize(None).unique()
    print("Horas de La Joya copiadas de San Antonio EV:", len(horas), "· en los últimos 3 días:", int((horas >= DESDE).sum()))
    obs = mos.observado()
    obs[75].loc[obs[75].index.isin(horas)] = np.nan
    mod = mos.cargar("titular")
    print("Modelo ajustado hasta", mod["hasta"], "·", mod["metodo"])
    dat = mos.preparar(obs)
    r = pd.concat([mos.predecir(mod, dat, pd.Timestamp(k)) for k in CORRIDAS])
    r["rlo"], r["rhi"] = mod["rango"].reindex(pd.MultiIndex.from_frame(r[["estacion", "hora"]])).to_numpy().T
    r.round(4).to_csv("condiciones_actual.csv", index=False)
    print(r.groupby(["corrida", "lead"]).size().to_string())


try:
    main()
except Exception as e:
    print("ERROR", type(e).__name__, [(x.filename.split("/")[-1], x.lineno) for x in traceback.extract_tb(e.__traceback__)][-5:]); sys.exit(1)
