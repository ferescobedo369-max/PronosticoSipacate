"""Corre el modelo calibrado (rama validacion, solo lectura) para el 26, 27 y 28 de diciembre y para el 29 al 31.
Guarda solo pronósticos y probabilidades, igual que prueba_diaria en validacion. No imprime lecturas."""
import os, sys, traceback
from pathlib import Path
sys.path.insert(0, "v/validacion")
import numpy as np, pandas as pd, requests
P = [(13.986783384338214, -91.22830959113942), (13.986783384338214, -91.11672306298306)]
VAR = ["temperature_2m", "wind_speed_10m", "wind_speed_100m", "wind_direction_10m", "wind_direction_100m", "wind_gusts_10m", "rain"]
NUEVA = pd.Timestamp("2026-12-29")


def openmeteo():
    r = []
    for i, (la, lo) in enumerate(P):
        x = requests.get("https://api.open-meteo.com/v1/forecast", timeout=90, params=dict(latitude=la, longitude=lo, hourly=",".join(VAR),
                         models="ecmwf_ifs", timezone="America/Guatemala", wind_speed_unit="kmh", start_date="2026-12-29", end_date="2026-12-31"))
        x.raise_for_status()
        d = pd.DataFrame(x.json()["hourly"]); d["punto"] = i; r.append(d)
    d = pd.concat(r); d.to_csv("openmeteo_29_31.csv", index=False)
    print("Open-Meteo 29-31:", len(d), "filas,", int(d["wind_speed_10m"].isna().sum()), "vacías")
    g = d.groupby("time")[VAR].mean()          # mismo promedio con que aprendió el modelo
    g.columns = [f"{k}_mean" for k in g]
    g.index = [f"{t.replace('T', ' ')}:00-06:00" for t in g.index]
    p = Path(os.environ["DIR_PRONOSTICOS"]) / f"{NUEVA:%Y%m%d}"; p.mkdir(exist_ok=True)
    g.rename_axis("date").to_csv(p / f"Area_forecast_mean_median_{NUEVA:%Y%m%d}.csv")


def main():
    openmeteo()
    import mos
    obs = mos.observado()
    j = obs[75]                                 # La Joya: lecturas de relleno copiadas de San Antonio EV
    j.loc[(j.index >= "2026-12-28 10:00") | ((j.index >= "2026-11-09") & (j.index < "2026-11-28"))] = np.nan
    mod = mos.cargar("titular")
    print("Modelo ajustado hasta", mod["hasta"], "·", mod["metodo"])
    dat = mos.preparar(obs)
    r = pd.concat([mos.predecir(mod, dat, pd.Timestamp(2026, 12, k)) for k in (25, 26, 27, 28, 29)])
    r.round(4).to_csv("condiciones.csv", index=False)
    print(r.groupby(["corrida", "lead"]).size().to_string())


try:
    main()
except Exception as e:
    print("ERROR", type(e).__name__, [(x.filename.split("/")[-1], x.lineno) for x in traceback.extract_tb(e.__traceback__)][-5:]); sys.exit(1)
