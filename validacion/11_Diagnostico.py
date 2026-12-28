"""¿El calibrado queda por debajo? Sesgo medio (calibrado − medido) según la fuerza del viento. Solo agregados."""
import numpy as np
import pandas as pd

import config as c
import mos
from seguro import correr

CAL = "Estaciones + ECMWF"


def main():
    obs = mos.observado()
    bases, datos = mos.ajustar_estaciones(obs), mos.preparar(obs)
    t = mos.validar(datos, obs, bases)
    t = t[(t["corrida"] >= mos.EXAMEN) & (t["lead"] == 0) & t["hora"].between(9, 17)].copy()
    t["nom"] = t["estacion"].map({e: i["nombre"] for e, i in c.ESTACIONES.items()})
    for n, k in ((CAL, "cal"), ("ECMWF original", "ecm")):
        t[f"s_{k}"] = t[f"{n}|vel"] - t["y_vel"]
        t[f"d_{k}"] = (mos.rumbo_de(t[f"{n}|u"], t[f"{n}|v"]) - t["y_dir"] + 180) % 360 - 180
    col = ["s_cal", "s_ecm", "d_cal", "d_ecm"]
    print("Nov-dic por estación"); print(t.groupby("nom")[col].mean().round(1).to_string())
    print("% de horas por debajo de lo medido:", (100 * (t["s_cal"] < 0).groupby(t["nom"]).mean()).round(0).to_dict())
    dia = t.groupby(["nom", "corrida"])["y_vel"].transform("mean")
    t["fuerza"] = dia.groupby(t["nom"]).transform(lambda x: pd.qcut(x, 3, labels=["flojo", "normal", "fuerte"]).astype(str))
    print("Por fuerza del día"); print(t.groupby(["fuerza", "nom"])[col[:2]].mean().round(1).to_string())
    for d in ("2026-12-25", "2026-12-26", "2026-12-27"):
        q = t[t["corrida"] == d]
        print(d, "9-17 h"); print(q.groupby("nom")[col].mean().round(1).assign(horas=q.groupby("nom").size()).to_string())
        v = q[q["hora"].between(*c.VENTANA)]
        print(d, "12-16 h"); print(v.groupby("nom")[col].mean().round(1).to_string())
    # el promedio de 3 estaciones contra cada una
    m = t.groupby(["corrida", "hora"])[f"{CAL}|vel"].transform("mean") - t["y_vel"]
    print("Línea promedio de las 3 menos cada estación:", m.groupby(t["nom"]).mean().round(1).to_dict())


if __name__ == "__main__":
    correr(main)
