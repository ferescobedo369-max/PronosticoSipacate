"""¿Cuánto se puede fallar? Margen de la dirección en grados y fallas según la probabilidad. Solo agregados.
Usa todos los pronósticos hechos hacia adelante (abr-may y nov-dic 2026), 3 días."""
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
    t = t[t["hora"].isin(mos.HORAS_EVAL)].copy()
    t["e"] = ((mos.rumbo_de(t[f"{CAL}|u"], t[f"{CAL}|v"]) - t["y_dir"] + 180) % 360 - 180).abs()
    ex = t["corrida"] >= mos.EXAMEN
    def margen(z):
        return z.groupby(["estacion", "hora"])["e"].agg(tipico="median", m80=lambda x: x.quantile(.8), m90=lambda x: x.quantile(.9),
                                                       dentro45=lambda x: 100 * (x <= 45).mean(), n="size")
    # ¿el margen se cumple en días que no se usaron para calcularlo?
    a = margen(t[~ex])
    q = a.reindex(pd.MultiIndex.from_frame(t.loc[ex, ["estacion", "hora"]]))
    print("Margen de abr-may aplicado a nov-dic: contiene", round(100 * (t.loc[ex, "e"].to_numpy() <= q["m80"].to_numpy()).mean()), "% (ideal 80) y",
          round(100 * (t.loc[ex, "e"].to_numpy() <= q["m90"].to_numpy()).mean()), "% (ideal 90)")
    m = margen(t[ex]).round(0).astype(int)
    m.reset_index().to_csv(c.RESULTADOS / "margen_direccion.csv", index=False)
    nom = {e: i["nombre"] for e, i in c.ESTACIONES.items()}
    print("MARGEN EN GRADOS, nov-dic"); print(m[m.index.get_level_values(1) >= 11].rename(index=nom).to_string())
    v = t[ex & t["hora"].between(*c.VENTANA)]
    print("Ventana, por día de pronóstico"); print(v.groupby("lead")["e"].describe(percentiles=[.5, .8, .9])[["mean", "50%", "80%", "90%"]].round(0).to_string())
    print("Ventana, por estación"); print(v.groupby("estacion")["e"].describe(percentiles=[.5, .8, .9])[["mean", "50%", "80%", "90%"]].rename(index=nom).round(0).to_string())
    for n, z in (("nov-dic", v), ("todo", t[t["hora"].between(*c.VENTANA)])):
        b = pd.cut(z[f"{CAL}|p"], [0, .6, .7, .8, .9, .95, 1.001], right=False)
        r = z.groupby(b, observed=True).agg(p_media=(f"{CAL}|p", "mean"), fue_favorable=("y_fav", "mean"), horas=("y_fav", "size"),
                                           fallas=("y_fav", lambda x: int((x == 0).sum())), dias=("corrida", "nunique"),
                                           error_medio=("e", "mean"), m80=("e", lambda x: x.quantile(.8)))
        print(f"FALLAS SEGÚN LA PROBABILIDAD, ventana, {n}"); print(r.round(2).to_string())
        if n == "nov-dic":
            r.reset_index(drop=True).round(3).to_csv(c.RESULTADOS / "fallas_por_probabilidad.csv", index=False)


if __name__ == "__main__":
    correr(main)
