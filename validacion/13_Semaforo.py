"""Comprueba el semáforo de las 8:00 con días que no conoció. Solo agregados."""
import numpy as np
import pandas as pd
from sklearn.metrics import roc_auc_score

import config as c
import mos
import semaforo as s
from seguro import correr


def main():
    obs = mos.observado()
    bases, datos = mos.ajustar_estaciones(obs), mos.preparar(obs)
    t = mos.validar(datos, obs, bases)
    r = s.con_ayer(s.tabla_dia(t, datos))
    r = r[r["horas"] >= 4].reset_index(drop=True)
    r["y"], r["riesgo"] = s.dificil(r), np.nan
    for i, ini in enumerate(mos.BLOQUES[:-1]):
        ent, k = r[r["corrida"] < ini], (r["corrida"] >= ini) & (r["corrida"] < mos.BLOQUES[i + 1])
        if k.sum() and len(ent) >= 60 and ent["y"].sum() >= 10:
            r.loc[k, "riesgo"] = s.Riesgo().fit(ent).predict(r[k])
    x = r[r["corrida"] >= mos.EXAMEN].dropna(subset=["riesgo"])
    print("Días-estación del examen:", len(x), "| difíciles:", int(x["y"].sum()))
    print("AUC riesgo:", round(roc_auc_score(x["y"], x["riesgo"]), 3), "| solo con pmin:", round(roc_auc_score(x["y"], -x["pmin"]), 3))
    for q in s.SENALES:
        z = x.dropna(subset=[q]); print("  AUC", q, round(roc_auc_score(z["y"], z[q]), 2), end=";")
    print()
    for col, cortes in (("riesgo", [0, .15, .25, .4, .6, 1]), ("pmin", [0, .5, .6, .7, .8, .9, 1])):
        b = pd.cut(x[col], cortes)
        print(x.groupby(b, observed=True).agg(dias=("y", "size"), dificiles=("y", "mean"), error=("err", "mean"), malas=("malas", "sum")).round(2).to_string())
    # por día (peor de las estaciones)
    d = x.groupby("corrida").agg(riesgo=("riesgo", "max"), y=("y", "max"), err=("err", "mean"), malas=("malas", "sum"), pmin=("pmin", "min"))
    print("Por DÍA: difíciles", int(d["y"].sum()), "de", len(d), "AUC", round(roc_auc_score(d["y"], d["riesgo"]), 3))
    print(d.groupby(pd.cut(d["riesgo"], [0, .2, .4, .6, 1]), observed=True).agg(dias=("y", "size"), dificiles=("y", "mean"), error=("err", "mean"), malas=("malas", "sum")).round(2).to_string())
    # regla de hora de inicio
    h = t[(t["lead"] == 0) & t["hora"].isin(s.HORAS) & (t["corrida"] >= mos.EXAMEN)]
    for u in (.7, .8, .9):
        s.P_INICIO, ex, bu, tot_m, tot_b, ini = u, 0, 0, 0, 0, []
        for _, g in h.groupby(["estacion", "corrida"]):
            g = g.set_index("hora")
            i = s.hora_inicio(g[f"{s.CAL}|p"])
            ini.append(i)
            m, us = g["y_fav"] == 0, g.index >= (i or 99)
            tot_m += m.sum(); tot_b += (~m).sum(); ex += (m & us).sum(); bu += (~m & us).sum()
        print(f"Inicio con p>={u}: horas no favorables evitadas {tot_m - ex} de {tot_m}; horas buenas que se pierden {tot_b - bu} de {tot_b}; inicios", pd.Series(ini).fillna(0).astype(int).value_counts().sort_index().to_dict())
    for e, g in h.groupby("estacion"):
        print(c.ESTACIONES[e]["nombre"], "% favorable medido por hora:", (100 * g.groupby("hora")["y_fav"].mean()).round(0).to_dict())
    print("Fechas con más horas no favorables:", d["malas"].sort_values(ascending=False).head(10).astype(int).rename(lambda z: f"{z:%d/%m}").to_dict())
    print("Riesgo de esas fechas:", d.loc[d["malas"].sort_values(ascending=False).head(10).index, "riesgo"].round(2).tolist())

    # semáforo por día, tal como sale en el mensaje
    s.P_INICIO = .80
    f = []
    for d0, g in h.groupby("corrida"):
        ini = {e: s.hora_inicio(q.set_index("hora")[f"{s.CAL}|p"]) for e, q in g.groupby("estacion")}
        rie = x[x["corrida"] == d0].set_index("estacion")["riesgo"].to_dict()
        m = g["y_fav"] == 0
        us = g["hora"] >= g["estacion"].map(lambda e: ini[e] or 99)
        f.append({"color": s.clasificar(ini, rie), "malas": m.sum(), "malas_siguiendo": (m & us).sum(), "buenas": (~m).sum(), "buenas_siguiendo": (~m & us).sum(),
                  "dia_con_malas": m.any(), "fecha": f"{d0:%d/%m}"})
    f = pd.DataFrame(f)
    print("SEMÁFORO"); print(f.groupby("color").agg(dias=("malas", "size"), con_horas_malas=("dia_con_malas", "sum"), malas=("malas", "sum"),
          malas_siguiendo=("malas_siguiendo", "sum"), buenas=("buenas", "sum"), buenas_siguiendo=("buenas_siguiendo", "sum")).to_string())
    print("Rojos:", f.loc[f["color"] == "rojo", "fecha"].tolist())
    f.drop(columns="fecha").groupby("color").sum().to_csv(c.RESULTADOS / "semaforo_evaluacion.csv")
    mos.guardar(s.Riesgo().fit(r), "riesgo")
    print("Modelo de riesgo guardado.")


if __name__ == "__main__":
    correr(main)
