"""Semáforo de las 8:00: ¿el horario establecido (11:30/12:00–16:00) coincide con el pronóstico calibrado?
Combina la probabilidad calibrada con señales de que "los pronósticos no pegan", todas conocidas a las 8:00."""
import numpy as np
import pandas as pd
from sklearn.linear_model import LogisticRegression
from sklearn.pipeline import make_pipeline
from sklearn.preprocessing import StandardScaler

import mos

CAL = "Estaciones + ECMWF"
HORAS = range(12, 17)              # la hora 12 reúne lecturas de 11:30 a 12:15
P_INICIO = .80                     # se recomienda iniciar cuando la probabilidad ya no baja de 80 %
SENALES = ["pmin", "pmed", "desac_ecmwf", "desac_est", "err_madrugada", "err_ayer", "norte_madrugada", "brisa_ayer"]


def dif(a, b):
    return ((a - b + 180) % 360 - 180).abs()


def tabla_dia(t, datos):
    """Una fila por estación y día. t: pronósticos hechos hacia adelante (columnas 'método|variable')."""
    x = t[(t["lead"] == 0) & t["hora"].isin(HORAS)].copy()
    d = {n: mos.rumbo_de(x[f"{n}|u"], x[f"{n}|v"]) for n in (CAL, "ECMWF original", "Solo estaciones")}
    x["d_e"], x["d_s"] = dif(d[CAL], d["ECMWF original"]), dif(d[CAL], d["Solo estaciones"])
    x["p"] = x[f"{CAL}|p"]
    if "y_dir" in x:
        x["err"], x["mala"] = dif(d[CAL], x["y_dir"]), 1 - x["y_fav"]
        x["err_ecm"] = dif(d["ECMWF original"], x["y_dir"])
    g = x.groupby(["estacion", "corrida"])
    r = g.agg(pmin=("p", "min"), pmed=("p", "mean"), desac_ecmwf=("d_e", "mean"), desac_est=("d_s", "mean"))
    if "y_dir" in x:
        r = r.join(g.agg(err=("err", "mean"), malas=("mala", "sum"), err_ecm=("err_ecm", "mean"), horas=("mala", "size")))
    m = []
    for e, q in datos.items():
        q = q[(q["lead"] == 0) & (q["hora"] == 12)].set_index("corrida")
        m.append(pd.DataFrame({"estacion": e, "corrida": q.index, "err_madrugada": np.hypot(q["maderr_u"], q["maderr_v"]).to_numpy(),
                               "norte_madrugada": (-q["mad_v"]).to_numpy(), "brisa_ayer": q["ayer_brisa"].to_numpy()}))
    r = r.reset_index().merge(pd.concat(m), on=["estacion", "corrida"], how="left")
    return r


def con_ayer(r):
    """Error que tuvo ayer el ECMWF en la ventana (ya se conoce esta mañana)."""
    a = r[["estacion", "corrida", "err_ecm"]].assign(corrida=r["corrida"] + pd.Timedelta(days=1)).rename(columns={"err_ecm": "err_ayer"})
    return r.merge(a, on=["estacion", "corrida"], how="left")


def dificil(r):
    """Día en que el pronóstico no pegó: alguna hora no favorable o error medio de dirección mayor a 45°."""
    return ((r["malas"] >= 1) | (r["err"] > 45)).astype(int)


class Riesgo:
    def fit(self, r):
        self.med = r[SENALES].median()
        self.m = make_pipeline(StandardScaler(), LogisticRegression(C=.1, max_iter=500)).fit(r[SENALES].fillna(self.med), dificil(r))
        return self

    def predict(self, r):
        return self.m.predict_proba(r[SENALES].fillna(self.med))[:, 1]


def hora_inicio(p):
    """p: serie hora → probabilidad (12–16). Primera hora desde la que ya no baja de 80 %; None si queda menos de 2 h."""
    for h in HORAS:
        if h <= 15 and (p[p.index >= h] >= P_INICIO).all():
            return h
    return None
