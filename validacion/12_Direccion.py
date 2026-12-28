"""Experimentos para bajar el error de DIRECCIÓN en la ventana 12–16 h del mismo día. Solo imprime agregados.
Se elige con abril-mayo de 2026 y se comprueba con noviembre-diciembre."""
import numpy as np
import pandas as pd
from sklearn.ensemble import HistGradientBoostingRegressor
from sklearn.linear_model import Ridge
from sklearn.pipeline import make_pipeline
from sklearn.preprocessing import StandardScaler

import config as c
import corridas
import mos
import redmet
from seguro import correr

P = dict(learning_rate=.04, max_iter=200, max_leaf_nodes=10, min_samples_leaf=60, l2_regularization=20, max_features=.5, random_state=1)
VENT = range(12, 17)


def extra(x, o, ult):
    """Agrega lo medido hoy hasta la hora `ult` (unitario de dirección, u, v y velocidad)."""
    x, cols = x.copy(), []
    r = np.hypot(o["u"], o["v"]).clip(lower=.1)
    s = pd.DataFrame({"eu": o["u"] / r, "ev": o["v"] / r, "ou": o["u"], "ov": o["v"], "ovel": o["vel"]})
    for h in range(8, ult + 1):
        q = s.reindex(x["corrida"] + pd.Timedelta(hours=h))
        for k in s:
            x[f"{k}_{h}"] = q[k].to_numpy()
            cols.append(f"{k}_{h}")
    f = s["ov"].reindex(x["corrida"] + pd.Timedelta(hours=ult)).to_numpy() - s["ov"].reindex(x["corrida"] + pd.Timedelta(hours=max(ult - 2, 0))).to_numpy()
    x["giro"] = f
    return x, cols + ["giro"]


def objetivo(x, unit):
    r = np.hypot(x["y_u"], x["y_v"]).clip(lower=.1) if unit else 1
    return {"u": x["y_u"] / r, "v": x["y_v"] / r}


class Dir:
    """Etapa 1 con lecturas de 2022 a feb-2026; etapa 2 agrega el ECMWF."""

    def __init__(self, unit, cols):
        self.unit, self.cols = unit, cols

    def base(self, x):
        y = objetivo(x, self.unit)
        self.b = {k: HistGradientBoostingRegressor(**P).fit(x[mos.VE + self.cols], y[k]) for k in y}
        return self

    def _b(self, x):
        return pd.DataFrame({k: m.predict(x[mos.VE + self.cols]) for k, m in self.b.items()}, index=x.index)

    def _x(self, x, b):
        r = np.hypot(x["u10"], x["v10"]).clip(lower=.1)
        X = x[mos.VP + self.cols].assign(b_u=b["u"], b_v=b["v"], f_u=x["u10"] / r, f_v=x["v10"] / r)
        return X.fillna(self.med)

    def fit(self, x):
        self.med, b, y, h = 0, self._b(x), objetivo(x, self.unit), x["hora"].to_numpy()
        self.med = self._x(x, b).median()
        X, self.m = self._x(x, b), {}
        for q in VENT:
            k = abs(h - q) <= 1
            self.m[q] = {n: make_pipeline(StandardScaler(), Ridge(300.0)).fit(X[k], (y[n] - b[n])[k]) for n in y}
        return self

    def predict(self, x, etapa2=True):
        b = self._b(x)
        X, r = self._x(x, b), b.copy()
        if etapa2:
            for q, i in x.groupby("hora").groups.items():
                for n in r:
                    r.loc[i, n] += self.m[q][n].predict(X.loc[i])
        return mos.rumbo_de(r["u"], r["v"])


def med(e):
    e = e.dropna()
    return {"media": e.mean(), "mediana": e.median(), "dentro_22": 100 * (e <= 22.5).mean(), "dentro_45": 100 * (e <= 45).mean(), "mas_90": 100 * (e > 90).mean()}


def dif(a, b):
    return ((a - b + 180) % 360 - 180).abs()


def main():
    obs = mos.observado()
    bases, datos = mos.ajustar_estaciones(obs), mos.preparar(obs)
    t = mos.validar(datos, obs, bases)
    t = t[(t["lead"] == 0) & t["hora"].isin(VENT)].reset_index(drop=True)
    r = {"ECMWF original": "ECMWF original", "Calibrado actual (8:00)": "Estaciones + ECMWF", "Promedio histórico": "Climatología"}
    for k, n in r.items():
        t[k] = dif(mos.rumbo_de(t[f"{n}|u"], t[f"{n}|v"]), t["y_dir"])
    var = {"Dirección directa (8:00)": (True, None), "Actualizado 9:20": (True, 9), "Actualizado 10:20": (True, 10), "Actualizado 11:20": (True, 11)}
    for nom, (unit, ult) in var.items():
        res = []
        for e, o in obs.items():
            v = o[o.index < mos.INI_FC]
            f = mos.base_pronostico(corridas.dias_sin_pronostico(v["u"].dropna().index.min().normalize() + pd.Timedelta(days=8), mos.INI_FC - pd.Timedelta(days=3)))
            f = f[(f["lead"] == 0)]
            h = mos.armar(f, v, mos.climatologia(v))
            x = datos[e][datos[e]["lead"] == 0]
            h, x = (q[q["hora"].between(12, 17)].reset_index(drop=True) for q in (h, x))
            cols = []
            if ult:
                (h, cols), (x, _) = extra(h, o, ult), extra(x, o, ult)
            M = Dir(unit, cols).base(h.dropna(subset=["y_u", "y_v"]).reset_index(drop=True))
            for i, ini in enumerate(mos.BLOQUES[:-1]):
                ent = x[x["corrida"] < ini].dropna(subset=["y_u", "y_v"]).reset_index(drop=True)
                pru = x[(x["corrida"] >= ini) & (x["corrida"] < mos.BLOQUES[i + 1]) & x["hora"].isin(VENT)]
                if len(pru):
                    res.append(pd.DataFrame({"estacion": e, "fecha": pru["fecha"], "d": M.fit(ent).predict(pru)}))
        t = t.merge(pd.concat(res).rename(columns={"d": "_d"}), on=["estacion", "fecha"], how="left")
        t[nom] = dif(t.pop("_d"), t["y_dir"])
    met = [*r, *var]
    t = t.dropna(subset=met)
    ex = t["corrida"] >= mos.EXAMEN
    pd.set_option("display.width", 220, "display.max_columns", 30)
    for n, z in (("SELECCIÓN abr-may", t[~ex]), ("EXAMEN nov-dic", t[ex])):
        print(n, "ventana 12–16 h, mismo día, horas:", len(z))
        print(pd.DataFrame({k: med(z[k]) for k in met}).T.round(1).to_string())
    z = t[ex]
    print("EXAMEN por estación (error medio)"); print(z.groupby("estacion")[met].mean().round(1).rename(index={e: i["nombre"] for e, i in c.ESTACIONES.items()}).T.to_string())
    print("EXAMEN por hora"); print(z.groupby("hora")[met].mean().round(1).T.to_string())
    print("EXAMEN por velocidad medida"); print(z.groupby(pd.cut(z["y_vel"], [0, 5, 8, 12, 50]))[met].mean().round(1).T.to_string()); print(pd.cut(z["y_vel"], [0, 5, 8, 12, 50]).value_counts().sort_index().to_dict())
    malo = z["fecha"].isin(z.loc[z["y_fav"] == 0, "fecha"])
    print("EXAMEN: horas no favorables, % que avisa (dirección pronosticada fuera de lo favorable, error > 90 no) — error medio en ellas")
    print(z[z["y_fav"] == 0][met].mean().round(1).to_dict(), "horas", int((z["y_fav"] == 0).sum()))
    # mejora con intervalo por semanas
    s = (z["corrida"] - z["corrida"].min()).dt.days // 7
    g = z.groupby(s)[met].sum().to_numpy()
    w = np.random.default_rng(3).integers(0, len(g), (4000, len(g)))
    b = met.index("Calibrado actual (8:00)")
    for k in var:
        q = 100 * (1 - g[w, met.index(k)].sum(1) / g[w, b].sum(1))
        print(f"{k}: {100 * (1 - g[:, met.index(k)].sum() / g[:, b].sum()):.1f} % menos error que el actual [{np.percentile(q, 2.5):.1f}, {np.percentile(q, 97.5):.1f}]")
    # ruido propio: cuánto varía la dirección dentro de la misma hora
    for e in c.ESTACIONES:
        q = redmet.leer(e, desde=pd.Timestamp("2026-11-01", tz=c.TZ)).dropna()
        q.index = q.index.tz_localize(None)
        q = q[(q.index.hour >= 12) & (q.index.hour <= 16)]
        m = obs[e]["dir"].reindex((q.index + pd.Timedelta(minutes=30)).floor("h")).to_numpy()
        print(c.ESTACIONES[e]["nombre"], "variación dentro de la hora:", round(float(dif(q["dir"], m).mean()), 1), "grados")


if __name__ == "__main__":
    correr(main)
