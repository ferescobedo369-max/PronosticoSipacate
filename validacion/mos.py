"""Pronóstico CALIBRADO con las estaciones (MOS: Model Output Statistics). EN VALIDACIÓN.

Para cada estación, hora y día (hoy, mañana y pasado mañana) corrige el viento ECMWF: componentes
u y v (de ahí sale la dirección), velocidad y probabilidad de que sea favorable.
Solo usa lo que se conoce a las 8:00 del día de la corrida.

Reglas para que las pruebas sean válidas:
 - Todo se evalúa hacia adelante: cada bloque de 14 días se predice con modelos ajustados SOLO con fechas anteriores.
 - El método se elige con abril y mayo de 2026. El examen final (nov-dic de 2026) no se usa para elegir.
 - La climatología y el modelo de estaciones usan solo lecturas de 2022 a febrero de 2026.
 - Los intervalos salen de remuestrear semanas completas (los días seguidos se parecen entre sí).
"""
import gzip
import pickle
import warnings

import numpy as np
import pandas as pd
from sklearn.ensemble import HistGradientBoostingClassifier, HistGradientBoostingRegressor
from sklearn.linear_model import LogisticRegression, Ridge
from sklearn.pipeline import make_pipeline
from sklearn.preprocessing import StandardScaler

import config as c
import corridas
import redmet

warnings.filterwarnings("ignore")
INI_FC = pd.Timestamp(corridas.INICIO)
BLOQUES = pd.date_range("2026-04-01", "2028-12-31", freq="14D")
EXAMEN = pd.Timestamp("2026-11-01")
HORAS_EVAL = range(9, 18)                     # 9:00–17:00
DIR_MODELOS = c.BASE / "modelos"
OBJ = ["u", "v", "vel"]


# ---------- Variables ----------
def climatologia(o):
    """Promedio por mes y hora, suavizado con los meses vecinos."""
    x = o.dropna(subset=["u"])
    g = x.assign(fav=(x["v"] >= 0).astype(float)).groupby([x.index.month, x.index.hour])[["u", "v", "vel", "fav"]].mean()
    g = g.reindex(pd.MultiIndex.from_product([range(1, 13), range(24)]))
    a = g.to_numpy().reshape(12, 24, 4)
    p = np.stack([np.roll(a, 1, 0), a, a, np.roll(a, -1, 0)])
    return np.nanmean(p, axis=0)


def _pivote(s, idx):
    t = pd.DataFrame({"x": s.to_numpy(), "d": s.index.normalize(), "h": s.index.hour})
    return t.pivot_table(index="d", columns="h", values="x", dropna=False).reindex(index=idx, columns=range(24))


def _brisa(v):
    """Primera hora desde las 6:00 con 3 h seguidas hacia el norte (matriz día × 24 h)."""
    ok = (v[:, 6:17] >= 0) & (v[:, 7:18] >= 0) & (v[:, 8:19] >= 0)
    r = np.where(ok.any(1), 6 + ok.argmax(1), 19).astype(float)
    r[np.isnan(v[:, 6:19]).any(1)] = np.nan
    return r


def base_pronostico(f):
    f = f.sort_values(["corrida", "fecha"]).reset_index(drop=True)
    f["lead"] = (f["fecha"].dt.normalize() - f["corrida"]).dt.days
    f["hora"] = f["fecha"].dt.hour
    g = f.groupby("corrida")
    for k in (-2, -1, 1):
        f[f"v10_{k}"], f[f"u10_{k}"] = g["v10"].shift(-k), g["u10"].shift(-k)
    d = f.groupby(["corrida", "lead"])
    f["d_velmax"] = d["vel10"].transform("max")
    f["d_vmed"], f["d_umed"] = d["v10"].transform("mean"), d["u10"].transform("mean")
    m = f.pivot_table(index=["corrida", "lead"], columns="hora", values="v10", dropna=False).reindex(columns=range(24))
    b = pd.Series(_brisa(m.to_numpy()), index=m.index, name="d_brisa")
    f = f.join(b, on=["corrida", "lead"])
    an = 2 * np.pi * f["fecha"].dt.dayofyear / 365.25
    f["sen"], f["cos"] = np.sin(an), np.cos(an)
    f["hsen"], f["hcos"] = np.sin(2 * np.pi * f["hora"] / 24), np.cos(2 * np.pi * f["hora"] / 24)
    return f


def armar(f, o, clima):
    """Une pronóstico y estación. o: tabla horaria (hora local sin zona) con u, v, vel."""
    x = f.copy()
    mes, h = x["fecha"].dt.month.to_numpy() - 1, x["hora"].to_numpy()
    for i, n in enumerate(["cl_u", "cl_v", "cl_vel", "cl_fav"]):
        x[n] = clima[mes, h, i]
    idx = pd.date_range(x["corrida"].min() - pd.Timedelta(days=8), x["corrida"].max(), freq="D")
    l0 = x[x["lead"] == 0].set_index("fecha")
    fila, dias = idx.get_indexer(x["corrida"]), idx
    for n, fc in (("u", "u10"), ("v", "v10"), ("vel", "vel10")):
        po, pf = _pivote(o[n], idx), _pivote(l0[fc], idx)
        err = (po - pf).rolling(7, min_periods=3).mean().shift(1)       # error de los 7 días previos
        x[f"err7_{n}"] = err.to_numpy()[fila, h]
        x[f"ayer_{n}"] = po.shift(1).to_numpy()[fila, h]
        x[f"sem_{n}"] = po.rolling(7, min_periods=3).mean().shift(1).to_numpy()[fila, h]
        man = po.iloc[:, :8]
        x[f"mad_{n}"] = man.mean(axis=1).where(man.notna().sum(axis=1) >= 4).to_numpy()[fila]   # 00:00–07:00 de hoy
        x[f"maderr_{n}"] = (man - pf.iloc[:, :8]).mean(axis=1).where(man.notna().sum(axis=1) >= 4).to_numpy()[fila]
        if n == "v":
            x["ayer_brisa"] = pd.Series(_brisa(po.to_numpy()), index=dias).shift(1).to_numpy()[fila]
    y = o.reindex(x["fecha"])
    for n in OBJ:
        x[f"y_{n}"] = y[n].to_numpy()
    x["y_fav"] = np.where(np.isnan(y["dir"]), np.nan, c_fav(y["dir"].to_numpy()))
    x["y_dir"] = y["dir"].to_numpy()
    return x[(x["lead"] > 0) | (x["hora"] > 8)].reset_index(drop=True)


def c_fav(d):
    return ((d >= c.FAVORABLE[0]) & (d <= c.FAVORABLE[1])).astype(float)


# Lo que dicen las estaciones (se conoce a las 8:00) y lo que dice el pronóstico
VE = ["lead", "hora", "hsen", "hcos", "sen", "cos", "cl_u", "cl_v", "cl_vel", "cl_fav", "ayer_u", "ayer_v", "ayer_vel",
      "sem_u", "sem_v", "sem_vel", "mad_u", "mad_v", "mad_vel", "ayer_brisa"]
VP = ["u10", "v10", "vel10", "raf", "v10_-2", "v10_-1", "v10_1", "d_velmax", "d_vmed", "d_brisa", "err7_u", "err7_v", "err7_vel",
      "maderr_u", "maderr_v", "maderr_vel"]


# ---------- Modelos (uno por estación) ----------
class Estaciones:
    """Solo lecturas: árboles potenciados ajustados con 2022 – feb-2026."""
    P = dict(learning_rate=.04, max_iter=200, max_leaf_nodes=12, min_samples_leaf=150, l2_regularization=20, max_features=.5, random_state=1)

    def fit(self, x):
        self.m = {n: HistGradientBoostingRegressor(**self.P).fit(x[VE], x[f"y_{n}"]) for n in OBJ}
        k = x["y_fav"].notna()
        self.m["p"] = HistGradientBoostingClassifier(**self.P).fit(x.loc[k, VE], x.loc[k, "y_fav"])
        return self

    def predict(self, x):
        r = pd.DataFrame({n: self.m[n].predict(x[VE]) for n in OBJ}, index=x.index)
        r["p"] = self.m["p"].predict_proba(x[VE])[:, 1]
        return r


def _logit(p):
    p = np.clip(p, .01, .99)
    return np.log(p / (1 - p))


class Combinado:
    """Corrige el modelo de estaciones con el pronóstico ECMWF: regresión ridge sobre lo que le faltó."""

    def __init__(self, est):
        self.est = est

    def _x(self, x, b):
        X = x[VP].assign(b_u=b["u"], b_v=b["v"], b_vel=b["vel"], b_l=_logit(b["p"]))
        for n, f in (("u", "u10"), ("v", "v10"), ("vel", "vel10")):
            X[f"dif_{n}"] = x[f] - b[n]              # en qué difieren ECMWF y estaciones
        X["dif_v_brisa"] = X["dif_v"] * x["hsen"]
        return X.fillna(self.med)

    def fit(self, x):
        self.med = 0
        b = self.est.predict(x)
        self.med = self._x(x, b).where(x[VP].notna().all(axis=1)).median().fillna(0)
        X, h = self._x(x, b), x["hora"].to_numpy()
        self.m = {}
        for q in range(24):
            k = np.minimum((h - q) % 24, (q - h) % 24) <= 1       # la hora y sus vecinas: más datos
            if k.sum() < 200:
                continue
            g = {n: make_pipeline(StandardScaler(), Ridge(300.0)).fit(X[k], (x[f"y_{n}"] - b[n])[k]) for n in OBJ}
            y = x["y_fav"].where(k).dropna()
            g["p"] = (make_pipeline(StandardScaler(), LogisticRegression(C=.02, max_iter=500)).fit(X.loc[y.index], y)
                      if min(y.sum(), len(y) - y.sum()) >= 15 else None)
            self.m[q] = g
        return self

    def predict(self, x):
        r = self.est.predict(x)
        X = self._x(x, r.copy())
        for q, i in x.groupby("hora").groups.items():
            if q in self.m:
                for n in OBJ:
                    r.loc[i, n] += self.m[q][n].predict(X.loc[i])
                if self.m[q]["p"] is not None:
                    r.loc[i, "p"] = self.m[q]["p"].predict_proba(X.loc[i])[:, 1]
        r["vel"] = r["vel"].clip(lower=0)
        return r


METODOS = ["Solo estaciones", "Estaciones + ECMWF"]


def rumbo_de(u, v):
    """u, v hacia dónde va → dirección de dónde viene (0–360)."""
    return np.rad2deg(np.arctan2(-u, -v)) % 360


# ---------- Validación hacia adelante ----------
def validar(datos, obs, bases):
    """datos: {estación: tabla de armar()}. Devuelve predicciones, todas hechas con el pasado."""
    fin, res = max(x["corrida"].max() for x in datos.values()), []
    for i, ini in enumerate(BLOQUES):
        if ini > fin:
            break
        sig = BLOQUES[i + 1]
        for e, x in datos.items():
            ent = x[(x["fecha"] < ini)].dropna(subset=["y_u", "y_v", "y_vel"])
            pru = x[(x["corrida"] >= ini) & (x["corrida"] < sig)].dropna(subset=["y_u", "y_dir"])
            if len(pru) == 0 or len(ent) < 1500:
                continue
            r = pru[["corrida", "fecha", "lead", "hora", "y_u", "y_v", "y_vel", "y_dir", "y_fav"]].assign(estacion=e)
            pred = {"Solo estaciones": bases[e].predict(pru), "Estaciones + ECMWF": Combinado(bases[e]).fit(ent).predict(pru)}
            pred["ECMWF original"] = pd.DataFrame({"u": pru["u10"], "v": pru["v10"], "vel": pru["vel10"], "p": (pru["v10"] >= 0) * 1.0})
            o = obs[e]
            cl = climatologia(o[o.index < ini])[pru["fecha"].dt.month - 1, pru["hora"]]
            pred["Climatología"] = pd.DataFrame(cl, index=pru.index, columns=OBJ + ["p"])
            pred["Persistencia"] = pd.DataFrame({"u": pru["ayer_u"], "v": pru["ayer_v"], "vel": pru["ayer_vel"], "p": (pru["ayer_v"] >= 0) * 1.0})
            for n, q in pred.items():
                r[[f"{n}|{k}" for k in OBJ + ["p"]]] = q[OBJ + ["p"]].to_numpy()
            res.append(r)
        print(f"Bloque {ini:%Y-%m}: listo", flush=True)
    return pd.concat(res, ignore_index=True)


def nombres(t):
    return [k[:-2] for k in t.columns if k.endswith("|p")]


def perdidas(t, n):
    """Errores fila por fila de un método."""
    u, v, vel, p = (t[f"{n}|{k}"] for k in OBJ + ["p"])
    d = rumbo_de(u, v)
    return pd.DataFrame({"vector": np.hypot(u - t["y_u"], v - t["y_v"]), "dir": ((d - t["y_dir"] + 180) % 360 - 180).abs(),
                         "vel": (vel - t["y_vel"]).abs(), "sesgo": vel - t["y_vel"],
                         "fallo": (c_fav(d) != t["y_fav"]) * 1.0, "brier": (p.clip(0, 1) - t["y_fav"]) ** 2})


def resumen(t):
    t = t.dropna(subset=["Persistencia|u"])      # todos los métodos sobre las mismas horas
    f = []
    for n in nombres(t):
        q = perdidas(t, n).mean()
        f.append({"metodo": n, "horas": len(t), "error_vector": q["vector"], "error_dir": q["dir"], "error_vel": q["vel"],
                  "sesgo_vel": q["sesgo"], "acierto": 100 * (1 - q["fallo"]), "brier": q["brier"]})
    return pd.DataFrame(f).round(3)


def mejora(t, n, base, reps=2000):
    """% de reducción del error de n frente a base, con intervalo del 95 % (bootstrap por semanas)."""
    t = t.dropna(subset=["Persistencia|u"])
    a, b = perdidas(t, n), perdidas(t, base)
    s = (t["corrida"] - t["corrida"].min()).dt.days // 7
    A, B = a.groupby(s).sum().to_numpy(), b.groupby(s).sum().to_numpy()
    w = np.random.default_rng(7).integers(0, len(A), (reps, len(A)))
    r, col = {}, list(a.columns)
    for k in ("vector", "dir", "vel", "fallo", "brier"):
        i = col.index(k)
        x = 100 * (1 - A[w, i].sum(1) / np.maximum(B[w, i].sum(1), 1e-9))
        r[k] = (100 * (1 - A[:, i].sum() / max(B[:, i].sum(), 1e-9)), *np.percentile(x, [2.5, 97.5]))
    return {"comparado_con": base, "semanas": len(A), **{f"{k}_{q}": round(v, 1) for k, z in r.items() for q, v in zip(("mejora", "min", "max"), z)}}


# ---------- Modelo guardado (cifrado: se ajustó con datos de estaciones) ----------
def guardar(m, nombre):
    DIR_MODELOS.mkdir(exist_ok=True)
    (DIR_MODELOS / f"{nombre}.enc").write_bytes(redmet._fernet().encrypt(gzip.compress(pickle.dumps(m))))


def cargar(nombre):
    p = DIR_MODELOS / f"{nombre}.enc"
    return pickle.loads(gzip.decompress(redmet._fernet().decrypt(p.read_bytes()))) if p.exists() else None


def observado():
    r = {}
    for e in c.ESTACIONES:
        o = redmet.por_hora(redmet.leer(e))
        r[e] = o.set_axis(o.index.tz_localize(None))
    return r


def ajustar_estaciones(obs):
    """Modelo que solo usa lecturas, con todo lo anterior al primer pronóstico guardado."""
    r = {}
    for e, o in obs.items():
        v = o[o.index < INI_FC]
        f = base_pronostico(corridas.dias_sin_pronostico(v["u"].dropna().index.min().normalize() + pd.Timedelta(days=8),
                                                         INI_FC - pd.Timedelta(days=3)))
        r[e] = Estaciones().fit(armar(f, v, climatologia(v)).dropna(subset=["y_u", "y_v", "y_vel"]).reset_index(drop=True))
    return r


def preparar(obs, desde=None):
    f = base_pronostico(corridas.leer(desde))
    return {e: armar(f, o, climatologia(o[o.index < INI_FC])) for e, o in obs.items()}


def ajustar_final(datos, metodo, hasta, bases):
    """Modelo con todo lo conocido antes de `hasta`."""
    m = {}
    for e, x in datos.items():
        ent = x[x["fecha"] < hasta].dropna(subset=["y_u", "y_v", "y_vel"]).reset_index(drop=True)
        m[e] = Combinado(bases[e]).fit(ent) if metodo == "Estaciones + ECMWF" else bases[e]
    return {"metodo": metodo, "hasta": hasta, "modelos": m, "bases": bases}


def predecir(mod, datos, corrida):
    r = []
    for e, x in datos.items():
        x = x[x["corrida"] == corrida]
        if len(x):
            r.append(x[["corrida", "fecha", "lead", "hora", "u10", "v10", "vel10"]].assign(estacion=e).join(mod["modelos"][e].predict(x)))
    return pd.concat(r, ignore_index=True) if r else None
