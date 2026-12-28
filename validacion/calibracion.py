"""Calibración EN PRUEBA: corre en paralelo y no cambia el pronóstico ni la decisión.

Probabilidad de viento favorable por estación y hora de la ventana, con lo que se sabe a las 8:00:
  1) modelo de estaciones, ajustado con 2022 – feb-2026: época del año, hora, cómo estuvo ayer
     y viento de esta madrugada (00:00–07:00);
  2) se combina con el pronóstico ECMWF del día, ajustado con los días que tienen pronóstico.
Además corrige la velocidad (recta por estación) y la hora de entrada de la brisa (atraso típico).

Evaluación: por bloques de 7 días; cada bloque se predice sin haberlo usado en el ajuste.
"""
import json

import numpy as np
import pandas as pd

import config as c
import metricas as m

HORAS = range(c.VENTANA[0], c.VENTANA[1] + 1)
MODELO = c.RESULTADOS / "calibracion_modelo.json"
DIARIA = c.RESULTADOS / "calibracion_diaria.csv"
EVALUACION = c.RESULTADOS / "calibracion_evaluacion.csv"
AVISO = c.PROB_ALTA / 100            # avisa si la probabilidad favorable baja de 80 %


# ---------- Regresión logística con penalización (Newton) ----------
def ajustar(X, y, l2=1.0):
    X, y = np.asarray(X, float), np.asarray(y, float)
    mu, sd = X.mean(0), X.std(0)
    sd = np.where(sd < 1e-9, 1, sd)
    Z = np.c_[np.ones(len(X)), (X - mu) / sd]
    P, w = np.diag([0.0] + [l2] * X.shape[1]), np.zeros(Z.shape[1])
    w[0] = np.log((y.sum() + 1) / (len(y) - y.sum() + 1))
    for _ in range(50):
        p = 1 / (1 + np.exp(-np.clip(Z @ w, -30, 30)))
        paso = np.linalg.solve(Z.T @ (Z * (p * (1 - p))[:, None]) + P + 1e-9 * np.eye(len(w)), Z.T @ (y - p) - P @ w)
        w += np.clip(paso, -3, 3)
        if np.abs(paso).max() < 1e-7:
            break
    return {"mu": mu.tolist(), "sd": sd.tolist(), "w": w.tolist()}


def logit(mod, X):
    return mod["w"][0] + ((np.asarray(X, float) - mod["mu"]) / mod["sd"]) @ np.array(mod["w"][1:])


def prob(mod, X):
    return 1 / (1 + np.exp(-np.clip(logit(mod, X), -30, 30)))


# ---------- Variables ----------
def norte(d):
    """1 = va directo al norte (tierra adentro); −1 = va directo al sur (Pacífico)."""
    return -np.cos(np.deg2rad(d))


def filas_estacion(h, dias):
    """Una fila por día y hora de la ventana, solo con lo conocido a las 8:00."""
    porf = {d: g for d, g in h.groupby(h.index.normalize())}
    res = []
    for d in dias:
        ayer, hoy = porf.get(d - pd.DateOffset(days=1)), porf.get(d)
        va = m.ventana(ayer, d - pd.DateOffset(days=1))["dir"].dropna() if ayer is not None else pd.Series(dtype=float, index=pd.DatetimeIndex([]))
        fa = dict(zip(va.index.hour, m.favorable(va)))
        ba = m.hora_brisa(ayer, d - pd.DateOffset(days=1)) if ayer is not None else np.nan
        mad = hoy[hoy.index.hour <= 7].dropna() if hoy is not None else pd.DataFrame()
        v = m.ventana(hoy, d) if hoy is not None else None
        obs = {t.hour: r for t, r in v.iterrows()} if v is not None else {}
        an = 2 * np.pi * d.dayofyear / 365.25
        for k in HORAS:
            o = obs.get(k)
            res.append({"dia": d, "hora": k, "sen": np.sin(an), "cos": np.cos(an),
                        **{f"h{q}": float(q == k) for q in list(HORAS)[1:]},
                        "ayer_hora": float(fa[k]) if k in fa else np.nan,
                        "ayer_malas": sum(not x for x in fa.values()) if len(fa) >= c.MIN_HORAS else np.nan,
                        "ayer_brisa": (17.0 if np.isnan(ba) else ba) if len(fa) >= c.MIN_HORAS else np.nan,
                        "mad_norte": (norte(mad["dir"]) * mad["vel"]).mean() if len(mad) >= 4 else np.nan,
                        "mad_vel": mad["vel"].mean() if len(mad) >= 4 else np.nan,
                        "y": np.nan if o is None or np.isnan(o["dir"]) else float(m.favorable(o["dir"])),
                        "vel_obs": np.nan if o is None else o["vel"]})
    return pd.DataFrame(res)


V1 = ["sen", "cos"] + [f"h{q}" for q in list(HORAS)[1:]] + ["ayer_hora", "ayer_malas", "ayer_brisa", "mad_norte", "mad_vel"]
VP = ["pro_norte", "pro_norte_antes", "pro_vel", "pro_brisa"]
V2 = ["l0", "l1"] + VP       # l0 = climatología por mes y hora; l1 = modelo de estaciones


def con_pronostico(f):
    """Agrega el pronóstico del mismo día (corrida de la madrugada)."""
    cache, ex = {}, []
    for d, k in zip(f["dia"], f["hora"]):
        if d not in cache:
            p = m.pronostico(d)
            cache[d] = None if p is None else (m.del_dia(p, d).set_axis(range(24)), m.hora_brisa(p, d))
        if cache[d] is None:
            ex.append([np.nan] * 5)
            continue
        p, b = cache[d]
        ex.append([norte(p["dir"][k]), norte(p["dir"][k - 2]), p["vel"][k], 17.0 if np.isnan(b) else b, p["dir"][k]])
    return f.assign(**dict(zip(VP + ["pro_dir"], np.array(ex, float).T)))


def ajustar_1(horarias):
    """Modelo de estaciones, solo con datos anteriores a los pronósticos evaluados."""
    fin, mods = pd.Timestamp(c.INICIO_PRONOSTICOS, tz=c.TZ), {}
    for e, h in horarias.items():
        h = h[h.index < fin]
        f = filas_estacion(h, pd.date_range(h.index.min().normalize() + pd.DateOffset(days=1), fin, inclusive="left"))
        rell = f[V1].mean()
        f = f.dropna(subset=["y"])
        clim = f.assign(mes=pd.DatetimeIndex(f["dia"]).month).groupby(["mes", "hora"])["y"].mean()
        mods[str(e)] = {**ajustar(f[V1].fillna(rell), f["y"], 5.0), "relleno": rell.tolist(), "n": len(f),
                        "clima": {f"{a}-{b}": round(v, 4) for (a, b), v in clim.items()}}
    return mods


def aplicar_1(mods, e, f):
    x = f[V1].fillna(dict(zip(V1, mods[str(e)]["relleno"])))
    cl = np.array([mods[str(e)]["clima"].get(f"{d.month}-{k}", .95) for d, k in zip(f["dia"], f["hora"])])
    q = np.clip(cl, .01, .99)
    return f.assign(estacion=e, l1=np.clip(logit(mods[str(e)], x), -6, 6), clima=cl, l0=np.log(q / (1 - q)))


# ---------- Evaluación ----------
def tabla(horarias, mods, hasta):
    dias = pd.date_range(pd.Timestamp(c.INICIO_PRONOSTICOS, tz=c.TZ), hasta, freq="D")
    dias = [d for d in dias if m.pronostico(d) is not None]
    return pd.concat([con_pronostico(aplicar_1(mods, e, filas_estacion(h, dias))) for e, h in horarias.items()],
                     ignore_index=True)


def recta(x, y):
    b = np.polyfit(x, y, 1) if len(x) > 30 else (1.0, 0.0)
    return [float(b[0]), float(b[1])]


def validar(t):
    """Predicciones fuera de muestra por bloques de 7 días."""
    t = t.dropna(subset=["y", "pro_norte", "vel_obs"]).copy()
    dias = sorted(t["dia"].unique())
    bloque = {d: i // 7 for i, d in enumerate(dias)}
    t["bloque"] = t["dia"].map(bloque)
    t["p_est"] = 1 / (1 + np.exp(-t["l1"]))
    t["p_cal"] = t["vel_cal"] = np.nan
    for b in t["bloque"].unique():
        ent, pru = t[t["bloque"] != b], t[t["bloque"] == b]
        t.loc[pru.index, "p_cal"] = prob(ajustar(ent[V2], ent["y"], 5.0), pru[V2])
        for e in pru["estacion"].unique():
            a = ent[ent["estacion"] == e]
            q = pru[pru["estacion"] == e]
            r = recta(a["pro_vel"], a["vel_obs"])
            t.loc[q.index, "vel_cal"] = (r[0] * q["pro_vel"] + r[1]).clip(lower=0)
    t["p_ori"] = m.favorable(t["pro_dir"]).astype(float)
    return t


def brisas(horarias, t):
    """Hora de la brisa: error del pronóstico y del corregido con el atraso típico (sin usar el bloque)."""
    res = []
    for e, h in horarias.items():
        x = t[t["estacion"] == e].drop_duplicates("dia")[["dia", "bloque"]]
        x = x.assign(o=[m.hora_brisa(h, d) for d in x["dia"]], p=[m.hora_brisa(m.pronostico(d), d) for d in x["dia"]]).dropna()
        for b in x["bloque"].unique():
            q, a = x[x["bloque"] == b], x[x["bloque"] != b]
            atr = (a["o"] - a["p"]).median()
            res.append(pd.DataFrame({"estacion": e, "antes": (q["o"] - q["p"]).abs(), "despues": (q["o"] - q["p"] - atr).abs()}))
    return pd.concat(res)


def puntaje(t, col):
    y, p = t["y"], t[col]
    malas, av = y == 0, p < AVISO
    g = t.assign(mala=malas, av=av).groupby(["estacion", "dia"]).agg(mala=("mala", "any"), av=("av", "any"))
    return {"horas": len(t), "malas": int(malas.sum()), "avisadas": int((malas & av).sum()),
            "falsas": int((~malas & av).sum()), "brier": round(((p - y) ** 2).mean(), 4),
            "dias_malos": int(g["mala"].sum()), "dias_avisados": int((g["mala"] & g["av"]).sum()),
            "dias_falsos": int((~g["mala"] & g["av"]).sum()), "dias_estacion": len(g)}


NOMBRES = {"p_ori": "Pronóstico original", "clima": "Solo climatología", "p_est": "Solo estaciones", "p_cal": "Calibrado"}


def entrenar(horarias, hasta):
    """Evalúa y guarda el modelo final. Devuelve (tabla fuera de muestra, puntajes, brisas)."""
    mods = ajustar_1(horarias)
    t = validar(tabla(horarias, mods, hasta))
    ev = pd.DataFrame([{"modelo": n, "periodo": q, **puntaje(z, k)} for k, n in NOMBRES.items()
                       for q, z in (("todo", t), ("nov-dic", t[t["dia"] >= pd.Timestamp("2026-11-01", tz=c.TZ)])) if len(z)])
    br = brisas(horarias, t)
    ev.to_csv(EVALUACION, index=False)
    final = {"ajustado_hasta": f"{hasta:%Y-%m-%d}", "variables1": V1, "variables2": V2, "estaciones": mods,
             "combinado": ajustar(t[V2], t["y"], 5.0),
             "velocidad": {str(e): recta(g["pro_vel"], g["vel_obs"]) for e, g in t.groupby("estacion")}}
    MODELO.write_text(json.dumps(final, ensure_ascii=False))
    return t, ev, br


# ---------- Uso diario, en paralelo ----------
def predecir(horarias, dia):
    if not MODELO.exists() or m.pronostico(dia) is None:
        return None
    mod, res = json.loads(MODELO.read_text()), []
    for e, h in horarias.items():
        f = con_pronostico(aplicar_1(mod["estaciones"], e, filas_estacion(h[h.index < dia + pd.Timedelta(hours=8)], [dia])))
        r = mod["velocidad"].get(str(e), [1, 0])
        res.append(f.assign(p_cal=prob(mod["combinado"], f[V2]), vel_cal=(r[0] * f["pro_vel"] + r[1]).clip(lower=0),
                            p_ori=m.favorable(f["pro_dir"]).astype(float)))
    return pd.concat(res)[["dia", "estacion", "hora", "p_ori", "clima", "p_cal", "pro_vel", "vel_cal"]]


def registrar(p):
    """Guarda la predicción hecha ANTES de la ventana: es la prueba limpia para decidir el cambio."""
    n = p.assign(dia=p["dia"].dt.strftime("%Y-%m-%d")).round(3)
    if DIARIA.exists():
        v = pd.read_csv(DIARIA)
        n = pd.concat([v[~v["dia"].isin(n["dia"])], n])
    n.to_csv(DIARIA, index=False)


def marcador(horarias):
    """Cómo van el original y el calibrado en los días ya registrados."""
    if not DIARIA.exists():
        return None
    p = pd.read_csv(DIARIA)
    p["dia"] = pd.DatetimeIndex(pd.to_datetime(p["dia"])).tz_localize(c.TZ)
    y = []
    for d, e, k in zip(p["dia"], p["estacion"], p["hora"]):
        h, t = horarias.get(e), d + pd.Timedelta(hours=k)
        v = h["dir"].get(t, np.nan) if h is not None else np.nan
        y.append(np.nan if np.isnan(v) else float(m.favorable(v)))
    p = p.assign(y=y).dropna(subset=["y"])
    return None if p.empty else {"dias": p["dia"].nunique(), "original": puntaje(p, "p_ori"), "calibrado": puntaje(p, "p_cal"), "clima": puntaje(p, "clima")}


def linea(p, mar):
    """Texto para el mensaje diario."""
    peor = p.groupby("hora")["p_cal"].min()
    ok = [k for k in HORAS if all(peor[q] >= AVISO for q in HORAS if q >= k)]
    t = ("🧪 Calibrado (en prueba): favorable en todas las estaciones " +
         (f"desde las {ok[0]}:00" if ok else "sin hora segura en la ventana") + f"; mínimo {100 * peor.min():.0f} % a las {peor.idxmin()}:00.")
    if mar:
        a, b, k = mar["original"], mar["calibrado"], mar["clima"]
        t += (f" Van {mar['dias']} días de prueba: de {a['malas']} horas no favorables, el original avisó {a['avisadas']}, "
              f"la climatología {k['avisadas']} y el calibrado {b['avisadas']} (falsas alarmas: {a['falsas']}, {k['falsas']} y {b['falsas']}).")
    return t
