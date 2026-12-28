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


# ---------- Uso diario ----------
R_ALTO = .40
ETIQUETA = {12: "11:30", 13: "12:30", 14: "13:30", 15: "14:30"}      # la hora h empieza media hora antes


def clasificar(inicios, riesgos, alerta_icc=False):
    """inicios y riesgos: {estación: valor}. Devuelve verde, amarillo o rojo."""
    altos = sum(r is not None and r >= R_ALTO for r in riesgos.values())
    if alerta_icc or altos >= 2 or sum(i is None for i in inicios.values()) >= 2:
        return "rojo"
    return "amarillo" if altos or any(i is None or i > 12 for i in inicios.values()) else "verde"


def riesgo_de_hoy(cal, dia):
    """Riesgo por estación con las señales de esta mañana. {} si aún no hay modelo de riesgo."""
    import metricas
    mod = mos.cargar("riesgo")
    p = cal["pred"][(cal["pred"]["corrida"] == dia) & (cal["pred"]["lead"] == 0)]
    if mod is None or p.empty:
        return {}
    t = []
    for e, g in p.groupby("estacion"):
        q = cal["datos"][e]
        q = q[(q["corrida"] == dia) & (q["lead"] == 0)].reset_index(drop=True)
        b = cal["titular"]["bases"][e].predict(q).add_prefix("Solo estaciones|").assign(fecha=q["fecha"])
        g = g.rename(columns={k: f"{CAL}|{k}" for k in ("u", "v", "vel", "p")}).assign(**{"ECMWF original|u": g["u10"], "ECMWF original|v": g["v10"]})
        t.append(g.merge(b, on="fecha"))
    r = tabla_dia(pd.concat(t, ignore_index=True), cal["datos"])
    ayer, f = dia - pd.Timedelta(days=1), metricas.pronostico((dia - pd.Timedelta(days=1)))
    r["err_ayer"] = np.nan
    if f is not None:
        f = f.set_axis(f.index.tz_localize(None))["dir"].reindex(pd.date_range(ayer + pd.Timedelta(hours=12), periods=5, freq="h"))
        r["err_ayer"] = [dif(f, cal["obs"][e]["dir"].reindex(f.index)).mean() for e in r["estacion"]]
    return dict(zip(r["estacion"], mod.predict(r)))


def atipicas(cal, dia, alerta):
    """Condiciones fuera de lo normal, comparadas con todos los pronósticos guardados."""
    import corridas
    f = corridas.leer()
    f["lead"] = (f["fecha"].dt.normalize() - f["corrida"]).dt.days
    f = f[f["fecha"].dt.hour.isin(HORAS)]
    hoy = f[(f["fecha"].dt.normalize() == dia) & (f["corrida"] == cal["pred"]["corrida"].max())]
    r = []
    if alerta:
        r.append("alerta de frente frío emitida por el ICC")
    if hoy.empty:
        return r
    h = f[f["lead"] == 0].groupby("corrida")[["raf", "vel10"]].max()
    if hoy["raf"].max() > h["raf"].quantile(.95):
        r.append(f"ráfagas de hasta {hoy['raf'].max():.0f} km/h, superiores a lo habitual")
    if "lluvia" in hoy and hoy["lluvia"].sum() >= .5:
        r.append(f"lluvia pronosticada en la ventana ({hoy['lluvia'].sum():.0f} mm)")
    p = cal["pred"][cal["pred"]["fecha"].dt.normalize().eq(dia) & cal["pred"]["hora"].isin(HORAS)]
    sur = (p.groupby("hora")["v"].mean() < 0).sum()
    if sur >= 2:
        r.append(f"viento hacia el Pacífico durante {sur} h de la ventana")
    if p["vel"].max() > 20:
        r.append(f"viento medio de hasta {p['vel'].max():.0f} km/h")
    o = pd.concat([x["v"].reindex(pd.date_range(dia - pd.Timedelta(days=1) + pd.Timedelta(hours=12), periods=5, freq="h")) for x in cal["obs"].values()], axis=1)
    if (o < 0).sum().max() >= 2:
        r.append("ingreso tardío de la brisa el día anterior")
    return r


def alerta_icc():
    """¿El ICC emitió una alerta de frente frío? Se usa la misma función del mensaje diario de main (solo lectura)."""
    import importlib.util
    import config as c
    p = c.PRONOSTICOS.parent / "6_Alertas_Telegram.py"
    if not p.exists():
        return None
    try:
        s = importlib.util.spec_from_file_location("alertas_main", p)
        m = importlib.util.module_from_spec(s)
        s.loader.exec_module(m)
        return m.estado_frente_icc()
    except Exception as e:
        print(f"No se pudo revisar la alerta del ICC ({type(e).__name__}).")
        return None


def decidir(cal, dia, nombres):
    """Semáforo y recomendación para `dia`."""
    p = cal["pred"][cal["pred"]["fecha"].dt.normalize().eq(dia) & cal["pred"]["hora"].isin(HORAS)]
    if p.empty:
        return None
    ini = {e: hora_inicio(g.set_index("hora")["p"]) for e, g in p.groupby("estacion")}
    es_hoy = dia == p["corrida"].iloc[0]
    rie = riesgo_de_hoy(cal, dia) if es_hoy else {}
    icc = alerta_icc() if es_hoy else None
    raras = atipicas(cal, dia, icc)
    col = clasificar(ini, rie, bool(icc))
    alto = [nombres[e] for e in ini if rie.get(e, 0) >= R_ALTO]
    tarde = {}
    for e, i in ini.items():
        if i != 12:
            tarde.setdefault(i, []).append(nombres[e])
    y = lambda v: v[0] if len(v) == 1 else ", ".join(v[:-1]) + " y " + v[-1]
    if icc:
        tit, txt = "NO SE RECOMIENDA QUEMAR: ALERTA VIGENTE DEL ICC", "Se recomienda seguir el protocolo y suspender las quemas hasta que el ICC levante la alerta."
    elif col == "rojo":
        tit = "EL PRONÓSTICO NO COINCIDE CON EL HORARIO ESTABLECIDO"
        txt = ("No se recomienda iniciar a las 11:30. Conviene esperar a que la estación marque viento hacia tierra adentro en 3 lecturas seguidas "
               "(30 min). Si a las 14:00 el viento no ha cambiado, lo mejor es suspender.")
    elif col == "amarillo":
        tit = "EL PRONÓSTICO COINCIDE PARCIALMENTE CON EL HORARIO"
        si = [f"a las {ETIQUETA[i]} en {y(v)}" for i, v in sorted((k, v) for k, v in tarde.items() if k)]
        resto = sum(map(len, tarde.values())) < len(ini)
        txt = f"Se recomienda iniciar {y(si)}." if si else ""
        if None in tarde:
            txt += f" En {y(tarde[None])} no se recomienda quemar."
        txt = (txt + (" En las demás estaciones se mantiene el horario de 11:30 a 16:00." if tarde and resto else "" if tarde
                      else "Se mantiene el horario de 11:30 a 16:00.")).strip()
        if alto:
            txt += f" En {y(alto)} conviene confirmar el viento en la estación antes de iniciar."
    else:
        tit, txt = "EL PRONÓSTICO COINCIDE CON EL HORARIO: 11:30–16:00", "Se recomienda mantener el horario establecido."
    import config as c
    rm = c.RESULTADOS / "margen_direccion.csv"
    mg = pd.read_csv(rm).set_index(["estacion", "hora"])["m80"] if rm.exists() else pd.Series(dtype=float)
    gr = lambda e, h: f" (±{mg[(e, h)]:.0f}°)" if (e, h) in mg.index else ""
    pr = y([f"{100 * g['p'].iloc[0]:.0f} % en {nombres[e]}{gr(e, g['hora'].iloc[0])}" for e, g in p.sort_values("hora").groupby("estacion", sort=False)])
    return {"color": col, "titulo": tit, "texto": txt, "zonas": f"Al inicio, la probabilidad de viento favorable es de {pr}. Entre paréntesis, el margen de dirección." +
            (f" Condiciones atípicas: {'; '.join(raras)}." if raras else ""), "raras": raras}
