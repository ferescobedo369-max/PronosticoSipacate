"""Uso diario del pronóstico calibrado y mejora automática, siempre en validación.

 - Cada mañana se guarda lo que dijo cada método ANTES de que ocurra (resultados/prueba_diaria/).
 - Las variables de error reciente (últimos 7 días) adaptan la corrección día a día.
 - Cada 28 días se ajusta un ASPIRANTE con los datos nuevos. Compite 28 días en paralelo con el TITULAR
   y lo reemplaza solo si tuvo menos error en esos días. Así nunca se cambia por un modelo peor.
"""
import numpy as np
import pandas as pd

import config as c
import mos

REGISTRO = c.RESULTADOS / "prueba_diaria"        # un archivo por mes
CAMBIOS = c.RESULTADOS / "cambios_modelo.csv"
CICLO = 28
COL = mos.OBJ + ["p"]


def pronosticar(hoy, ahora):
    """Pronóstico del titular para 3 días (y del aspirante, si hay). None si falta la corrida o el modelo."""
    tit = mos.cargar("titular")
    if tit is None:
        print("Calibrado: aún no hay modelo (orden `entrenar`).")
        return None
    obs = mos.observado()
    datos = mos.preparar(obs, desde=hoy - pd.Timedelta(days=12))
    r = mos.predecir(tit, datos, hoy)
    if r is None:
        print("Calibrado: falta el pronóstico de hoy en main.")
        return None
    r["rlo"], r["rhi"] = (tit["rango"].reindex(pd.MultiIndex.from_frame(r[["estacion", "hora"]])).to_numpy() + r[["vel"]].to_numpy()).T
    asp = mos.cargar("aspirante")
    registrar(r, obs, asp, datos, hoy, ahora)
    return {"pred": r, "obs": obs, "datos": datos, "titular": tit, "aspirante": asp}


def registrar(r, obs, asp, datos, hoy, ahora):
    base = r[["corrida", "fecha", "lead", "hora", "estacion"]]
    filas = [base.assign(modelo="Titular", **{k: r[k] for k in COL}),
             base.assign(modelo="ECMWF original", u=r["u10"], v=r["v10"], vel=r["vel10"], p=(r["v10"] >= 0) * 1.0)]
    for e, o in obs.items():
        q = base[base["estacion"] == e]
        cl = mos.climatologia(o[o.index < hoy])[q["fecha"].dt.month - 1, q["hora"]]
        filas.append(q.assign(modelo="Climatología", **dict(zip(COL, cl.T))))
    if asp:
        a = mos.predecir(asp, datos, hoy)
        filas.append(base.assign(modelo="Aspirante", **{k: a[k] for k in COL}))
    n = pd.concat(filas)
    # Solo cuenta lo que aún no ha ocurrido, en horas de monitoreo
    n = n[(n["fecha"] > ahora) & n["hora"].isin(mos.HORAS_EVAL)].round(3)
    p = REGISTRO / f"{hoy:%Y-%m}.csv"
    REGISTRO.mkdir(parents=True, exist_ok=True)
    if p.exists():
        v = pd.read_csv(p, parse_dates=["corrida", "fecha"])
        n = pd.concat([v, n]).drop_duplicates(["corrida", "fecha", "estacion", "modelo"], keep="first")   # no se reescribe lo ya dicho
    n.to_csv(p, index=False)


def fijar_lo_dicho(cal, hoy):
    """Usa lo que se pronosticó esta mañana (ya registrado), no un cálculo nuevo: así la comparación es justa."""
    p = REGISTRO / f"{hoy:%Y-%m}.csv"
    if not p.exists():
        return
    v = pd.read_csv(p, parse_dates=["corrida", "fecha"])
    v = v[(v["modelo"] == "Titular") & (v["corrida"] == hoy)].set_index(["fecha", "estacion"])[COL]
    i = pd.MultiIndex.from_frame(cal["pred"][["fecha", "estacion"]])
    d = cal["pred"]["vel"].copy()
    for k in COL:
        n = v[k].reindex(i).to_numpy()
        cal["pred"][k] = np.where(np.isnan(n), cal["pred"][k], n)
    for k in ("rlo", "rhi"):
        cal["pred"][k] += cal["pred"]["vel"] - d


def avance(obs, hoy, ahora):
    """Cómo va hoy: errores hora por hora de lo dicho esta mañana, solo con horas ya completas."""
    t = _emparejado(obs, hoy)
    if t is None:
        return None
    t = t[(t["corrida"] == hoy) & (t["lead"] == 0) & (t["fecha"] + pd.Timedelta(minutes=15) <= ahora)]
    t = t[t["modelo"].isin(["Titular", "ECMWF original"])]
    if t.empty:
        return None
    r = []
    for n, g in t.groupby("modelo"):
        q = mos.perdidas(g.rename(columns={k: f"m|{k}" for k in COL}), "m")
        r.append(g[["estacion", "hora", "modelo", "p"]].assign(error_dir=q["dir"], error_vel=q["vel"], sesgo_vel=q["sesgo"], acierto=1 - q["fallo"]))
    return pd.concat(r)


def _emparejado(obs, desde=None):
    f = sorted(REGISTRO.glob("*.csv"))
    if not f:
        return None
    t = pd.concat([pd.read_csv(x, parse_dates=["corrida", "fecha"]) for x in f])
    if desde is not None:
        t = t[t["corrida"] >= desde]
    partes = []
    for e, g in t.groupby("estacion"):
        y = obs[e].reindex(g["fecha"])
        partes.append(g.assign(**{f"y_{k}": y[k].to_numpy() for k in mos.OBJ}, y_dir=y["dir"].to_numpy()))
    t = pd.concat(partes).dropna(subset=["y_u", "y_dir"])
    t["y_fav"] = mos.c_fav(t["y_dir"])
    return t if len(t) else None


def _errores(t):
    r = {}
    for n, g in t.groupby("modelo"):
        q = mos.perdidas(g.rename(columns={k: f"m|{k}" for k in COL}), "m").mean()
        r[n] = {"dias": g["corrida"].nunique(), "vector": q["vector"], "dir": q["dir"], "vel": q["vel"], "acierto": 100 * (1 - q["fallo"])}
    return r


def marcador(obs):
    t = _emparejado(obs)
    return None if t is None else _errores(t)


def revisar_modelo(hoy, obs):
    """Compite, promueve y crea aspirantes. Devuelve un texto si hubo un cambio."""
    tit, asp = mos.cargar("titular"), mos.cargar("aspirante")
    aviso, nota = None, None
    if asp is not None:
        if (hoy - asp["hasta"]).days < CICLO:
            return None
        t = _emparejado(obs, asp["hasta"])
        if t is None:
            return None
        k = ["corrida", "fecha", "estacion"]
        t = t[t["modelo"].isin(["Titular", "Aspirante"])]
        t = t[t.groupby(k)["modelo"].transform("nunique") == 2]
        if t["corrida"].nunique() < 20:           # pocos días comparables: se espera
            return None
        e = _errores(t)
        gana = e["Aspirante"]["vector"] < e["Titular"]["vector"]
        nota = {"fecha": f"{hoy:%Y-%m-%d}", "dias": e["Titular"]["dias"], "error_titular": round(e["Titular"]["vector"], 3),
                "error_aspirante": round(e["Aspirante"]["vector"], 3), "resultado": "reemplaza" if gana else "se mantiene"}
        if gana:
            mos.guardar(asp, "titular")
            tit = asp
        aviso = ("El modelo se actualizó: la versión nueva tuvo menos error en los últimos días." if gana
                 else "Se probó una versión nueva del modelo, no mejoró y se mantiene la actual.")
    elif (hoy - tit["hasta"]).days < CICLO:
        return None
    nuevo = mos.ajustar_final(mos.preparar(obs), "Estaciones + ECMWF", hoy, tit["bases"])
    nuevo["rango"] = tit["rango"]
    mos.guardar(nuevo, "aspirante")
    if nota:
        v = pd.read_csv(CAMBIOS) if CAMBIOS.exists() else pd.DataFrame()
        pd.concat([v, pd.DataFrame([nota])]).to_csv(CAMBIOS, index=False)
    print("Modelo: aspirante nuevo en competencia.")
    return aviso
