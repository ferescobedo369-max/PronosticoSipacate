"""Comparación pronóstico vs. observado."""
import numpy as np
import pandas as pd

import config as c
import redmet

RUTA = c.RESULTADOS / "metricas_diarias.csv"


def favorable(d):
    return (d >= c.FAVORABLE[0]) & (d <= c.FAVORABLE[1])


def dif_ang(a, b):
    return ((a - b + 180) % 360 - 180).abs()


def pronostico(corrida):
    """Pronóstico guardado por main en la fecha `corrida` (o None)."""
    f = f"{corrida:%Y%m%d}"
    p = c.PRONOSTICOS / f / f"Area_forecast_mean_median_{f}.csv"
    if not p.exists():
        return None
    d = pd.read_csv(p)
    t = pd.DatetimeIndex(pd.to_datetime(d["date"], utc=True)).tz_convert(c.TZ)
    return pd.DataFrame({"vel": d["wind_speed_10m_mean"].to_numpy(), "raf": d["wind_gusts_10m_mean"].to_numpy(),
                         "dir": d["wind_direction_10m_mean"].to_numpy() % 360}, index=t)


def del_dia(s, dia):
    return s[s.index.normalize() == dia]


def ventana(s, dia):
    s = del_dia(s, dia)
    return s[(s.index.hour >= c.VENTANA[0]) & (s.index.hour <= c.VENTANA[1])]


def hora_brisa(s, dia):
    """Primera hora favorable sostenida entre 06:00 y 18:00 (o NaN)."""
    d = del_dia(s, dia)["dir"].dropna()
    fav = dict(zip(d.index.hour, favorable(d)))
    for h in range(c.BRISA_DESDE, c.BRISA_HASTA - c.BRISA_SOSTENIDA + 2):
        if h == c.BRISA_DESDE and h not in fav:
            continue
        if all(fav.get(h + k, False) for k in range(c.BRISA_SOSTENIDA)):
            return float(h) if h == c.BRISA_DESDE or (h - 1) in fav else np.nan
    return np.nan


def comparar(obs, pro, dia):
    """Métricas de un día (obs ya por hora). None si no hay suficientes horas."""
    j = ventana(obs, dia).add_suffix("_o").join(ventana(pro, dia).add_suffix("_p"), how="inner").dropna(
        subset=["dir_o", "dir_p", "vel_o", "vel_p"])
    if len(j) < c.MIN_HORAS:
        return None
    fo, fp = favorable(j["dir_o"]), favorable(j["dir_p"])
    bo, bp = hora_brisa(obs, dia), hora_brisa(pro, dia)
    err, malas = dif_ang(j["dir_o"], j["dir_p"]).mean(), int((fo != fp).sum())
    return {
        "horas": len(j), "aciertos": int((fo == fp).sum()), "acierto_pct": round(100 * (fo == fp).mean(), 1),
        "horas_nofav_obs": int((~fo).sum()), "horas_nofav_pron": int((~fp).sum()),
        "horas_nofav_avisadas": int((~fo & ~fp).sum()),
        "error_dir": round(err, 1), "sesgo_vel": round((j["vel_p"] - j["vel_o"]).mean(), 1),
        "error_vel": round((j["vel_p"] - j["vel_o"]).abs().mean(), 1),
        "supera15_pron": int((j["vel_p"] > c.LIMITE_VEL).any()),
        "supera15_obs": int((j["vel_o"] > c.LIMITE_VEL).any()),
        "brisa_pron": bp, "brisa_obs": bo, "desfase_brisa": bp - bo,
        "gran_variacion": int(abs(bp - bo) >= c.GV_DESFASE or err > c.GV_ERROR_DIR or malas >= c.GV_HORAS_MAL),
    }


def calcular(horarias, dias):
    filas, cache = [], {}
    for dia in dias:
        for ant in (0, 1, 2):
            corrida = dia - pd.DateOffset(days=ant)
            if corrida not in cache:
                cache[corrida] = pronostico(corrida)
            if cache[corrida] is None:
                continue
            for est, h in horarias.items():
                m = comparar(h, cache[corrida], dia)
                if m:
                    filas.append({"fecha": f"{dia:%Y-%m-%d}", "estacion": est, "anticipacion": ant, **m})
    return pd.DataFrame(filas)


def acumular(nuevas):
    """Agrega o reemplaza en la tabla pública y la devuelve completa."""
    k = ["fecha", "estacion", "anticipacion"]
    t = pd.read_csv(RUTA) if RUTA.exists() else pd.DataFrame()
    t = pd.concat([x for x in (t, nuevas) if not x.empty]) if len(t) or len(nuevas) else t
    if len(t):
        t = t.drop_duplicates(k, keep="last").sort_values(k).reset_index(drop=True)
        c.RESULTADOS.mkdir(exist_ok=True)
        t.to_csv(RUTA, index=False)
    return t


def resumen(t):
    """Acierto y, aparte, cuántas horas no favorables avisó: con viento casi siempre favorable
    en la ventana, el acierto solo puede salir alto sin que el modelo distinga los días malos."""
    if t is None or t.empty:
        return None
    n, nf = t["horas"].sum(), t["horas_nofav_obs"].sum()
    return {"dias": t["fecha"].nunique(), "acierto": 100 * t["aciertos"].sum() / n,
            "siempre_fav": 100 * (n - nf) / n, "nofav": int(nf), "avisadas": int(t["horas_nofav_avisadas"].sum()),
            "falsas": int((t["horas_nofav_pron"] - t["horas_nofav_avisadas"]).sum()),
            "gran_var": t.loc[(t["gran_variacion"] == 1) & (t["anticipacion"] == t["anticipacion"].min()), "fecha"].nunique()}


def desacuerdo(dia, corridas):
    """Horas de la ventana en que las corridas guardadas no coinciden de categoría."""
    f = [favorable(ventana(p, dia)["dir"]) for p in corridas if p is not None and len(ventana(p, dia))]
    if len(f) < 2:
        return 0
    return int((pd.concat(f, axis=1).dropna().nunique(axis=1) > 1).sum())


def confianza(prob, acierto, horas_desacuerdo):
    if prob is None or np.isnan(prob):
        return "SIN DATO"
    if prob < c.PROB_MEDIA or horas_desacuerdo >= c.GV_HORAS_MAL:
        return "BAJA"
    if prob >= c.PROB_ALTA and acierto is not None and acierto >= c.ACIERTO_ALTO:
        return "ALTA"
    return "MEDIA"
