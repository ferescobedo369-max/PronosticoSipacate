"""Tendencias de viento por estación, mes y zafra (solo valores agregados, se pueden publicar).

Uso: python 9_Tendencias.py
Escribe:
  resultados/tendencias_mensuales.csv  una fila por estación y mes
  resultados/tendencias_horarias.csv   perfil por estación, zafra, mes y hora del día
No escribe ni imprime lecturas individuales.
"""
import numpy as np
import pandas as pd

import config as c
import redmet
from seguro import correr

FAV_MIN, FAV_MAX = c.FAVORABLE


def zafra(t):
    """Noviembre–mayo. Ej.: nov-2026 y ene-2027 → 2026-2027."""
    y, m = t.year, t.month
    if m >= 11:
        return f"{y}-{y + 1}"
    if m <= 5:
        return f"{y - 1}-{y}"
    return "fuera de zafra"


def favorable(d):
    return (d >= FAV_MIN) & (d <= FAV_MAX)


def dir_media(vel, dire):
    """Promedio vectorial de la dirección (de dónde viene)."""
    r = np.deg2rad(dire)
    u, v = np.nanmean(vel * np.sin(r)), np.nanmean(vel * np.cos(r))
    return float(np.rad2deg(np.arctan2(u, v)) % 360) if np.hypot(u, v) > 0.05 else np.nan


def brisa_del_dia(h):
    """Primera hora (6–18) con 3 horas favorables seguidas."""
    h = h[(h.index.hour >= c.BRISA_DESDE) & (h.index.hour <= c.BRISA_HASTA)]
    fav = favorable(h["dir"]).to_numpy()
    for i in range(len(fav) - c.BRISA_SOSTENIDA + 1):
        if fav[i:i + c.BRISA_SOSTENIDA].all():
            return h.index[i].hour
    return np.nan


def resumen(s):
    hora = s.index.hour + s.index.minute / 60
    ven = (hora >= c.VENTANA[0]) & (hora <= c.VENTANA[1])
    buf = (hora >= c.VENTANA_BUFFER[0]) & (hora <= c.VENTANA_BUFFER[1])
    con_dir = s["dir"].notna() & (s["vel"] >= 0.5)          # en calma la dirección no cuenta
    pct = lambda m: round(100 * favorable(s.loc[m & con_dir, "dir"]).mean(), 1) if (m & con_dir).sum() >= 8 else np.nan
    h = redmet.por_hora(s)
    brisas = [brisa_del_dia(g) for _, g in h.groupby(h.index.date)]
    return {
        "lecturas": int(s["vel"].notna().sum()),
        "dias_con_dato": int(s["vel"].dropna().index.normalize().nunique()),
        "vel_prom": round(s["vel"].mean(), 2),
        "vel_max": round(s["vel"].max(), 2),
        "vel_prom_12_16": round(s.loc[ven, "vel"].mean(), 2),
        "vel_max_12_16": round(s.loc[ven, "vel"].max(), 2),
        "pct_favorable_buffer": pct(buf),           # 12:30–15:30
        "pct_favorable_prevencion": pct(ven),       # 12:00–16:00
        "pct_hacia_pacifico_dia": round(100 - pct(pd.Series(True, index=s.index).to_numpy()), 1),
        "pct_sobre15_12_16": round(100 * (s.loc[ven, "vel"] > c.LIMITE_VEL).mean(), 1) if ven.sum() else np.nan,
        "dir_media_12_16": round(dir_media(s.loc[ven, "vel"].to_numpy(), s.loc[ven, "dir"].to_numpy()), 1),
        "hora_brisa_mediana": float(np.nanmedian(brisas)) if np.isfinite(brisas).any() else np.nan,
    }


def main():
    mens, hor = [], []
    for est, info in c.ESTACIONES.items():
        s = redmet.leer(est).dropna(how="all")
        if s.empty:
            continue
        for mes, g in s.groupby(s.index.strftime("%Y-%m")):
            t = pd.Timestamp(mes + "-01")
            mens.append({"estacion": est, "nombre": info["nombre"], "mes": mes, "zafra": zafra(t), **resumen(g)})
            hh = g.index.hour
            for hr, gh in g.groupby(hh):
                ok = gh["dir"].notna() & (gh["vel"] >= 0.5)
                hor.append({"estacion": est, "nombre": info["nombre"], "mes": mes, "zafra": zafra(t), "hora": hr,
                            "vel_prom": round(gh["vel"].mean(), 2),
                            "pct_favorable": round(100 * favorable(gh.loc[ok, "dir"]).mean(), 1) if ok.sum() >= 4 else np.nan,
                            "dir_media": round(dir_media(gh["vel"].to_numpy(), gh["dir"].to_numpy()), 1)})
        print(f"Estación {est}: {s.index.strftime('%Y-%m').nunique()} meses resumidos")
    c.RESULTADOS.mkdir(exist_ok=True)
    pd.DataFrame(mens).to_csv(c.RESULTADOS / "tendencias_mensuales.csv", index=False)
    pd.DataFrame(hor).to_csv(c.RESULTADOS / "tendencias_horarias.csv", index=False)
    print("Tendencias guardadas")


if __name__ == "__main__":
    correr(main)
