"""Lectura simple del resultado: ¿hay relación entre pronóstico y estaciones? ¿qué conviene hacer?
Los umbrales son un punto de partida: ajustarlos cuando haya más días comparados."""
import numpy as np
import pandas as pd

import config as c
import metricas as m

RUMBOS = ["norte", "noreste", "este", "sureste", "sur", "suroeste", "oeste", "noroeste"]
AVISO = "Esta información es una guía. Si el ICC tiene una alerta vigente, se sigue la alerta."


def hhmm(h):
    return f"{int(h):02d}:{round(h % 1 * 60):02d}"


def rumbo(s):
    """Hacia dónde va el viento en un grupo de horas (promedio vectorial)."""
    r = np.deg2rad(s)
    d = np.rad2deg(np.arctan2(np.sin(r).mean(), np.cos(r).mean())) + 180
    return RUMBOS[int((d % 360 + 22.5) // 45) % 8]


def _nivel(acierto, error):
    if acierto < 60 or error > 60:
        return "NO"
    return "SÍ" if acierto >= 80 and error <= 45 else "PARCIAL"


def relacion(tabla_dia, dia, recientes, pro_hoy, ahora):
    """Compara la ventana del día evaluado y, aparte, las horas ya medidas de hoy."""
    f = f"{dia:%d/%m}"
    if tabla_dia is None or tabla_dia.empty:
        r = {"nivel": "SIN DATOS", "texto": f"Las estaciones no tienen datos suficientes de la ventana del {f}."}
    else:
        n = tabla_dia["horas"].sum()
        ac = 100 * tabla_dia["aciertos"].sum() / n
        er = (tabla_dia["error_dir"] * tabla_dia["horas"]).sum() / n
        se = (tabla_dia["sesgo_vel"] * tabla_dia["horas"]).sum() / n
        r = {"nivel": _nivel(ac, er)}
        que = {"SÍ": "El viento se comportó como lo indicaba el pronóstico",
               "PARCIAL": "El viento se pareció al pronóstico, aunque con diferencias",
               "NO": "El viento fue distinto a lo pronosticado"}[r["nivel"]]
        vel = ("con velocidad parecida" if abs(se) < 2 else
               f"con {abs(se):.0f} km/h {'menos' if se > 0 else 'más'} de lo pronosticado")
        r["texto"] = f"{que} el {f}: coincidió en {ac:.0f} % de las horas, con {er:.0f}° de diferencia en la dirección y {vel}."
    if pro_hoy is not None:
        j = pd.concat([m.del_dia(h, ahora.normalize())[["dir"]].join(pro_hoy[["dir"]].add_suffix("_p"), how="inner").dropna()
                       for h in recientes.values()])
        if len(j) >= 4 and dia != ahora.normalize():
            ac = 100 * (m.favorable(j["dir"]) == m.favorable(j["dir_p"])).mean()
            r["texto"] += f" Hoy, hasta las {j.index.hour.max():02d}:00, coincide en {ac:.0f} % de las horas."
    return r


def tramos(pro, dia, ini, fin):
    """Horarios favorables dentro de [ini, fin]; terminan 30 min antes del cambio de dirección."""
    fav = m.favorable(m.del_dia(pro, dia)["dir"])
    fav = dict(zip(fav.index.hour, fav))
    res, a = [], None
    for h in range(int(ini), int(np.ceil(fin)) + 2):
        if fav.get(h, False) and a is None:
            a = h
        elif not fav.get(h, False) and a is not None:
            res.append((a, h - 1.5))
            a = None
    if a is not None:
        res.append((a, fin))
    res = [(max(x, ini), min(y, fin)) for x, y in res]
    return [(x, y) for x, y in res if y - x >= 1]


def decidir(pro, prob, dia, nivel_relacion, horas_desacuerdo, calibrado=False):
    if pro is None or m.ventana(pro, dia).empty:
        return {"color": "gris", "titulo": "SIN PRONÓSTICO", "texto": "No se dispone del pronóstico de este día para emitir una recomendación.", "zonas": ""}
    v = m.ventana(pro, dia)
    clim = tramos(pro, dia, *map(float, c.VENTANA))
    buf = tramos(pro, dia, *c.VENTANA_BUFFER)
    completo = clim == [tuple(map(float, c.VENTANA))]
    txt = lambda t: " y ".join(f"{hhmm(a)}–{hhmm(b)}" for a, b in t) or "no recomendado"
    viento = f"{'Pronóstico calibrado: viento' if calibrado else 'Viento'} hacia el {rumbo(v['dir'])}, hasta {v['vel'].max():.0f} km/h"
    pr = "sin dato de probabilidad" if prob is None else f"{prob:.0f} % de probabilidad favorable"
    zonas = f"Buffer: {txt(buf)} · Climática y prevención: {txt(clim)}"
    if not clim or (prob is not None and prob < c.PROB_MEDIA):
        motivo = "va hacia el Pacífico en la ventana" if not clim else "es incierto en la ventana"
        return {"color": "rojo", "titulo": "NO SE RECOMIENDA QUEMAR", "texto": f"El viento {motivo} ({pr}).",
                "zonas": "Ninguna zona recomendable"}
    if nivel_relacion == "NO" and not calibrado:
        return {"color": "amarillo", "titulo": "ESPERAR Y VERIFICAR", "zonas": zonas,
                "texto": f"{viento}, {pr}, pero el pronóstico no coincidió en la última ventana medida. Se recomienda confirmar con las estaciones antes de iniciar."}
    if not completo:
        return {"color": "amarillo", "titulo": "QUEMAR SOLO EN EL HORARIO INDICADO", "zonas": zonas,
                "texto": f"{viento}, {pr}. Fuera de ese horario el viento va hacia el Pacífico."}
    dudas = [t for si, t in ((prob is None, "no hay dato de probabilidad"), (prob is not None and prob < c.PROB_ALTA, "la probabilidad es media"),
                             (nivel_relacion == "PARCIAL" and not calibrado, "el pronóstico coincidió solo en parte"),
                             (nivel_relacion == "SIN DATOS", "faltan datos de estaciones"),
                             (horas_desacuerdo >= c.GV_HORAS_MAL and not calibrado, "las corridas no coinciden")) if si]
    if dudas:
        return {"color": "amarillo", "titulo": "SE PUEDE QUEMAR, CON PRECAUCIÓN", "zonas": zonas,
                "texto": f"{viento}, {pr}. Se recomienda precaución porque {' y '.join(dudas)}."}
    return {"color": "verde", "titulo": "CONDICIONES FAVORABLES PARA QUEMAR", "zonas": zonas, "texto": f"{viento}, {pr}."}
