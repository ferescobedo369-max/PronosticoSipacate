"""Fase 0: confirma el formato de la API. No guarda nada.
En el registro: claves, cantidad, formato de fecha y rango de magnitud de la velocidad.
Las pistas para decidir hora, unidad y dirección van solo al chat personal."""
import re

import numpy as np
import pandas as pd

import metricas as m
import redmet
import telegram
from config import TZ
from seguro import correr


def main():
    ahora = pd.Timestamp.now(tz=TZ).tz_localize(None).floor("min")
    dia = ahora.normalize() - pd.Timedelta(days=1)
    regs = redmet.pedir(dia + pd.Timedelta(hours=12), dia + pd.Timedelta(hours=13), [75])
    if not regs:
        raise redmet.ErrorValidacion("La Joya no devolvió registros para la hora de prueba (ayer 12:00–13:00).")
    vel = pd.to_numeric(pd.Series([x["velocidad_viento"] for _, x in regs]), errors="coerce").max()
    print("Parámetros aceptados como:", redmet._forma)
    print("Claves:", sorted(regs[0][1]))
    print("Registros en 1 hora:", len(regs))
    print("Formato de fecha:", re.sub(r"\d", "9", str(regs[0][1]["fecha"])))
    print("Magnitud de la velocidad:", "sin dato" if np.isnan(vel) else "menos de 10" if vel < 10 else "10 o más")

    # Pistas con 7 días de La Joya, solo en memoria
    d = redmet.a_tabla(redmet.pedir(ahora - pd.Timedelta(days=7), ahora + pd.Timedelta(hours=7), [75]))[75]
    t = pd.to_datetime(d["fecha"])
    luz = d["radiacion"].groupby(t.dt.hour).mean()
    centro = (luz * luz.index).sum() / luz.sum() if luz.sum() > 0 else np.nan
    adelanto = (t.max() - ahora).total_seconds() / 3600
    hora = "UTC" if centro > 15 or adelanto > 2 else "hora de Guatemala" if centro < 14 else "no concluyente"

    lt = t.dt.tz_localize("UTC").dt.tz_convert(TZ) if hora == "UTC" else t.dt.tz_localize(TZ)
    s = pd.DataFrame({"vel": d["velocidad_viento"].to_numpy(float), "dir": d["direccion_viento"].to_numpy(float) % 360},
                     index=pd.DatetimeIndex(lt))
    h = redmet.por_hora(s)
    pares = [m.ventana(h, x).join(m.ventana(p, x).add_suffix("_p")) for x in sorted(set(h.index.normalize()))
             if (p := m.pronostico(x)) is not None]
    j = pd.concat(pares).dropna()
    razon = j["vel"].mean() / j["vel_p"].mean()
    e1, e2 = m.dif_ang(j["dir"], j["dir_p"]).mean(), m.dif_ang(j["dir"] + 180, j["dir_p"]).mean()
    telegram.texto(
        "VALIDACIÓN · Fase 0 (formato de REDMET, La Joya, 7 días)\n\n"
        f"Hora: parece {hora}. La radiación se centra a las {centro:.1f} h y la última lectura es {t.max():%d/%m %H:%M}.\n"
        f"Velocidad: estación / pronóstico = {razon:.2f} (cerca de 1 sugiere km/h; cerca de 0.28, m/s).\n"
        f"Dirección: error medio {e1:.0f}° si es de dónde viene, {e2:.0f}° si es hacia dónde va. Vale la menor.\n\n"
        "Comparar con el portal antes de confirmarlo en config.py.")


if __name__ == "__main__":
    correr(main)
