"""REDMET: descarga, cifrado y lectura de las estaciones.
REGLA: aquí nunca se imprime una lectura (los registros de Actions son públicos)."""
import base64
import gzip
import hashlib
import io
import json
import os
import time

import numpy as np
import pandas as pd
import requests
from cryptography.fernet import Fernet, InvalidToken

import config as c

COLUMNAS = ["fecha", "velocidad_viento", "direccion_viento", "temperatura", "radiacion",
            "humedad_relativa", "precipitacion", "presion_atmosferica"]


class ErrorValidacion(Exception):
    """Error con un mensaje seguro para mostrar en un registro público."""


# ---------- API ----------
_forma = None    # forma de enviar los parámetros que aceptó la API


def _formas(ids, base):
    yield "estacionids[]", {"params": {**base, "estacionids[]": ids}}
    yield "json", {"data": json.dumps({**base, "estacionids": ids})}
    yield "estacionids[i]", {"params": {**base, **{f"estacionids[{i}]": x for i, x in enumerate(ids)}}}
    yield "estacionids=[..]", {"params": {**base, "estacionids": json.dumps(ids)}}


def _registros(obj, clave=None):
    """Recorre la respuesta (agrupada por ID de estación) y entrega (id, registro)."""
    if isinstance(obj, dict):
        if "fecha" in obj and "velocidad_viento" in obj:
            yield int(obj.get("estacionid") or clave), obj
        else:
            for k, v in obj.items():
                yield from _registros(v, k if str(k).isdigit() else clave)
    elif isinstance(obj, list):
        for v in obj:
            yield from _registros(v, clave)


def pedir(ini, fin, ids):
    """Lecturas crudas entre dos fechas: lista de (id, registro)."""
    global _forma
    usuario, clave = os.environ.get("REDMET_USER"), os.environ.get("REDMET_PASS")
    if not usuario or not clave:
        raise ErrorValidacion("Faltan los secrets REDMET_USER / REDMET_PASS.")
    base = {"fechaini": f"{pd.Timestamp(ini):%Y-%m-%d %H:%M}",
            "fechafin": f"{pd.Timestamp(fin):%Y-%m-%d %H:%M}", "tipo": "fecha"}
    estado = "sin respuesta"
    for nombre, kw in _formas(list(ids), base):
        if _forma and nombre != _forma:
            continue
        for intento in range(3):
            try:
                r = requests.get(c.REDMET_BASE + "redmet/estaciones/lecturas", auth=(usuario, clave), timeout=180,
                                 headers={"Accept": "application/json", "Content-Type": "application/json"}, **kw)
            except requests.RequestException as e:
                estado = type(e).__name__
                time.sleep(5 * (intento + 1))
                continue
            estado = f"HTTP {r.status_code}"
            if r.status_code in (401, 403):
                raise ErrorValidacion(f"REDMET rechazó el acceso ({estado}): revisar usuario, contraseña y permisos.")
            if r.status_code >= 500 or r.status_code == 429:
                time.sleep(10 * (intento + 1))
                continue
            if r.ok:
                try:
                    regs = [(i, x) for i, x in _registros(r.json()) if i in ids]
                except ValueError:
                    estado = "respuesta que no es JSON"
                    break
                if regs or _forma:
                    _forma = nombre
                    return regs
                estado = "respuesta sin registros"
            break
    if estado == "respuesta sin registros":
        return []
    raise ErrorValidacion(f"REDMET no entregó lecturas: {estado}.")


def a_tabla(regs):
    """Registros crudos → {id: tabla}, sin convertir unidades ni hora (se guarda tal como llega)."""
    res = {}
    for i in {i for i, _ in regs}:
        d = pd.DataFrame([x for j, x in regs if j == i]).reindex(columns=COLUMNAS)
        d["fecha"] = pd.to_datetime(d["fecha"], errors="coerce").dt.strftime("%Y-%m-%d %H:%M:%S")
        for col in COLUMNAS[1:]:
            d[col] = pd.to_numeric(d[col], errors="coerce")
        res[i] = d.dropna(subset=["fecha"]).drop_duplicates("fecha", keep="last").sort_values("fecha")
    return res


# ---------- Cifrado ----------
def _fernet():
    frase = os.environ.get("CLAVE_DATOS", "")
    if len(frase) < 20:
        raise ErrorValidacion("CLAVE_DATOS falta o es muy corta: usar 20 caracteres o más "
                              "(los archivos cifrados son públicos y una frase corta se puede adivinar).")
    return Fernet(base64.urlsafe_b64encode(hashlib.sha256(frase.encode()).digest()))


def ruta(est, mes):
    return c.DATOS / f"estacion_{est}_{mes}.csv.enc"


def leer_mes(est, mes):
    p = ruta(est, mes)
    if not p.exists():
        return pd.DataFrame(columns=COLUMNAS)
    try:
        return pd.read_csv(io.BytesIO(gzip.decompress(_fernet().decrypt(p.read_bytes()))))
    except InvalidToken:
        raise ErrorValidacion("No se pudo descifrar: CLAVE_DATOS no es la misma con que se guardó.") from None


def guardar(est, nuevo):
    """Une lo nuevo con lo guardado, por mes. Devuelve cuántas lecturas se agregaron."""
    agregadas = 0
    for mes, d in nuevo.groupby(nuevo["fecha"].str[:7]):
        antes = leer_mes(est, mes)
        junto = d if antes.empty else pd.concat([antes, d])
        junto = junto.drop_duplicates("fecha", keep="last").sort_values("fecha").reset_index(drop=True)
        if not antes.empty and junto.to_csv(index=False) == antes.to_csv(index=False):
            continue
        agregadas += len(junto) - len(antes)
        c.DATOS.mkdir(exist_ok=True)
        ruta(est, mes).write_bytes(_fernet().encrypt(gzip.compress(junto.to_csv(index=False).encode())))
    return agregadas


# ---------- Lectura para el análisis ----------
def exigir_formato():
    if None in (c.FECHA_EN, c.VEL_UNIDAD, c.DIR_DE_DONDE_VIENE):
        raise ErrorValidacion("Falta confirmar hora, unidad y convención de dirección (fase 0) en config.py.")


def leer(est, desde=None):
    """Serie de 15 min: hora de Guatemala, km/h y dirección DE DONDE VIENE."""
    exigir_formato()
    meses = sorted(p.name.split("_")[2][:7] for p in c.DATOS.glob(f"estacion_{est}_*.csv.enc"))
    if desde is not None:
        meses = [m for m in meses if m >= f"{pd.Timestamp(desde) - pd.Timedelta(days=1):%Y-%m}"]
    partes = [leer_mes(est, m) for m in meses]
    if not partes:
        return pd.DataFrame({"vel": [], "dir": []}, index=pd.DatetimeIndex([], tz=c.TZ, name="fecha"))
    d = pd.concat(partes)
    t = pd.DatetimeIndex(pd.to_datetime(d["fecha"]), name="fecha")
    t = t.tz_localize("UTC").tz_convert(c.TZ) if c.FECHA_EN == "utc" else t.tz_localize(c.TZ)
    vel = d["velocidad_viento"].to_numpy(float) * (3.6 if c.VEL_UNIDAD == "ms" else 1)
    dire = d["direccion_viento"].to_numpy(float)
    vel = np.where((vel >= 0) & (vel <= 200), vel, np.nan)       # fuera de rango = sin dato
    dire = np.where((dire >= 0) & (dire <= 360), dire, np.nan)
    if not c.DIR_DE_DONDE_VIENE:
        dire = dire + 180
    s = pd.DataFrame({"vel": vel, "dir": dire % 360}, index=t).sort_index()
    return s if desde is None else s[s.index >= desde]


def por_hora(s):
    """15 min → hora. La hora H reúne las lecturas de H−30 a H+15 min, porque el pronóstico
    da el viento al instante H. Dirección con promedio vectorial; se exigen 2 lecturas."""
    r = np.deg2rad(s["dir"])
    d = pd.DataFrame({"u": s["vel"] * np.sin(r), "v": s["vel"] * np.cos(r), "vel": s["vel"], "max": s["vel"]})
    g = d.groupby((d.index + pd.Timedelta(minutes=30)).floor("h"))
    h = g.agg({"u": "mean", "v": "mean", "vel": "mean", "max": "max"})
    n = g["u"].count()
    h["dir"] = np.rad2deg(np.arctan2(h["u"], h["v"])) % 360
    h.loc[(n < 2) | (np.hypot(h["u"], h["v"]) < 0.1), "dir"] = np.nan    # calma: sin dirección
    h["u"], h["v"] = -h["u"], -h["v"]        # hacia dónde va: u = este, v = norte
    h.loc[n < 2, ["u", "v", "vel"]] = np.nan
    return h[["vel", "max", "dir", "u", "v"]]
