"""Descarga de REDMET (lecturas de 15 min) para las estaciones pedidas.
El repositorio es público: los datos se guardan CIFRADOS y aquí solo se imprimen nombres, fechas y conteos."""
import base64, gzip, hashlib, os, re, sys, threading, time, traceback, unicodedata
import json
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import pandas as pd
import requests
from cryptography.fernet import Fernet
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import padding

BASE = "https://redmet.icc.org.gt/ws/"
INICIO = "2022-01"
# Las nueve estaciones de 2016 a 2026 ya están en historico/. Esta corrida agrega las tres de Sipacate.
PEDIDAS = ["la joya", "san antonio ev", "bonanza"]
SALIDA = Path("historico")


class Aviso(Exception):
    pass


def limpio(s):
    return re.sub(r"\s+", " ", unicodedata.normalize("NFD", str(s)).encode("ascii", "ignore").decode().lower()).strip()


def pedir(ruta, params=None):
    estado = ""
    for i in range(5):
        try:
            r = requests.get(BASE + ruta, params=params, auth=(os.environ["REDMET_USER"], os.environ["REDMET_PASS"]), timeout=240,
                             headers={"Accept": "application/json", "Content-Type": "application/json"})
            if r.ok:
                return r.json()
            estado = f"HTTP {r.status_code}"
            if r.status_code in (401, 403):
                break
        except (requests.RequestException, ValueError) as e:
            estado = type(e).__name__
        time.sleep(8 * (i + 1))
    raise Aviso(f"{ruta}: {estado}")


def recorrer(o, es, clave=None):
    if isinstance(o, dict):
        if es(o):
            yield clave, o
            return
        for k, v in o.items():
            yield from recorrer(v, es, k if str(k).isdigit() else clave)
    elif isinstance(o, list):
        for v in o:
            yield from recorrer(v, es, clave)


def cifrar(datos):
    """Sobre: una llave por archivo, que se abre con CLAVE_DATOS o con la llave de entrega."""
    frase = os.environ.get("CLAVE_DATOS", "")
    if len(frase) < 20:
        raise Aviso("CLAVE_DATOS falta o es muy corta.")
    k = Fernet.generate_key()
    pub = serialization.load_pem_public_key(Path("entrega.pub").read_bytes())
    a = Fernet(base64.urlsafe_b64encode(hashlib.sha256(frase.encode()).digest())).encrypt(k)
    b = pub.encrypt(k, padding.OAEP(padding.MGF1(hashes.SHA256()), hashes.SHA256(), None))
    cab = json.dumps({"clave_datos": a.decode(), "entrega": base64.b64encode(b).decode()}).encode()
    return cab + b"\n" + Fernet(k).encrypt(gzip.compress(datos))


def main():
    SALIDA.mkdir(exist_ok=True)
    nombre = lambda x: next((x[k] for k in ("estacion", "nombre", "nombre_estacion", "finca", "descripcion") if isinstance(x.get(k), str)), "")
    ident = lambda x: next((x[k] for k in ("estacionid", "id", "estacion_id") if k in x), None)
    lista = [x for _, x in recorrer(pedir("redmet/estaciones"), lambda d: ident(d) is not None and nombre(d) != "")]
    print("Estaciones que ve la cuenta:", len(lista))
    if lista:
        print("Campos de la lista:", sorted(lista[0]))
    ids = {}
    for p in PEDIDAS:
        h = [(int(ident(x)), nombre(x)) for x in lista if p in limpio(nombre(x))]
        print(f"  {p}: {h}")
        exactas = [y for y in h if limpio(y[1]) == p] or h
        if len(exactas) != 1:
            raise Aviso(f"'{p}' no tiene una única estación.")
        ids[exactas[0][0]] = exactas[0][1]
    (SALIDA / "estaciones_sipacate.json.enc").write_bytes(cifrar(json.dumps([x for x in lista if int(ident(x)) in ids]).encode()))

    es_lectura = lambda d: "fecha" in d and any(not isinstance(v, (dict, list)) for k, v in d.items() if k != "fecha")
    candado, campos = threading.Lock(), set()

    def mes(m):
        try:
            r = pedir("redmet/estaciones/lecturas", {"fechaini": f"{m.start_time:%Y-%m-%d %H:%M}", "fechafin": f"{m.end_time:%Y-%m-%d %H:%M}",
                                                      "tipo": "fecha", "estacionids[]": list(ids)})
        except Aviso as e:
            return m, None, str(e)
        f = []
        for clave, d in recorrer(r, es_lectura):
            i = d.get("estacionid") or clave
            if i is not None and int(i) in ids:
                f.append({**{k: v for k, v in d.items() if not isinstance(v, (dict, list))}, "estacionid": int(i)})
        with candado:
            campos.update(k for x in f[:50] for k in x)
        t = pd.DataFrame(f)
        return m, t, ""

    fallas, partes = [], []
    meses = list(pd.period_range(INICIO, pd.Timestamp.now(tz="America/Guatemala").tz_localize(None), freq="M"))
    with ThreadPoolExecutor(3) as ex:
        for m, t, e in ex.map(mes, meses):
            if t is None:
                fallas.append(str(m)); print(m, e, flush=True); continue
            n = t["estacionid"].value_counts() if len(t) else {}
            print(m, " ".join(f"{i}:{n.get(i, 0)}" for i in ids), flush=True)
            if len(t):
                partes.append(t)
    print("Campos de las lecturas:", sorted(campos))
    todo = pd.concat(partes, ignore_index=True)
    todo["fecha"] = todo["fecha"].astype(str)
    for (i, a), d in todo.groupby(["estacionid", todo["fecha"].str[:4]]):
        d = d.dropna(axis=1, how="all").drop_duplicates().sort_values("fecha")
        (SALIDA / f"estacion_{i}_{a}.csv.enc").write_bytes(cifrar(d.to_csv(index=False).encode()))
    for i, d in todo.groupby("estacionid"):
        print(f"{ids[i]}: {len(d)} registros, {d['fecha'].min()} a {d['fecha'].max()}")
    if fallas:
        print("MESES SIN DESCARGAR:", fallas)


try:
    main()
except Aviso as e:
    print("ERROR:", e); sys.exit(1)
except Exception as e:      # sin el texto del error: podría traer lecturas
    print("ERROR", type(e).__name__, [x.lineno for x in traceback.extract_tb(e.__traceback__)]); sys.exit(1)
# Actualizado el 30-dic-2026, 08:50
