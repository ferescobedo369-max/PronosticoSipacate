"""Envío SOLO al chat personal (TELEGRAM_CHAT_VALIDACION). Nunca lee TELEGRAM_CHAT_ID (grupos)."""
import os
import re

import requests

from redmet import ErrorValidacion


def _destino():
    m = re.search(r"\d{6,}:[A-Za-z0-9_-]{30,}", os.environ.get("TELEGRAM_TOKEN", ""))
    chat = os.environ.get("TELEGRAM_CHAT_VALIDACION", "").strip()
    if not m or not chat:
        raise ErrorValidacion("Faltan los secrets TELEGRAM_TOKEN / TELEGRAM_CHAT_VALIDACION.")
    if not re.fullmatch(r"\d+", chat):       # los grupos y canales tienen id negativo o @nombre
        raise ErrorValidacion("TELEGRAM_CHAT_VALIDACION contiene un grupo o varios chats: no se envía nada.")
    return m.group(0), chat


def _enviar(metodo, datos, archivos=None):
    token, chat = _destino()
    try:
        r = requests.post(f"https://api.telegram.org/bot{token}/{metodo}", data={"chat_id": chat, **datos},
                          files=archivos, timeout=60)
    except requests.RequestException as e:
        raise ErrorValidacion(f"Telegram no respondió ({type(e).__name__}).") from None
    if not r.ok:
        raise ErrorValidacion(f"Telegram rechazó el envío (HTTP {r.status_code}). ¿Ya tocaste Iniciar en el bot?")
    print("Enviado al chat personal.")


def texto(t):
    _enviar("sendMessage", {"text": t})


def imagen(ruta, pie):
    with open(ruta, "rb") as f:
        _enviar("sendPhoto", {"caption": pie[:1024]}, {"photo": f})
