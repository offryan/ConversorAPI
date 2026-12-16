import os
import re
import csv
import json
import mailbox
from datetime import date, datetime, timedelta
from email.errors import HeaderParseError
from email.header import decode_header

from icalendar import Calendar

CAMPOS_EVENTO = ["Resumo", "Início", "Fim", "Descrição", "Local"]
CAMPOS_MENSAGEM = ["De", "Para", "Assunto", "Data"]

_RFC2047_RE = re.compile(r"=\?[^?\s]+\?[bBqQ]\?[^?\s]*\?=(?:\s+=\?[^?\s]+\?[bBqQ]\?[^?\s]*\?=)*")


# ---------- Leitura ----------

def _decodificar_utf8_ou_cp1252(dado):
    try:
        return dado.decode("utf-8")
    except UnicodeDecodeError:
        return dado.decode("cp1252", "replace")


def _decodificar_bytes(dado, charset):
    """Bytes de cabeçalho em texto; sem charset declarado, tenta UTF-8 e depois Windows-1252."""
    charset = (charset or "").lower()
    if charset in ("", "unknown-8bit"):
        return _decodificar_utf8_ou_cp1252(dado)
    try:
        return dado.decode(charset, "replace")
    except LookupError:
        return _decodificar_utf8_ou_cp1252(dado)


def _decodificar_partes(valor):
    try:
        return decode_header(valor)
    except HeaderParseError:
        return [(str(valor), None)]


def _decodificar_rfc2047_em_texto(texto):
    def substituir(match):
        partes = []
        for dado, charset in _decodificar_partes(match.group(0)):
            partes.append(_decodificar_bytes(dado, charset) if isinstance(dado, bytes) else dado)
        return "".join(partes)

    return _RFC2047_RE.sub(substituir, texto)


def texto_cabecalho(valor):
    """
    Cabeçalho de e-mail em texto legível.
    Decodifica palavras codificadas (=?UTF-8?B?...?=, RFC 2047) e acentos gravados sem codificação.
    """
    if valor is None:
        return ""
    partes = []
    for dado, charset in _decodificar_partes(valor):
        if isinstance(dado, bytes):
            texto = _decodificar_bytes(dado, charset)
            # Header(unknown-8bit) não passa pelo parser RFC 2047 no decode_header
            if (charset or "").lower() == "unknown-8bit" and "=?" in texto:
                texto = _decodificar_rfc2047_em_texto(texto)
            partes.append(texto)
        else:
            partes.append(dado)
    return " ".join("".join(partes).split())


def ler_mensagens(caminho_arquivo):
    mensagens = []
    mbox = mailbox.mbox(caminho_arquivo, create=False)
    try:
        for msg in mbox:
            mensagens.append({
                "De": texto_cabecalho(msg.get("From")),
                "Para": texto_cabecalho(msg.get("To")),
                "Assunto": texto_cabecalho(msg.get("Subject")),
                "Data": texto_cabecalho(msg.get("Date")),
            })
    finally:
        mbox.close()
    return mensagens


def _propriedade(componente, campo):
    valor = componente.get(campo)
    if isinstance(valor, list):
        return valor[0] if valor else None
    return valor


def _texto(componente, campo):
    valor = _propriedade(componente, campo)
    return "" if valor is None else str(valor)


def _data(propriedade):
    if propriedade is None or not hasattr(propriedade, "dt"):
        return ""
    return str(propriedade.dt)


def _fim(evento):
    """
    Fim do evento pela RFC 5545: DTEND; sem ele, DTSTART + DURATION; sem os dois,
    evento de dia inteiro dura um dia e evento com horário termina quando começa.
    """
    fim = _propriedade(evento, "dtend")
    if fim is not None:
        return _data(fim)
    inicio = _propriedade(evento, "dtstart")
    if inicio is None or not hasattr(inicio, "dt"):
        return ""
    duracao = _propriedade(evento, "duration")
    if duracao is not None and hasattr(duracao, "dt"):
        return str(inicio.dt + duracao.dt)
    if isinstance(inicio.dt, date) and not isinstance(inicio.dt, datetime):
        return str(inicio.dt + timedelta(days=1))
    return str(inicio.dt)


def ler_eventos(caminho_arquivo):
    with open(caminho_arquivo, "rb") as f:
        cal = Calendar.from_ical(f.read())
    eventos = []
    for componente in cal.walk("VEVENT"):
        eventos.append({
            "Resumo": _texto(componente, "summary"),
            "Início": _data(_propriedade(componente, "dtstart")),
            "Fim": _fim(componente),
            "Descrição": _texto(componente, "description"),
            "Local": _texto(componente, "location"),
        })
    return eventos


# ---------- Escrita ----------

def _caminho_saida(caminho_arquivo, pasta_saida, extensao):
    nome = os.path.splitext(os.path.basename(caminho_arquivo))[0] + extensao
    return os.path.join(pasta_saida, nome)


def _escrever_csv(linhas, campos, caminho_saida):
    # Mesmo sem linhas, o CSV sai com o cabeçalho (antes a API quebrava com lista vazia)
    with open(caminho_saida, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=campos)
        writer.writeheader()
        writer.writerows(linhas)


def _escrever_json(linhas, caminho_saida):
    with open(caminho_saida, "w", encoding="utf-8") as f:
        json.dump(linhas, f, ensure_ascii=False, indent=4)


def _converter(ler, escrever, extensao, caminho_arquivo, pasta_saida):
    try:
        caminho_saida = _caminho_saida(caminho_arquivo, pasta_saida, extensao)
        escrever(ler(caminho_arquivo), caminho_saida)
        return True, caminho_saida
    except Exception as e:
        return False, str(e)


# Mesmas funções de antes (o main.py importa por estes nomes)

def converter_ics_para_csv(caminho_arquivo, pasta_saida):
    return _converter(ler_eventos, lambda l, c: _escrever_csv(l, CAMPOS_EVENTO, c), ".csv", caminho_arquivo, pasta_saida)


def converter_ics_para_json(caminho_arquivo, pasta_saida):
    return _converter(ler_eventos, _escrever_json, ".json", caminho_arquivo, pasta_saida)


def converter_mbox_para_csv(caminho_arquivo, pasta_saida):
    return _converter(ler_mensagens, lambda l, c: _escrever_csv(l, CAMPOS_MENSAGEM, c), ".csv", caminho_arquivo, pasta_saida)


def converter_mbox_para_json(caminho_arquivo, pasta_saida):
    return _converter(ler_mensagens, _escrever_json, ".json", caminho_arquivo, pasta_saida)
