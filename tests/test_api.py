import csv
import io
import json
import os
import tempfile

import pytest
from fastapi.testclient import TestClient

import main

cliente = TestClient(main.app)


def converter(nome, dados, origem, destino):
    return cliente.post("/convert", files={"file": (nome, dados)}, data={"origem": origem, "destino": destino})


def linhas_csv(resposta):
    return list(csv.DictReader(io.StringIO(resposta.content.decode("utf-8"))))


def mbox(*mensagens):
    partes = [f"From x@ex.com Mon Dec 14 10:00:00 2026\n{m}\n\nCorpo.\n\n" for m in mensagens]
    return "".join(partes).encode("utf-8")


def ics(*eventos):
    corpo = "".join(f"BEGIN:VEVENT\r\nUID:{i}\r\n{e}END:VEVENT\r\n" for i, e in enumerate(eventos))
    return f"BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//teste//PT\r\n{corpo}END:VCALENDAR\r\n".encode("utf-8")


# ---------- MBOX ----------

def test_mbox_com_acento_sem_codificacao_sai_legivel_no_json():
    r = converter("caixa.mbox", mbox("From: José <a@ex.com>\nTo: b@ex.com\nSubject: Olá, ação\nDate: Mon, 14 Dec 2026"), "MBOX", "JSON")
    assert r.status_code == 200
    assert json.loads(r.content) == [{"De": "José <a@ex.com>", "Para": "b@ex.com", "Assunto": "Olá, ação", "Data": "Mon, 14 Dec 2026"}]


def test_mbox_com_palavras_codificadas_sai_decodificado_no_csv():
    cabecalhos = "From: =?UTF-8?Q?Jos=C3=A9?= <a@ex.com>\nTo: b@ex.com\nSubject: Re: =?UTF-8?B?QcOnw6Nv?= =?ISO-8859-1?Q?_cora=E7=E3o?=\nDate: x"
    r = converter("caixa.mbox", mbox(cabecalhos), "MBOX", "CSV")
    assert r.status_code == 200
    [linha] = linhas_csv(r)
    assert linha["De"] == "José <a@ex.com>"
    assert linha["Assunto"] == "Re: Ação coração"


def test_mbox_em_latin1_sem_codificacao():
    dados = b"From x@ex.com Mon Dec 14 10:00:00 2026\nSubject: caf\xe9\n\nX\n\n"
    r = converter("caixa.mbox", dados, "MBOX", "JSON")
    assert json.loads(r.content)[0]["Assunto"] == "café"


def test_mbox_com_rfc2047_e_acento_cru_no_mesmo_cabecalho():
    r = converter("caixa.mbox", mbox("Subject: =?UTF-8?Q?Ol=C3=A1?= ação"), "MBOX", "JSON")
    assert r.status_code == 200
    assert json.loads(r.content)[0]["Assunto"] == "Olá ação"


def test_mbox_com_base64_invalido_nao_derruba_as_outras_mensagens():
    r = converter("caixa.mbox", mbox("Subject: =?UTF-8?B?!!!?=", "Subject: =?UTF-8?B?QcOnw6Nv?="), "MBOX", "JSON")
    assert r.status_code == 200
    mensagens = json.loads(r.content)
    assert len(mensagens) == 2
    assert mensagens[1]["Assunto"] == "Ação"


def test_mbox_com_charset_desconhecido_usa_fallback():
    r = converter("caixa.mbox", mbox("Subject: =?x-unknown?Q?caf=E9?="), "MBOX", "JSON")
    assert r.status_code == 200
    assert json.loads(r.content)[0]["Assunto"] == "café"


def test_mbox_vazio_devolve_so_o_cabecalho():
    r = converter("vazio.mbox", b"", "MBOX", "CSV")
    assert r.status_code == 200
    assert r.content.decode("utf-8").strip() == "De,Para,Assunto,Data"
    assert json.loads(converter("vazio.mbox", b"", "MBOX", "JSON").content) == []


# ---------- ICS ----------

def test_ics_completo_mantem_o_formato_antigo():
    r = converter("agenda.ics", ics("DTSTART:20261220T130000Z\r\nDTEND:20261220T140000Z\r\nSUMMARY:Reunião\r\nLOCATION:São Paulo\r\n"), "ICS", "JSON")
    assert r.status_code == 200
    assert json.loads(r.content) == [{
        "Resumo": "Reunião", "Início": "2026-12-20 13:00:00+00:00", "Fim": "2026-12-20 14:00:00+00:00",
        "Descrição": "", "Local": "São Paulo"
    }]


@pytest.mark.parametrize("propriedades, fim", [
    ("DTSTART;VALUE=DATE:20261220\r\n", "2026-12-21"),                       # dia inteiro: dura um dia
    ("DTSTART:20261220T130000Z\r\n", "2026-12-20 13:00:00+00:00"),            # com horário: termina quando começa
    ("DTSTART:20261220T130000Z\r\nDURATION:PT90M\r\n", "2026-12-20 14:30:00+00:00"),
])
def test_ics_sem_dtend_nao_quebra(propriedades, fim):
    r = converter("agenda.ics", ics(propriedades + "SUMMARY:Sem fim\r\n"), "ICS", "CSV")
    assert r.status_code == 200
    assert linhas_csv(r)[0]["Fim"] == fim


def test_ics_com_propriedade_duplicada_nao_quebra():
    dados = ics("DTSTART:20261220T130000Z\r\nDTSTART:20261220T150000Z\r\nSUMMARY:Duplicado\r\n")
    r = converter("agenda.ics", dados, "ICS", "JSON")
    assert r.status_code == 200
    assert json.loads(r.content)[0]["Início"] == "2026-12-20 13:00:00+00:00"
    assert json.loads(r.content)[0]["Fim"] == "2026-12-20 13:00:00+00:00"


def test_ics_sem_eventos_devolve_so_o_cabecalho():
    r = converter("vazia.ics", ics(), "ICS", "CSV")
    assert r.status_code == 200
    assert r.content.decode("utf-8").strip() == "Resumo,Início,Fim,Descrição,Local"


def test_ics_invalido_devolve_erro():
    r = converter("ruim.ics", b"isto nao e uma agenda", "ICS", "JSON")
    assert r.status_code == 400
    assert "erro" in r.json()


# ---------- Pedido ----------

def test_conversao_nao_suportada():
    r = converter("a.txt", b"x", "TXT", "CSV")
    assert r.status_code == 400
    assert r.json() == {"erro": "Conversão não suportada"}


def test_nome_com_pastas_nao_sai_da_pasta_temporaria(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    r = converter("../../fora.mbox", mbox("Subject: oi"), "MBOX", "CSV")
    assert r.status_code == 200
    assert 'filename="fora.csv"' in r.headers["content-disposition"]
    assert not list(tmp_path.parent.glob("fora.*"))
    assert not list(tmp_path.glob("**/fora.*"))


def test_nao_sobra_arquivo_temporario():
    antes = {p for p in os.listdir(tempfile.gettempdir()) if p.startswith("conversor-")}
    converter("agenda.ics", ics("DTSTART:20261220T130000Z\r\nSUMMARY:x\r\n"), "ICS", "CSV")
    converter("ruim.ics", b"invalido", "ICS", "CSV")
    depois = {p for p in os.listdir(tempfile.gettempdir()) if p.startswith("conversor-")}
    assert depois == antes


def test_nao_sobra_pasta_temporaria_se_fileresponse_falhar(monkeypatch):
    def falhar(*args, **kwargs):
        raise RuntimeError("falha simulada")

    monkeypatch.setattr(main, "FileResponse", falhar)
    antes = {p for p in os.listdir(tempfile.gettempdir()) if p.startswith("conversor-")}
    r = converter("agenda.ics", ics("DTSTART:20261220T130000Z\r\nSUMMARY:x\r\n"), "ICS", "CSV")
    depois = {p for p in os.listdir(tempfile.gettempdir()) if p.startswith("conversor-")}
    assert r.status_code == 400
    assert depois == antes


def test_arquivo_grande_demais(monkeypatch):
    monkeypatch.setattr(main, "LIMITE_BYTES", 10)
    r = converter("grande.mbox", b"x" * 11, "MBOX", "CSV")
    assert r.status_code == 400
    assert "grande demais" in r.json()["erro"]
