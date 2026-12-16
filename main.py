import os
import shutil
import tempfile

from fastapi import FastAPI, UploadFile, File, Form
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse
from starlette.background import BackgroundTask

from conversor import (
    converter_ics_para_csv,
    converter_ics_para_json,
    converter_mbox_para_csv,
    converter_mbox_para_json
)

app = FastAPI()

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # Ajuste para seu domínio Vercel se necessário
    allow_methods=["*"],
    allow_headers=["*"],
)

CONVERSORES = {
    ("ICS", "CSV"): converter_ics_para_csv,
    ("ICS", "JSON"): converter_ics_para_json,
    ("MBOX", "CSV"): converter_mbox_para_csv,
    ("MBOX", "JSON"): converter_mbox_para_json,
}

# O plano gratuito do Render tem pouca memória e disco: arquivos maiores são recusados
LIMITE_BYTES = 100 * 1024 * 1024


def erro(mensagem):
    # O front lê {"erro": "..."}; o status 400 também avisa que a conversão não aconteceu
    return JSONResponse({"erro": mensagem}, status_code=400)


def nome_base(nome_enviado):
    """Só o nome do arquivo, sem pastas nem extensão: o nome enviado nunca vira caminho no disco."""
    nome = os.path.basename((nome_enviado or "").replace("\\", "/"))
    return os.path.splitext(nome)[0].strip(" .") or "arquivo"


def salvar_upload(arquivo, destino):
    """Copia o upload para o disco em blocos, parando se passar do limite."""
    total = 0
    with open(destino, "wb") as saida:
        while True:
            bloco = arquivo.read(1024 * 1024)
            if not bloco:
                return True
            total += len(bloco)
            if total > LIMITE_BYTES:
                return False
            saida.write(bloco)


# Função síncrona de propósito: o FastAPI a roda numa thread, sem travar os outros pedidos durante a conversão
@app.post("/convert")
def convert_file(file: UploadFile = File(...), origem: str = Form(...), destino: str = Form(...)):
    origem = origem.strip().upper()
    destino = destino.strip().upper()
    conversor = CONVERSORES.get((origem, destino))
    if conversor is None:
        return erro("Conversão não suportada")

    # Uma pasta temporária por pedido: pedidos ao mesmo tempo não se misturam e nada fica guardado
    pasta = tempfile.mkdtemp(prefix="conversor-")
    limpar = True
    try:
        entrada = os.path.join(pasta, "entrada." + origem.lower())
        if not salvar_upload(file.file, entrada):
            return erro("Arquivo grande demais (limite de 100 MB).")

        sucesso, resultado = conversor(entrada, pasta)
        if not sucesso:
            return erro(resultado)

        nome_download = nome_base(file.filename) + "." + destino.lower()
        resposta = FileResponse(
            resultado,
            filename=nome_download,
            media_type="application/octet-stream",
            background=BackgroundTask(shutil.rmtree, pasta, ignore_errors=True),  # apaga depois de enviar
        )
        limpar = False
        return resposta
    except Exception as e:
        return erro(str(e))
    finally:
        if limpar:
            shutil.rmtree(pasta, ignore_errors=True)
