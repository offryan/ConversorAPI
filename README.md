# ConversorAPI

API em Python/FastAPI que converte agendas (**ICS**) e caixas de e-mail (**MBOX**) em **CSV** ou **JSON**. É o back-end do [Galactic Conversor](https://github.com/offryan/Galactic-Conversor).

## 🔌 Como usar

`POST /convert` com `multipart/form-data`:

| Campo | Valor |
|---|---|
| `file` | o arquivo `.ics` ou `.mbox` |
| `origem` | `ICS` ou `MBOX` |
| `destino` | `CSV` ou `JSON` |

- **Sucesso:** devolve o arquivo convertido (`application/octet-stream`).
- **Erro:** status 400 e `{"erro": "mensagem"}`.

Colunas:
- **ICS:** Resumo, Início, Fim, Descrição, Local.
- **MBOX:** De, Para, Assunto, Data. Os cabeçalhos são decodificados: `=?UTF-8?B?...?=` e acentos sem codificação viram texto legível.

```bash
curl -F file=@agenda.ics -F origem=ICS -F destino=CSV https://conversorapi.onrender.com/convert -o agenda.csv
```

Cada pedido usa uma pasta temporária própria, apagada logo depois do envio da resposta. O limite é de 100 MB por arquivo.

## ▶️ Rodando localmente

```bash
pip install -r requirements.txt
uvicorn main:app --reload
```

A documentação interativa fica em `http://localhost:8000/docs`.

## ✅ Testes

```bash
pip install -r requirements.txt -r requirements-dev.txt
pytest
```

## 📄 Licença

© 2025-2026 Ryan G. Santos. Todos os direitos reservados. O código está público apenas para portfólio e avaliação: não é permitido copiar, modificar, distribuir ou usar comercialmente sem autorização por escrito. Veja o arquivo [LICENSE](LICENSE).
