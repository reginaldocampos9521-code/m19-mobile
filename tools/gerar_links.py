"""Gera os links pessoais do M19 Mobile para cada operador.

Uso: python3 tools/gerar_links.py "URL_ATUAL_COM_CHAVE" operadores.csv
O CSV tem as colunas: nome;cargo;matricula (separadas por ponto e virgula).
"""
import base64
import csv
import json
import sys
from urllib.parse import urlsplit, urlunsplit, parse_qsl, urlencode


def link(base, nome, cargo, matricula):
    op = base64.urlsafe_b64encode(
        json.dumps({"n": nome, "c": cargo, "m": matricula}, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    ).decode("ascii").rstrip("=")
    s = urlsplit(base)
    q = [(k, v) for k, v in parse_qsl(s.query) if k != "op"] + [("op", op)]
    return urlunsplit((s.scheme, s.netloc, s.path, urlencode(q), ""))


def main():
    base, arquivo = sys.argv[1], sys.argv[2]
    with open(arquivo, encoding="utf-8") as f:
        for linha in csv.reader(f, delimiter=";"):
            if len(linha) < 3 or not linha[0].strip() or linha[0].strip().lower() == "nome":
                continue
            nome, cargo, mat = (x.strip() for x in linha[:3])
            print(f"{nome}\n{link(base, nome, cargo, mat)}\n")


if __name__ == "__main__":
    main()
