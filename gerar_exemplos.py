# -*- coding: utf-8 -*-
"""
gerar_exemplos.py
=================
Gera dois arquivos de prestação de contas FICTÍCIOS para testar o validador:

- pc_<sigla>_001_AAAAMMDD_01.TXT : arquivo correto (deve sair APROVADO)
- pc_<sigla>_001_AAAAMMDD_02.TXT : o mesmo arquivo com erros comuns de montagem

Uso:
    python gerar_exemplos.py
    python gerar_exemplos.py --pasta exemplos --registros 30
"""

import argparse
import random
from datetime import date, timedelta
from pathlib import Path

import validador_prestacao_contas as v


def campo_num(valor, tam):
    return str(valor).zfill(tam)[-tam:]


def montar_detalhe(rnd, seq, data_geracao):
    venc = data_geracao - timedelta(days=rnd.randint(40, 400))
    remessa = venc + timedelta(days=rnd.randint(5, 30))
    pagto = min(remessa + timedelta(days=rnd.randint(1, 30)), data_geracao)

    inicial = rnd.randint(50_000, 2_000_000)                 # centavos
    atualizado = inicial + rnd.randint(1_000, 300_000)
    tipo = rnd.choice(["PC", "HO"])
    honorarios = rnd.randint(5_000, 80_000)
    despesas = rnd.randint(0, 5_000)
    if tipo == "PC":                                         # Multa + Hon + Desp + Repasse = Recebido
        recebido = rnd.randint(honorarios + despesas + 1_000, atualizado)
    else:                                                    # Hon + Desp = Recebido
        recebido = honorarios + despesas
    repasse = recebido - honorarios - despesas

    partes = [
        campo_num(rnd.randint(1, 9999), 4),                  # Agência
        campo_num(rnd.randint(1, 9_999_999), 7),             # Conta
        campo_num(rnd.choice([101, 205, 310]), 3),           # Carteira
        campo_num(rnd.randint(1, 9_999_999), 7),             # Contrato
        venc.strftime("%d%m%Y"),
        remessa.strftime("%d%m%Y"),
        rnd.choice(["MO", "LP"]),
        pagto.strftime("%d%m%Y"),
        campo_num(inicial, 18),
        campo_num(atualizado, 18),
        campo_num(recebido, 18),
        campo_num(atualizado - inicial, 18),                 # Juros
        campo_num(0, 18),                                    # Multa (zeros fixos)
        campo_num(honorarios, 18),
        campo_num(despesas, 18),
        campo_num(recebido - honorarios, 18),                # Débito
        campo_num(repasse, 18),
        v.SIGLA_ESPERADA.lower(),
        tipo,
        campo_num(rnd.randint(1, 10 ** 12), 13),             # Agência/Conta cedente
        campo_num(900_000_000_000 + seq, 12),                # Nosso número (único)
        campo_num(recebido, 13),                             # Recebido CNAB
    ]
    linha = "".join(partes)
    assert len(linha) == v.TAM_LINHA, len(linha)
    return linha, recebido


def montar_arquivo(registros=20, seed=42, data_geracao=None, lote=1):
    data_geracao = data_geracao or date.today()
    rnd = random.Random(seed)
    detalhes, total = [], 0
    for i in range(1, registros + 1):
        linha, recebido = montar_detalhe(rnd, i, data_geracao)
        detalhes.append(linha)
        total += recebido

    dt = data_geracao.strftime("%d%m%Y")
    header = ("H" + "Empresa Exemplo Ltda".upper().ljust(40) + dt + "PRESTACAO DE CONTAS"
              + campo_num(lote, 6)).ljust(v.TAM_LINHA)
    trailer = ("T" + campo_num(lote, 6) + dt + "PRESTACAO DE CONTAS"
               + campo_num(len(detalhes), 9) + campo_num(total, 15)).ljust(v.TAM_LINHA)
    return [header, *detalhes, trailer]


def com_erros(linhas):
    """Introduz erros que costumam aparecer na montagem manual do arquivo."""
    linhas = list(linhas)
    # 1) juros que não fecham com Atualizado - Inicial
    l = linhas[1]
    linhas[1] = l[:101] + campo_num(int(l[101:119]) + 100, 18) + l[119:]
    # 2) espaço sobrando no fim da linha
    linhas[2] = linhas[2] + " "
    # 3) nosso número repetido
    ini = 227 + v.DESLOC - 1
    linhas[4] = linhas[4][:ini] + linhas[3][ini:ini + 12] + linhas[4][ini + 12:]
    # 4) acento num campo de texto (no lugar da sigla)
    ini = 210 - 1
    linhas[5] = linhas[5][:ini] + "ç" + linhas[5][ini + 1:]
    # 5) total do trailer diferente da soma
    t = linhas[-1]
    linhas[-1] = t[:43] + campo_num(int(t[43:58]) + 1, 15) + t[58:]
    return linhas


def gravar(caminho, linhas):
    caminho.parent.mkdir(parents=True, exist_ok=True)
    with open(caminho, "w", encoding="latin-1", newline="") as f:
        f.write("\r\n".join(linhas) + "\r\n")


def main():
    parser = argparse.ArgumentParser(description="Gera arquivos fictícios de prestação de contas.")
    parser.add_argument("--pasta", default="exemplos")
    parser.add_argument("--registros", type=int, default=20)
    parser.add_argument("--data", default="2026-12-18", help="data de geração (AAAA-MM-DD)")
    args = parser.parse_args()

    d = date.fromisoformat(args.data)
    sigla = v.SIGLA_ESPERADA.lower()
    linhas = montar_arquivo(args.registros, data_geracao=d)
    pasta = Path(args.pasta)
    gravar(pasta / f"pc_{sigla}_001_{d:%Y%m%d}_01.TXT", linhas)
    gravar(pasta / f"pc_{sigla}_001_{d:%Y%m%d}_02.TXT", com_erros(linhas))
    print(f"Arquivos gerados em '{pasta}'")


if __name__ == "__main__":
    main()
