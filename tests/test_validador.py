# -*- coding: utf-8 -*-
import sys
from datetime import date
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import gerar_exemplos as g  # noqa: E402
import validador_prestacao_contas as v  # noqa: E402


def gravar(tmp_path, linhas, nome="pc_abc_001_20261218_01.TXT", quebra="\r\n"):
    caminho = tmp_path / nome
    caminho.write_bytes((quebra.join(linhas) + quebra).encode("latin-1"))
    return str(caminho)


def mensagens(res, status=v.ERRO):
    return [i["Mensagem"] for i in res.itens if i["Status"] == status]


@pytest.fixture
def linhas():
    return g.montar_arquivo(registros=15, seed=1, data_geracao=date(2026, 12, 18))


def test_layout_do_detalhe_fecha_no_tamanho_da_linha():
    ultimo = max(ini + tam - 1 for _, ini, tam, _ in v.DETALHE)
    assert ultimo == v.TAM_LINHA


def test_arquivo_correto_e_aprovado(tmp_path, linhas):
    res = v.validar_arquivo(gravar(tmp_path, linhas))
    assert res.conta(v.ERRO) == 0
    assert res.conta(v.AVISO) == 0


def test_arquivo_com_erros_comuns(tmp_path, linhas):
    res = v.validar_arquivo(gravar(tmp_path, g.com_erros(linhas)))
    erros = " | ".join(mensagens(res))
    assert "caracteres não-ASCII" in erros
    assert "espaço(s) sobrando no final" in erros
    assert "Juros = diferença Atualizado x Inicial" in erros
    assert "Nosso número (boleto) repetido" in erros
    assert "soma do Vlr_Recebido" in erros


def test_quebra_de_linha_fora_do_padrao(tmp_path, linhas):
    res = v.validar_arquivo(gravar(tmp_path, linhas, quebra="\n"))
    assert any("fora do padrão CRLF" in m for m in mensagens(res, v.AVISO))


def test_quantidade_do_trailer(tmp_path, linhas):
    t = linhas[-1]
    linhas[-1] = t[:34] + g.campo_num(99, 9) + t[43:]
    res = v.validar_arquivo(gravar(tmp_path, linhas))
    assert any("Informado 99, arquivo tem 15" in m for m in mensagens(res))


def test_tipo_ho_exige_honorarios_mais_despesas(tmp_path, linhas):
    ini = 212 + v.DESLOC - 1
    for i in range(1, len(linhas) - 1):
        if linhas[i][ini:ini + 2] == "PC":
            linhas[i] = linhas[i][:ini] + "HO" + linhas[i][ini + 2:]
            break
    res = v.validar_arquivo(gravar(tmp_path, linhas))
    assert any("Tipo HO" in m for m in mensagens(res))


def test_nome_fora_do_padrao_e_sigla_errada(tmp_path, linhas):
    res = v.validar_arquivo(gravar(tmp_path, linhas, nome="prestacao.txt"))
    assert any("Fora do padrão" in m for m in mensagens(res, v.AVISO))
    res = v.validar_arquivo(gravar(tmp_path, linhas, nome="pc_xyz_001_20261218_01.TXT"))
    assert any("Sigla no nome" in m for m in mensagens(res))


def test_texto_com_espaco_a_esquerda(tmp_path, linhas):
    l = linhas[0]
    linhas[0] = l[:1] + " " + l[1:40] + l[41:]      # Nome da Empresa começando com espaço
    res = v.validar_arquivo(gravar(tmp_path, linhas))
    assert any("espaço à esquerda" in m for m in mensagens(res, v.AVISO))


def test_exportar_excel(tmp_path, linhas):
    from openpyxl import load_workbook
    caminho = gravar(tmp_path, linhas)
    destino = tmp_path / "relatorio.xlsx"
    v.exportar_excel([(caminho, v.validar_arquivo(caminho))], str(destino))
    wb = load_workbook(destino)
    assert wb.sheetnames == ["Resumo", "Detalhes"]
    assert wb["Resumo"]["E2"].value == "APROVADO"
