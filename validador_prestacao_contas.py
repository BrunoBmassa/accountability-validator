# -*- coding: utf-8 -*-
"""
Validador Prestação de Contas
-----------------------------
Valida, posição a posição, arquivos TXT de Prestação de Contas enviados a um
banco (layout de largura fixa com header, detalhes e trailer), antes do envio.

Uso:
  - Duplo clique / sem argumentos  -> abre a janela (Tkinter)
  - python validador_prestacao_contas.py arquivo1.TXT [arquivo2.TXT ...]
        -> imprime o relatório no console e salva um .xlsx ao lado do primeiro TXT
  - --tudo  mostra também as verificações OK no console

Configuração: a sigla do escritório vem da variável VALIDADOR_SIGLA (ou do .env).

Dependências: apenas biblioteca padrão. Para exportar Excel: pip install openpyxl
"""

import os
import re
import sys
from datetime import datetime

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

# ============================================================================
# CONFIGURAÇÃO
# ============================================================================
# O layout oficial prevê Sigla_Empresa com 2 posições (linha de 251 colunas).
# Na prática, o banco aceita a sigla com 3 posições (linhas de 252 colunas),
# o que desloca todos os campos depois dela. O tamanho da sigla configurada
# define qual dos dois formatos é validado.
SIGLA_ESPERADA = os.getenv("VALIDADOR_SIGLA", "ABC").strip()   # sem diferenciar maiúsculas
SIGLA_TAM = len(SIGLA_ESPERADA)  # 2 = layout oficial | 3 = formato aceito hoje
TAM_LINHA_OFICIAL = 251
DESLOC = SIGLA_TAM - 2           # deslocamento dos campos após a sigla
TAM_LINHA = TAM_LINHA_OFICIAL + DESLOC

IDS_VALIDOS = {"MO", "LP"}
TIPOS_PC_VALIDOS = {"HO", "PC"}

OK, ERRO, AVISO, INFO = "OK", "ERRO", "AVISO", "INFO"

# ============================================================================
# LAYOUT  (nome, pos_inicial, tamanho, tipo)
#   tipo: N = numérico | A = alfanumérico | D = data DDMMAAAA | V = valor (centavos)
#         F:<texto> = fixo | B = brancos
# ============================================================================
HEADER = [
    ("Identificador", 1, 1, "F:H"),
    ("Nome da Empresa", 2, 40, "A"),
    ("Data Geração (DDMMAAAA)", 42, 8, "D"),
    ("Fixo PRESTACAO DE CONTAS", 50, 19, "F:PRESTACAO DE CONTAS"),
    ("Número Lote", 69, 6, "N"),
    ("Brancos", 75, TAM_LINHA - 74, "B"),
]

DETALHE = [
    ("Agência", 1, 4, "N"),
    ("Conta", 5, 7, "N"),
    ("Carteira", 12, 3, "N"),
    ("Contrato", 15, 7, "N"),
    ("Dt_Vencto", 22, 8, "D"),
    ("Dt_Remessa", 30, 8, "D"),
    ("ID (MO/LP)", 38, 2, "A"),
    ("Data_Pagto", 40, 8, "D"),
    ("Vlr_Inicial", 48, 18, "V"),
    ("Vlr_Atualizado", 66, 18, "V"),
    ("Vlr_Recebido", 84, 18, "V"),
    ("Vlr_Juros", 102, 18, "V"),
    ("Vlr_Multa", 120, 18, "V"),
    ("Vlr_Honorários", 138, 18, "V"),
    ("Vlr_Despesas", 156, 18, "V"),
    ("Vlr_Débito", 174, 18, "V"),
    ("Vlr_de_Repasse", 192, 18, "V"),
    ("Sigla_Empresa", 210, SIGLA_TAM, "A"),
    ("Tipo_PC (HO/PC)", 212 + DESLOC, 2, "A"),
    ("Agência/Conta Cedente (CNAB 25-37)", 214 + DESLOC, 13, "N"),
    ("Nosso Número (CNAB 71-82)", 227 + DESLOC, 12, "N"),
    ("Vlr_Recebido CNAB (254-266)", 239 + DESLOC, 13, "V"),
]

TRAILER = [
    ("Identificador", 1, 1, "F:T"),
    ("Número Lote", 2, 6, "N"),
    ("Data Geração (DDMMAAAA)", 8, 8, "D"),
    ("Fixo PRESTACAO DE CONTAS", 16, 19, "F:PRESTACAO DE CONTAS"),
    ("Qtd Registros", 35, 9, "N"),
    ("Total Repassado", 44, 15, "V"),
    ("Brancos", 59, TAM_LINHA - 58, "B"),
]


# ============================================================================
# FUNÇÕES AUXILIARES
# ============================================================================
def fmt_pos(ini, tam):
    return f"{ini}-{ini + tam - 1}"


def fmt_moeda(centavos):
    s = f"{centavos / 100:,.2f}"
    return "R$ " + s.replace(",", "X").replace(".", ",").replace("X", ".")


def parse_data(txt):
    try:
        return datetime.strptime(txt, "%d%m%Y")
    except ValueError:
        return None


def caracteres_invalidos(txt):
    """Caracteres fora do ASCII imprimível (acentos, TAB, etc.)."""
    return sorted({c for c in txt if not (32 <= ord(c) <= 126)})


class Resultado:
    def __init__(self):
        self.itens = []  # dicts

    def add(self, status, linha, registro, campo, posicao, valor, msg):
        self.itens.append({
            "Status": status, "Linha": linha, "Registro": registro, "Campo": campo,
            "Posição": posicao, "Valor": valor, "Mensagem": msg,
        })

    def conta(self, status):
        return sum(1 for i in self.itens if i["Status"] == status)


# ============================================================================
# VALIDAÇÃO DE CAMPOS
# ============================================================================
def validar_campos(res, nlinha, registro, linha, layout):
    """Valida cada campo do layout e devolve dict {nome: valor_bruto}."""
    valores = {}
    for nome, ini, tam, tipo in layout:
        bruto = linha[ini - 1: ini - 1 + tam]
        valores[nome] = bruto
        pos = fmt_pos(ini, tam)
        mostra = repr(bruto) if tipo in ("A", "B") or tipo.startswith("F:") else bruto

        if len(bruto) < tam:
            res.add(ERRO, nlinha, registro, nome, pos, mostra,
                    f"Campo incompleto: {len(bruto)} de {tam} posições (linha curta)")
            continue

        inval = caracteres_invalidos(bruto)
        if inval:
            res.add(ERRO, nlinha, registro, nome, pos, mostra,
                    f"Caractere inválido: {', '.join(repr(c) for c in inval)} "
                    "(acento, TAB ou caractere especial)")
            continue

        if tipo.startswith("F:"):
            esperado = tipo[2:]
            if bruto == esperado:
                res.add(OK, nlinha, registro, nome, pos, mostra, "Fixo correto")
            elif bruto.upper() == esperado.upper():
                res.add(AVISO, nlinha, registro, nome, pos, mostra,
                        f"Diferença de maiúsc./minúsc. (esperado '{esperado}')")
            else:
                res.add(ERRO, nlinha, registro, nome, pos, mostra,
                        f"Esperado '{esperado}'")

        elif tipo == "B":
            if bruto.strip() == "":
                res.add(OK, nlinha, registro, nome, pos, f"{tam} espaços", "Brancos corretos")
            else:
                achado = bruto.strip()
                off = ini + (len(bruto) - len(bruto.lstrip()))
                res.add(ERRO, nlinha, registro, nome, pos, repr(achado[:30]),
                        f"Área de brancos contém dados a partir da posição {off}")

        elif tipo in ("N", "V", "D"):
            if " " in bruto:
                res.add(ERRO, nlinha, registro, nome, pos, repr(bruto),
                        "Campo numérico com espaço (deve ser zeros à esquerda)")
                continue
            if not bruto.isdigit():
                res.add(ERRO, nlinha, registro, nome, pos, repr(bruto),
                        "Campo numérico contém letra/símbolo — possível campo deslocado")
                continue
            if tipo == "D":
                d = parse_data(bruto)
                if bruto == "0" * tam:
                    res.add(ERRO, nlinha, registro, nome, pos, bruto, "Data zerada")
                elif d is None:
                    res.add(ERRO, nlinha, registro, nome, pos, bruto,
                            "Data inválida (formato DDMMAAAA)")
                elif not (2000 <= d.year <= 2100):
                    res.add(AVISO, nlinha, registro, nome, pos, bruto,
                            f"Ano fora do esperado: {d.year}")
                else:
                    res.add(OK, nlinha, registro, nome, pos, bruto, d.strftime("%d/%m/%Y"))
            elif tipo == "V":
                res.add(OK, nlinha, registro, nome, pos, bruto, fmt_moeda(int(bruto)))
            else:
                if int(bruto) == 0:
                    res.add(ERRO, nlinha, registro, nome, pos, bruto, "Campo zerado")
                else:
                    res.add(OK, nlinha, registro, nome, pos, bruto, "Numérico OK")

        elif tipo == "A":
            if bruto.strip() == "":
                res.add(ERRO, nlinha, registro, nome, pos, mostra, "Campo em branco")
            elif bruto[0] == " ":
                res.add(AVISO, nlinha, registro, nome, pos, mostra,
                        "Texto com espaço à esquerda (alinhar à esquerda)")
            else:
                res.add(OK, nlinha, registro, nome, pos, mostra, "Preenchido")
    return valores


def v(valores, nome):
    """Valor inteiro (centavos) ou None se inválido."""
    s = valores.get(nome, "")
    return int(s) if s.isdigit() else None


# ============================================================================
# REGRAS DE NEGÓCIO
# ============================================================================
def validar_header(res, n, vals):
    if not vals["Nome da Empresa"].strip():
        return
    if vals["Nome da Empresa"] != vals["Nome da Empresa"].upper():
        res.add(INFO, n, "HEADER", "Nome da Empresa", "2-41", repr(vals["Nome da Empresa"].strip()),
                "Nome em minúsculas (arquivos aceitos anteriormente também estavam assim)")
    lote = vals["Número Lote"]
    if lote.isdigit() and int(lote) == 0:
        res.add(ERRO, n, "HEADER", "Número Lote", "69-74", lote, "Lote zerado")


def validar_detalhe(res, n, vals, dt_header):
    R = "DETALHE"
    pos = lambda nome: next(fmt_pos(i, t) for nm, i, t, _ in DETALHE if nm == nome)

    ini, atu, rec = v(vals, "Vlr_Inicial"), v(vals, "Vlr_Atualizado"), v(vals, "Vlr_Recebido")
    jur, mul, hon = v(vals, "Vlr_Juros"), v(vals, "Vlr_Multa"), v(vals, "Vlr_Honorários")
    des, deb, rep = v(vals, "Vlr_Despesas"), v(vals, "Vlr_Débito"), v(vals, "Vlr_de_Repasse")
    cnab = v(vals, "Vlr_Recebido CNAB (254-266)")

    # --- campos que não podem vir zerados
    for nome, val in [("Vlr_Inicial", ini), ("Vlr_Atualizado", atu), ("Vlr_Recebido", rec),
                      ("Vlr_Recebido CNAB (254-266)", cnab)]:
        if val == 0:
            res.add(ERRO, n, R, nome, pos(nome), vals[nome], "Valor zerado")

    for nome in ("Agência/Conta Cedente (CNAB 25-37)", "Nosso Número (CNAB 71-82)"):
        if vals[nome].isdigit() and int(vals[nome]) == 0:
            res.add(ERRO, n, R, nome, pos(nome), vals[nome], "Campo zerado")

    # --- chaves do contrato zeradas
    for nome in ("Agência", "Conta", "Contrato"):
        if vals[nome].isdigit() and int(vals[nome]) == 0:
            res.add(ERRO, n, R, nome, pos(nome), vals[nome], "Campo zerado")

    # --- domínios
    idv = vals["ID (MO/LP)"]
    if idv.upper() not in IDS_VALIDOS:
        res.add(ERRO, n, R, "ID (MO/LP)", pos("ID (MO/LP)"), repr(idv),
                f"Valor não permitido (use {'/'.join(sorted(IDS_VALIDOS))})")

    tipo = vals["Tipo_PC (HO/PC)"].upper()
    if tipo not in TIPOS_PC_VALIDOS:
        res.add(ERRO, n, R, "Tipo_PC (HO/PC)", pos("Tipo_PC (HO/PC)"), repr(vals["Tipo_PC (HO/PC)"]),
                "Valor não permitido (use HO ou PC) — confira se a sigla deslocou o campo")

    sig = vals["Sigla_Empresa"]
    if sig.strip().upper() != SIGLA_ESPERADA:
        res.add(ERRO, n, R, "Sigla_Empresa", pos("Sigla_Empresa"), repr(sig),
                f"Sigla diferente da esperada '{SIGLA_ESPERADA.lower()}'")
    if SIGLA_TAM != 2:
        res.add(INFO, n, R, "Sigla_Empresa", pos("Sigla_Empresa"), repr(sig),
                f"Sigla com {SIGLA_TAM} posições (layout oficial: 2) — formato aceito pelo banco")

    # --- fórmulas do layout
    def regra(nome, calculado, informado, descricao):
        if calculado is None or informado is None:
            return
        if calculado == informado:
            res.add(OK, n, R, nome, pos(nome), vals[nome], f"Regra OK: {descricao}")
        else:
            res.add(ERRO, n, R, nome, pos(nome), vals[nome],
                    f"Regra '{descricao}' não fecha: esperado {fmt_moeda(calculado)}, "
                    f"informado {fmt_moeda(informado)}")

    if None not in (ini, atu):
        regra("Vlr_Juros", abs(atu - ini), jur, "Juros = diferença Atualizado x Inicial")
    if mul is not None and mul != 0:
        res.add(ERRO, n, R, "Vlr_Multa", pos("Vlr_Multa"), vals["Vlr_Multa"],
                "Layout exige zeros fixos neste campo")
    if None not in (rec, hon):
        regra("Vlr_Débito", rec - hon, deb, "Débito = Recebido - Honorários")
    if None not in (rec, hon, des):
        regra("Vlr_de_Repasse", rec - hon - des, rep, "Repasse = Recebido - Honorários - Despesas")
    if None not in (rec, cnab):
        regra("Vlr_Recebido CNAB (254-266)", rec, cnab, "Recebido (84-101) = Recebido CNAB")

    if tipo == "PC" and None not in (mul, hon, des, rep, rec):
        regra("Vlr_Recebido", mul + hon + des + rep, rec,
              "Tipo PC: Multa + Honorários + Despesas + Repasse = Recebido")
    elif tipo == "HO" and None not in (hon, des, rec):
        regra("Vlr_Recebido", hon + des, rec, "Tipo HO: Honorários + Despesas = Recebido")

    if atu is not None and rec is not None and atu and rec > atu:
        res.add(AVISO, n, R, "Vlr_Recebido", pos("Vlr_Recebido"), vals["Vlr_Recebido"],
                f"Recebido ({fmt_moeda(rec)}) maior que Atualizado ({fmt_moeda(atu)})")

    # --- coerência de datas
    d_venc = parse_data(vals["Dt_Vencto"])
    d_rem = parse_data(vals["Dt_Remessa"])
    d_pag = parse_data(vals["Data_Pagto"])
    if dt_header:
        for nome, d in (("Dt_Remessa", d_rem), ("Data_Pagto", d_pag)):
            if d and d > dt_header:
                res.add(ERRO, n, R, nome, pos(nome), vals[nome],
                        f"Data posterior à data de geração do arquivo ({dt_header:%d/%m/%Y})")
    if d_venc and d_rem and d_venc > d_rem:
        res.add(AVISO, n, R, "Dt_Vencto", pos("Dt_Vencto"), vals["Dt_Vencto"],
                "Vencimento posterior à data da remessa")

    return rec


# ============================================================================
# VALIDAÇÃO DO ARQUIVO
# ============================================================================
def validar_arquivo(caminho):
    res = Resultado()
    nome_arq = os.path.basename(caminho)

    with open(caminho, "rb") as f:
        dados = f.read()

    # --- encoding / quebras de linha
    try:
        texto = dados.decode("ascii")
    except UnicodeDecodeError:
        texto = dados.decode("latin-1")
        res.add(ERRO, "-", "ARQUIVO", "Encoding", "-", "-",
                "Arquivo contém caracteres não-ASCII (acentos/especiais)")

    crlf = texto.count("\r\n")
    lf_solto = texto.count("\n") - crlf
    cr_solto = texto.count("\r") - crlf
    if lf_solto or cr_solto:
        res.add(AVISO, "-", "ARQUIVO", "Quebra de linha", "-",
                f"CRLF={crlf} LF={lf_solto} CR={cr_solto}",
                "Quebra de linha fora do padrão CRLF (Windows)" if not crlf
                else "Quebras de linha misturadas (padrão esperado: CRLF)")
    else:
        res.add(OK, "-", "ARQUIVO", "Quebra de linha", "-", f"CRLF={crlf}", "Padrão CRLF")

    linhas = texto.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    while linhas and linhas[-1] == "":
        linhas.pop()

    if not linhas:
        res.add(ERRO, "-", "ARQUIVO", "Conteúdo", "-", "-", "Arquivo vazio")
        return res

    # --- nome do arquivo
    m = re.search(r"pc_([a-z0-9]+)_([a-z0-9]+)_(\d{8})_(\d{2})\.txt$", nome_arq, re.I)
    data_nome = None
    if not m:
        res.add(AVISO, "-", "ARQUIVO", "Nome do arquivo", "-", nome_arq,
                "Fora do padrão pc_<sigla>_<cod>_AAAAMMDD_NN.TXT")
    else:
        data_nome = datetime.strptime(m.group(3), "%Y%m%d") if m.group(3) else None
        if m.group(1).upper() != SIGLA_ESPERADA:
            res.add(ERRO, "-", "ARQUIVO", "Nome do arquivo", "-", nome_arq,
                    f"Sigla no nome ('{m.group(1)}') difere da esperada")
        else:
            res.add(OK, "-", "ARQUIVO", "Nome do arquivo", "-", nome_arq, "Padrão OK")

    # --- tamanho das linhas e linhas em branco
    for i, l in enumerate(linhas, 1):
        if l.strip() == "":
            res.add(ERRO, i, "ARQUIVO", "Linha", "-", "", "Linha em branco no meio do arquivo")
            continue
        if len(l) != TAM_LINHA:
            dif = len(l) - TAM_LINHA
            extra = ""
            if dif > 0 and l[TAM_LINHA:].strip() == "":
                extra = f" — {dif} espaço(s) sobrando no final"
            elif dif > 0:
                extra = f" — sobra {repr(l[TAM_LINHA:])} (campo deslocado?)"
            res.add(ERRO, i, "ARQUIVO", "Tamanho da linha", f"1-{len(l)}", str(len(l)),
                    f"Esperado {TAM_LINHA} colunas, encontrado {len(l)} "
                    f"({'+' if dif > 0 else ''}{dif}){extra}")
        else:
            res.add(OK, i, "ARQUIVO", "Tamanho da linha", f"1-{len(l)}", str(len(l)),
                    f"{TAM_LINHA} colunas")

    # --- estrutura H / detalhes / T
    idx_h = [i for i, l in enumerate(linhas) if l[:1] == "H"]
    idx_t = [i for i, l in enumerate(linhas) if l[:1] == "T"]
    if not linhas[0].startswith("H"):
        res.add(ERRO, 1, "ARQUIVO", "Estrutura", "1", linhas[0][:1], "Primeira linha deve ser o HEADER (H)")
    if not linhas[-1].startswith("T"):
        res.add(ERRO, len(linhas), "ARQUIVO", "Estrutura", "1", linhas[-1][:1],
                "Última linha deve ser o TRAILER (T)")
    if len(idx_h) > 1:
        res.add(ERRO, "-", "ARQUIVO", "Estrutura", "-", str(len(idx_h)), "Mais de um HEADER no arquivo")
    if len(idx_t) > 1:
        res.add(ERRO, "-", "ARQUIVO", "Estrutura", "-", str(len(idx_t)), "Mais de um TRAILER no arquivo")

    # --- HEADER
    hv = {}
    dt_header = None
    if linhas[0].startswith("H"):
        hv = validar_campos(res, 1, "HEADER", linhas[0], HEADER)
        validar_header(res, 1, hv)
        dt_header = parse_data(hv.get("Data Geração (DDMMAAAA)", ""))
        if data_nome and dt_header and data_nome != dt_header:
            res.add(AVISO, 1, "HEADER", "Data Geração (DDMMAAAA)", "42-49",
                    hv["Data Geração (DDMMAAAA)"],
                    f"Data do header ({dt_header:%d/%m/%Y}) difere da data do nome do arquivo "
                    f"({data_nome:%d/%m/%Y})")

    # --- DETALHES
    ini_det = 1 if linhas[0].startswith("H") else 0
    fim_det = len(linhas) - 1 if linhas[-1].startswith("T") else len(linhas)
    detalhes = [(i + 1, linhas[i]) for i in range(ini_det, fim_det) if linhas[i].strip()]
    total_rec = 0
    chaves, nossos = {}, {}
    for n, l in detalhes:
        if l[:1] in ("H", "T"):
            continue
        dv = validar_campos(res, n, "DETALHE", l, DETALHE)
        rec = validar_detalhe(res, n, dv, dt_header)
        total_rec += rec or 0
        chave = (dv["Agência"], dv["Conta"], dv["Carteira"], dv["Contrato"], dv["Dt_Vencto"])
        chaves.setdefault(chave, []).append(n)
        nn = dv["Nosso Número (CNAB 71-82)"]
        nossos.setdefault(nn, []).append(n)

    for chave, ls in chaves.items():
        if len(ls) > 1:
            res.add(AVISO, ", ".join(map(str, ls)), "DETALHE", "Contrato + Vencimento", "1-29",
                    "/".join(chave), "Pendência repetida no arquivo")
    for nn, ls in nossos.items():
        if len(ls) > 1:
            res.add(ERRO, ", ".join(map(str, ls)), "DETALHE", "Nosso Número (CNAB 71-82)", "-",
                    nn, "Nosso número (boleto) repetido no arquivo")

    if not detalhes:
        res.add(ERRO, "-", "ARQUIVO", "Estrutura", "-", "0", "Arquivo sem registros de detalhe")

    # --- TRAILER
    if linhas[-1].startswith("T"):
        n = len(linhas)
        tv = validar_campos(res, n, "TRAILER", linhas[-1], TRAILER)
        if hv:
            if tv["Número Lote"] != hv.get("Número Lote"):
                res.add(ERRO, n, "TRAILER", "Número Lote", "2-7", tv["Número Lote"],
                        f"Lote diferente do header ({hv.get('Número Lote')})")
            else:
                res.add(OK, n, "TRAILER", "Número Lote", "2-7", tv["Número Lote"], "Igual ao header")
            if tv["Data Geração (DDMMAAAA)"] != hv.get("Data Geração (DDMMAAAA)"):
                res.add(ERRO, n, "TRAILER", "Data Geração (DDMMAAAA)", "8-15",
                        tv["Data Geração (DDMMAAAA)"],
                        f"Data diferente do header ({hv.get('Data Geração (DDMMAAAA)')})")
        qtd = v(tv, "Qtd Registros")
        if qtd is not None:
            if qtd != len(detalhes):
                res.add(ERRO, n, "TRAILER", "Qtd Registros", "35-43", tv["Qtd Registros"],
                        f"Informado {qtd}, arquivo tem {len(detalhes)} detalhe(s)")
            else:
                res.add(OK, n, "TRAILER", "Qtd Registros", "35-43", tv["Qtd Registros"],
                        f"Confere com {len(detalhes)} detalhe(s)")
        tot = v(tv, "Total Repassado")
        if tot is not None:
            if tot != total_rec:
                res.add(ERRO, n, "TRAILER", "Total Repassado", "44-58", tv["Total Repassado"],
                        f"Informado {fmt_moeda(tot)}, soma do Vlr_Recebido = {fmt_moeda(total_rec)}")
            else:
                res.add(OK, n, "TRAILER", "Total Repassado", "44-58", tv["Total Repassado"],
                        f"Confere com soma do Vlr_Recebido ({fmt_moeda(total_rec)})")

    return res


# ============================================================================
# SAÍDAS
# ============================================================================
def relatorio_texto(caminho, res, so_problemas=True):
    out = [f"\n{'=' * 100}", f"Validador Prestação de Contas — {os.path.basename(caminho)}",
           f"Erros: {res.conta(ERRO)} | Avisos: {res.conta(AVISO)} | OK: {res.conta(OK)}",
           "=" * 100]
    for i in res.itens:
        if so_problemas and i["Status"] in (OK,):
            continue
        out.append(f"[{i['Status']:5}] L{str(i['Linha']):<4} {i['Registro']:<8} "
                   f"{i['Campo'][:34]:<34} pos {i['Posição']:<9} {str(i['Valor'])[:22]:<22} "
                   f"{i['Mensagem']}")
    if res.conta(ERRO) == 0:
        out.append(">> Nenhum erro encontrado.")
    return "\n".join(out)


def exportar_excel(resultados, destino):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    cores = {ERRO: "F8CBAD", AVISO: "FFE699", OK: "C6EFCE", INFO: "DDEBF7"}
    wb = Workbook()
    resumo = wb.active
    resumo.title = "Resumo"
    resumo.append(["Arquivo", "Erros", "Avisos", "OK", "Situação"])
    for caminho, res in resultados:
        resumo.append([os.path.basename(caminho), res.conta(ERRO), res.conta(AVISO), res.conta(OK),
                       "REPROVADO" if res.conta(ERRO) else "APROVADO"])
    ws = wb.create_sheet("Detalhes")
    cab = ["Arquivo", "Status", "Linha", "Registro", "Campo", "Posição", "Valor", "Mensagem"]
    ws.append(cab)
    for caminho, res in resultados:
        for i in res.itens:
            ws.append([os.path.basename(caminho)] + [str(i[c]) for c in cab[1:]])
            ws.cell(ws.max_row, 2).fill = PatternFill("solid", fgColor=cores.get(i["Status"], "FFFFFF"))
    for sh in (resumo, ws):
        for c in sh[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1F3864")
            c.alignment = Alignment(horizontal="center")
        sh.freeze_panes = "A2"
        sh.auto_filter.ref = sh.dimensions
        for col in sh.columns:
            larg = max(len(str(c.value or "")) for c in col)
            sh.column_dimensions[col[0].column_letter].width = min(max(10, larg + 2), 90)
    for r in range(2, resumo.max_row + 1):
        c = resumo.cell(r, 5)
        c.fill = PatternFill("solid", fgColor=cores[ERRO] if c.value == "REPROVADO" else cores[OK])
    wb.save(destino)


# ============================================================================
# INTERFACE GRÁFICA
# ============================================================================
def abrir_gui():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    janela = tk.Tk()
    janela.title("Validador Prestação de Contas")
    janela.geometry("1300x680")
    resultados = []

    topo = ttk.Frame(janela, padding=8)
    topo.pack(fill="x")
    var_filtro = tk.BooleanVar(value=True)
    lbl = ttk.Label(topo, text="Selecione um ou mais arquivos TXT de prestação de contas.",
                    font=("Segoe UI", 10, "bold"))

    colunas = ("Arquivo", "Status", "Linha", "Registro", "Campo", "Posição", "Valor", "Mensagem")
    larguras = (230, 60, 50, 75, 230, 75, 170, 520)
    frame = ttk.Frame(janela, padding=(8, 0, 8, 8))
    frame.pack(fill="both", expand=True)
    tree = ttk.Treeview(frame, columns=colunas, show="headings")
    for c, w in zip(colunas, larguras):
        tree.heading(c, text=c)
        tree.column(c, width=w, anchor="w", stretch=(c == "Mensagem"))
    sy = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    sx = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
    tree.grid(row=0, column=0, sticky="nsew")
    sy.grid(row=0, column=1, sticky="ns")
    sx.grid(row=1, column=0, sticky="ew")
    frame.rowconfigure(0, weight=1)
    frame.columnconfigure(0, weight=1)
    tree.tag_configure(ERRO, background="#F8CBAD")
    tree.tag_configure(AVISO, background="#FFE699")
    tree.tag_configure(OK, background="#E2F0D9")
    tree.tag_configure(INFO, background="#DDEBF7")

    def preencher():
        tree.delete(*tree.get_children())
        for caminho, res in resultados:
            for i in res.itens:
                if var_filtro.get() and i["Status"] == OK:
                    continue
                tree.insert("", "end", tags=(i["Status"],),
                            values=(os.path.basename(caminho), i["Status"], i["Linha"], i["Registro"],
                                    i["Campo"], i["Posição"], i["Valor"], i["Mensagem"]))
        partes = []
        for caminho, res in resultados:
            sit = "REPROVADO" if res.conta(ERRO) else "APROVADO"
            partes.append(f"{os.path.basename(caminho)}: {sit} ({res.conta(ERRO)} erro(s), "
                          f"{res.conta(AVISO)} aviso(s))")
        lbl.config(text="   |   ".join(partes) if partes else "Nenhum arquivo validado.",
                   foreground="#C00000" if any(r.conta(ERRO) for _, r in resultados) else "#00703C")

    def selecionar():
        arqs = filedialog.askopenfilenames(title="Selecione os arquivos",
                                           filetypes=[("Arquivos TXT", "*.txt *.TXT"), ("Todos", "*.*")])
        if not arqs:
            return
        resultados.clear()
        for a in arqs:
            try:
                resultados.append((a, validar_arquivo(a)))
            except Exception as e:
                messagebox.showerror("Erro", f"Falha ao ler {a}:\n{e}")
        preencher()

    def exportar():
        if not resultados:
            messagebox.showinfo("Exportar", "Valide ao menos um arquivo antes.")
            return
        destino = filedialog.asksaveasfilename(
            defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
            initialfile=f"Validacao_PC_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
        if not destino:
            return
        try:
            exportar_excel(resultados, destino)
            messagebox.showinfo("Exportar", f"Relatório salvo em:\n{destino}")
        except ImportError:
            messagebox.showerror("Exportar", "Instale o openpyxl: pip install openpyxl")

    ttk.Button(topo, text="Selecionar arquivo(s)…", command=selecionar).pack(side="left")
    ttk.Button(topo, text="Exportar Excel", command=exportar).pack(side="left", padx=6)
    ttk.Checkbutton(topo, text="Mostrar só erros/avisos", variable=var_filtro,
                    command=preencher).pack(side="left", padx=6)
    lbl.pack(side="left", padx=12)
    janela.mainloop()


# ============================================================================
if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    if not args:
        abrir_gui()
    else:
        todos = []
        for arq in args:
            r = validar_arquivo(arq)
            todos.append((arq, r))
            print(relatorio_texto(arq, r, so_problemas="--tudo" not in sys.argv))
        try:
            destino = os.path.join(os.path.dirname(os.path.abspath(args[0])),
                                   f"Validacao_PC_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
            exportar_excel(todos, destino)
            print(f"\nRelatório Excel: {destino}")
        except ImportError:
            print("\n(openpyxl não instalado — relatório Excel não gerado)")