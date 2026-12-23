# Validador de Prestação de Contas

> **EN:** Python validator that checks fixed-width TXT accountability files position by position before they are sent to the bank, reporting line, field, position, value found and reason for each problem.

![Validação de um arquivo de exemplo reprovado: cada problema com linha, campo, posição, valor e motivo.](docs/app.png)
<sub>Validação de um arquivo de exemplo reprovado: cada problema com linha, campo, posição, valor e motivo.</sub>


Valida, **posição a posição**, os arquivos TXT de prestação de contas que o escritório envia ao banco, **antes do envio**. Um arquivo recusado pelo banco atrasa o repasse; aqui cada problema aparece com a linha, o campo, a posição, o valor encontrado e o motivo.

Funciona com interface (duplo clique) ou pela linha de comando, e exporta o relatório para Excel.

<!-- Adicione aqui um print da tela: ![Tela](docs/tela.png) -->

## O que confere

**Arquivo**
- Encoding: só ASCII (acentos e caracteres especiais derrubam o arquivo)
- Quebras de linha no padrão CRLF
- Nome no padrão `pc_<sigla>_<código>_AAAAMMDD_NN.TXT`, com a sigla certa
- Tamanho exato de todas as linhas; aponta espaço sobrando no fim ou campo deslocado
- Estrutura: header na primeira linha, trailer na última, um de cada, nenhuma linha em branco

**Campos** (header, detalhe e trailer)
- Numéricos sem espaço e sem letra (zeros à esquerda), datas válidas em DDMMAAAA
- Textos preenchidos e alinhados à esquerda, áreas de brancos realmente em branco
- Textos fixos (`PRESTACAO DE CONTAS`, `H`, `T`) e domínios (`MO`/`LP`, `HO`/`PC`)

**Regras de negócio do layout**
- Juros = Atualizado − Inicial
- Débito = Recebido − Honorários
- Repasse = Recebido − Honorários − Despesas
- Tipo PC: Multa + Honorários + Despesas + Repasse = Recebido
- Tipo HO: Honorários + Despesas = Recebido
- Multa sempre zerada; Recebido igual ao valor recebido do CNAB
- Datas de remessa e pagamento não podem ser posteriores à geração do arquivo
- Nosso número (boleto) não pode se repetir; contrato + vencimento repetido gera aviso

**Trailer**
- Lote e data iguais aos do header
- Quantidade de registros igual à de detalhes
- Total igual à soma dos valores recebidos

Cada verificação sai como **ERRO**, **AVISO**, **INFO** ou **OK**. Arquivo com algum erro aparece como **REPROVADO** no resumo.

### Sigla com 3 posições

O layout oficial prevê a sigla da empresa com 2 posições (linha de 251 colunas), mas o banco aceita a sigla com 3 posições (252 colunas), o que desloca todos os campos depois dela. O validador ajusta as posições automaticamente a partir do tamanho da sigla configurada.

## Como rodar

Requer Python 3.10 ou superior. A validação usa só a biblioteca padrão; o `openpyxl` é necessário apenas para exportar o Excel.

```bash
pip install -r requirements.txt

python validador_prestacao_contas.py                    # abre a janela
python validador_prestacao_contas.py exemplos/*.TXT     # relatório no console + Excel
python validador_prestacao_contas.py exemplos/*.TXT --tudo   # inclui as verificações OK
```

A pasta `exemplos/` traz dois arquivos fictícios: `..._01.TXT` (correto, sai APROVADO) e `..._02.TXT` (com cinco erros comuns de montagem). Para gerar outros:

```bash
python gerar_exemplos.py --registros 50 --data 2026-12-18
```

## Configuração

Copie `.env.example` para `.env` e informe a sigla do escritório:

| Variável | Para que serve |
|---|---|
| `VALIDADOR_SIGLA` | sigla esperada no nome do arquivo e no detalhe; o tamanho dela (2 ou 3) define o layout |

## Testes

```bash
pip install pytest
pytest
```

## Tecnologias

Python (biblioteca padrão), Tkinter, openpyxl, pytest.

---

Os arquivos de `exemplos/` são fictícios, gerados por `gerar_exemplos.py`.
