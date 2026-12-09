"""
O catálogo das naturezas da autorização.

A autorização tem dois campos de classificação, e o financeiro lê os dois:

* **NATUREZA 1 / SUB OPERAÇÃO** — célula F29, "CENTRO DE CUSTO" no modelo
  (CUSTOS OPERACIONAIS, DESPESAS COM OPERAÇÃO…);
* **NATUREZA 2 / DESCRIÇÃO** — célula H29, "NAT. DESPESA / CUSTO", que
  depende da primeira (SOFTWARE, TELEFONIA E INTERNET…).

Pedido de 25/11/2026: ao preencher a autorização é obrigatório marcar as
duas, e a lista é editável em Configuração › Naturezas, com itens novos.

Enquanto ninguém salvou a lista pelo painel, ela é **calculada**, não gravada:
os grupos do próprio modelo da compra avulsa (aba Planilha1 — a mesma lista
suspensa que o Excel oferece em F29 e, dependente dela, em H29) mais os pares
que as contas e os lançamentos já usam. Assim nenhuma conta em operação fica
com uma natureza que a tela não oferece, e nada é escrito em disco antes de
alguém salvar de propósito.

O arquivo, quando existe, é `config/naturezas.yaml` — fora do git como os
outros cadastros.
"""

from __future__ import annotations

import logging
import re
from dataclasses import dataclass, field
from pathlib import Path

import yaml

from automacao.nucleo import config as cfg
from automacao.nucleo.modelos import normalizar

log = logging.getLogger("automacao.orcamento.naturezas")

ARQUIVO = "naturezas.yaml"

CABECALHO = (
    "# Naturezas da autorização de pagamento, editadas em Configuração › Naturezas.\n"
    "#\n"
    "# natureza1: vai para F29 (NATUREZA 1 / SUB OPERAÇÃO, \"centro de custo\" no modelo).\n"
    "# natureza2: as opções de H29 (NATUREZA 2 / DESCRIÇÃO) dentro daquela natureza 1.\n"
    "#\n"
    "# Tirar um item daqui não muda conta nem lançamento que já o usam: eles\n"
    "# continuam com o valor que têm, e a tela mostra \"fora da lista\".\n"
)


@dataclass
class Grupo:
    """Uma NATUREZA 1 e as NATUREZA 2 que cabem nela."""

    nome: str
    itens: list[str] = field(default_factory=list)


def caminho() -> Path:
    # Lido na hora, não no import: os testes apontam `DIR_CONFIG` para uma
    # pasta temporária, e um caminho congelado no import gravaria na produção.
    return cfg.DIR_CONFIG / ARQUIVO


def salvo() -> bool:
    """Já existe lista gravada? Sem ela, a tela avisa que a lista é a calculada."""
    return caminho().is_file()


def limpar(texto: object) -> str:
    """
    Espaço e caractere de controle fora.

    A lista do modelo tem "DESPESAS TRIBUTA\\x81RIAS" — sobra de uma conversão
    de acentos que deixou um caractere invisível no meio da palavra. Gravado
    assim, o nome nunca casaria com o que alguém digita.
    """
    bruto = re.sub(r"[\x00-\x1f\x7f-\x9f]", "", str(texto or ""))
    return re.sub(r"\s+", " ", bruto).strip()


def _chave(texto: str) -> str:
    return normalizar(texto)


# --------------------------------------------------------------------------- #
# Leitura e gravação
# --------------------------------------------------------------------------- #


def listar() -> list[Grupo]:
    """A lista em vigor: a gravada, ou a calculada enquanto não há gravada."""
    if salvo():
        try:
            return _ler(caminho())
        except Exception as exc:  # noqa: BLE001 — arquivo estragado não derruba a tela
            log.warning("naturezas.yaml ilegível, usando a lista calculada: %s", exc)
    return semente()


def _ler(arquivo: Path) -> list[Grupo]:
    dados = yaml.safe_load(arquivo.read_text(encoding="utf-8")) or {}
    grupos: list[Grupo] = []
    for bruto in dados.get("naturezas") or []:
        nome = limpar((bruto or {}).get("natureza1"))
        if not nome:
            continue
        itens = [limpar(i) for i in (bruto.get("natureza2") or [])]
        grupos.append(Grupo(nome, _sem_repetir(itens)))
    return grupos


def salvar(grupos: list[Grupo]) -> Path:
    """
    Grava a lista inteira. Grupo sem nome sai; item repetido (ignorando
    acento e maiúsculas) fica uma vez só, na primeira grafia.
    """
    limpos: list[Grupo] = []
    vistos: set[str] = set()
    for g in grupos:
        nome = limpar(g.nome)
        if not nome or _chave(nome) in vistos:
            continue
        vistos.add(_chave(nome))
        limpos.append(Grupo(nome, _sem_repetir(limpar(i) for i in g.itens)))
    corpo = yaml.safe_dump(
        {"naturezas": [{"natureza1": g.nome, "natureza2": g.itens} for g in limpos]},
        allow_unicode=True, sort_keys=False, default_flow_style=False,
        width=4096, indent=2,
    )
    destino = caminho()
    destino.parent.mkdir(parents=True, exist_ok=True)
    destino.write_text(CABECALHO + corpo, encoding="utf-8")
    return destino


def _sem_repetir(itens) -> list[str]:
    saida: list[str] = []
    vistos: set[str] = set()
    for item in itens:
        if item and _chave(item) not in vistos:
            vistos.add(_chave(item))
            saida.append(item)
    return saida


# --------------------------------------------------------------------------- #
# A lista calculada
# --------------------------------------------------------------------------- #


def semente() -> list[Grupo]:
    """
    Modelo da autorização primeiro, depois o que está em uso.

    A grafia que vale é a primeira encontrada: "SOFTWARE" do modelo ganha de
    "Software" de uma conta. A conta continua escrevendo "Software" — a tela
    mostra o valor dela como está, e só muda se alguém escolher outro.
    """
    grupos: dict[str, Grupo] = {}

    def juntar(nome: str, itens) -> None:
        nome = limpar(nome)
        if not nome:
            return
        grupo = grupos.setdefault(_chave(nome), Grupo(nome))
        grupo.itens = _sem_repetir([*grupo.itens, *(limpar(i) for i in itens)])

    for nome, itens in _do_modelo():
        juntar(nome, itens)
    for n1, n2 in pares_em_uso():
        juntar(n1, [n2] if n2 else [])

    for g in grupos.values():
        # "OUTROS …" por último, como no modelo; o resto em ordem alfabética —
        # numa lista suspensa longa, é a ordem em que se procura.
        g.itens.sort(key=lambda i: (_chave(i).startswith("outr"), _chave(i)))
    return list(grupos.values())


def usos() -> list[tuple[str, str, str]]:
    """
    (natureza 1, natureza 2, quem usa) — contas do registro e lançamentos
    não cancelados. A tela de Configuração mostra isto para ninguém tirar da
    lista, sem saber, a natureza de uma conta em operação.
    """
    saida: list[tuple[str, str, str]] = []
    try:
        for conta in cfg.contas():
            a = conta.autorizacao
            if a.centro_custo or a.natureza:
                saida.append((a.centro_custo or "", a.natureza or "", conta.rotulo))
    except Exception as exc:  # noqa: BLE001 — registro com problema não some com a lista
        log.warning("naturezas: não li o registro das contas: %s", exc)
    try:
        from automacao.orcamento.lancamentos import listar_lancamentos

        for lanc in listar_lancamentos(incluir_cancelados=False):
            if lanc.natureza1 or lanc.natureza2:
                saida.append((lanc.natureza1, lanc.natureza2, f"compra: {lanc.descricao}"))
    except Exception as exc:  # noqa: BLE001
        log.warning("naturezas: não li os lançamentos: %s", exc)
    return saida


def pares_em_uso() -> list[tuple[str, str]]:
    """(natureza 1, natureza 2) das contas do registro e dos lançamentos."""
    return [(n1, n2) for n1, n2, _ in usos() if n1]


def fora_da_lista(grupos: list[Grupo] | None = None) -> list[tuple[str, str, list[str]]]:
    """
    Pares em uso que a lista não oferece, com quem os usa.

    Não é erro: a conta segue escrevendo o que tem. É aviso — na próxima
    etapa 3 dela, a tela mostra a natureza como "fora da lista".
    """
    mapa = {_chave(g.nome): {_chave(i) for i in g.itens}
            for g in (grupos if grupos is not None else listar())}
    juntos: dict[tuple[str, str], list[str]] = {}
    for n1, n2, quem in usos():
        dentro = _chave(n1) in mapa and (not n2 or _chave(n2) in mapa[_chave(n1)])
        if not dentro:
            juntos.setdefault((n1, n2), []).append(quem)
    return [(n1, n2, quem) for (n1, n2), quem in sorted(juntos.items())]


def contagem_de_uso(grupos: list[Grupo] | None = None) -> dict[str, int]:
    """Natureza 1 → quantos usam (contas + compras), para a tela."""
    contagem: dict[str, int] = {}
    nomes = {_chave(g.nome): g.nome for g in (grupos if grupos is not None else listar())}
    for n1, _n2, _quem in usos():
        nome = nomes.get(_chave(n1))
        if nome:
            contagem[nome] = contagem.get(nome, 0) + 1
    return contagem


#: (caminho, data de modificação) → grupos. Abrir o modelo leva um segundo;
#: a lista calculada é pedida a cada tela com o formulário.
_CACHE_MODELO: dict[tuple[str, float], list[tuple[str, list[str]]]] = {}


def _do_modelo() -> list[tuple[str, list[str]]]:
    """
    Os grupos da aba Planilha1 do modelo da compra avulsa.

    Na linha 3, cada grupo é um par de células: o nome do intervalo
    ("custo1") e, ao lado, a NATUREZA 1. As NATUREZA 2 são o intervalo
    nomeado de mesmo nome (custo1 = Planilha1!$C$5:$C$54), com "-" nas
    linhas vagas — é o que o Excel usa para a lista dependente de H29
    (`INDIRECT`). Ler até onde o intervalo vai, e não "até acabar a
    coluna": abaixo da linha 54 a aba tem outras tabelas, e a primeira
    leitura trouxe "CUSTOS OPERACIONAIS" como item de si mesma.
    Só leitura — o modelo nunca é salvo aqui.
    """
    try:
        from automacao.orcamento.processo import localizar_modelo

        modelo = localizar_modelo()
        if modelo is None:
            return []
        chave = (str(modelo), modelo.stat().st_mtime)
    except Exception as exc:  # noqa: BLE001
        log.warning("naturezas: modelo da compra avulsa indisponível: %s", exc)
        return []
    if chave in _CACHE_MODELO:
        return _CACHE_MODELO[chave]

    grupos: list[tuple[str, list[str]]] = []
    try:
        import warnings

        from openpyxl import load_workbook

        with warnings.catch_warnings():
            # "Data Validation extension is not supported": é a lista suspensa
            # que estamos lendo por outro caminho. Aviso sem utilidade aqui.
            warnings.simplefilter("ignore")
            wb = load_workbook(modelo, read_only=True, data_only=True)
        try:
            if "Planilha1" in wb.sheetnames:
                linhas = list(wb["Planilha1"].iter_rows(min_row=1, max_row=120, values_only=True))
                cabeca = linhas[2] if len(linhas) > 2 else ()
                for col, valor in enumerate(cabeca):
                    rotulo = str(valor or "").strip()
                    if not re.fullmatch(r"custo\d+", rotulo) or col + 1 >= len(cabeca):
                        continue
                    nome = limpar(cabeca[col + 1])
                    primeira, ultima = _faixa_do_nome(wb, rotulo, padrao=(5, 54))
                    itens = [limpar(l[col + 1]) for l in linhas[primeira - 1:ultima]
                             if col + 1 < len(l)]
                    itens = [i for i in itens if i and i != "-"]
                    if nome and nome != "-":
                        grupos.append((nome, itens))
        finally:
            wb.close()
    except Exception as exc:  # noqa: BLE001 — sem o modelo, fica só o que está em uso
        log.warning("naturezas: não li a lista do modelo: %s", exc)
    _CACHE_MODELO[chave] = grupos
    return grupos


def _faixa_do_nome(wb, nome: str, padrao: tuple[int, int]) -> tuple[int, int]:
    """
    Linhas (primeira, última) do intervalo nomeado `nome` — "custo1" →
    Planilha1!$C$5:$C$54 → (5, 54). Sem o nome no arquivo, `padrao`.
    """
    try:
        definido = wb.defined_names.get(nome)
        texto = definido.attr_text if definido is not None else ""
    except Exception:  # noqa: BLE001 — versões do openpyxl guardam diferente
        texto = ""
    achado = re.search(r"\$?[A-Z]{1,3}\$?(\d+)\s*:\s*\$?[A-Z]{1,3}\$?(\d+)", texto or "")
    if not achado:
        return padrao
    primeira, ultima = int(achado.group(1)), int(achado.group(2))
    return (primeira, ultima) if 0 < primeira <= ultima <= 120 else padrao


# --------------------------------------------------------------------------- #
# Para os formulários
# --------------------------------------------------------------------------- #


def opcoes(grupos: list[Grupo] | None = None) -> dict[str, list[str]]:
    """natureza 1 → natureza 2, na ordem da lista. Vai para o JS do formulário."""
    return {g.nome: list(g.itens) for g in (grupos if grupos is not None else listar())}


def conferir(natureza1: str | None, natureza2: str | None) -> tuple[str, str]:
    """
    As duas preenchidas, ou `ValueError` com o recado da tela.

    Não exige que estejam na lista: conta antiga com "Software" escrito à mão
    continua valendo até alguém trocar. Exigir a lista aqui obrigaria a mexer
    no que está em operação só para gerar a autorização do mês.
    """
    n1, n2 = limpar(natureza1), limpar(natureza2)
    if not n1:
        raise ValueError("escolha a NATUREZA 1 / SUB OPERAÇÃO (F29 da autorização)")
    if not n2:
        raise ValueError("escolha a NATUREZA 2 / DESCRIÇÃO (H29 da autorização)")
    return n1, n2
