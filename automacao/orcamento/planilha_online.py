"""
Atualiza a planilha online "Previsão Orçamentária - TI" (aba Base, tabela
Tabela1) com as linhas do relatório — pedido de 07/12/2026.

O que manda aqui, e por quê:

* **Nada muda sem prévia.** `previa()` só lê e devolve o plano; `gravar()`
  refaz o plano e confere que é o mesmo que a pessoa viu (`assinatura`). A
  planilha é coautorada no SharePoint: se alguém mexeu nela no meio, ou se o
  painel ganhou um valor novo, a gravação para e pede outra prévia. É a regra
  do usuário para pasta de trabalho dele: nenhuma alteração sem explicação
  prévia do que vai mudar.
* **Nunca apaga linha**, nunca escreve em VALOR RECEB. (é do financeiro) nem
  na fórmula de VALOR REST. Linha que o painel não reconhece fica como está.
* **A nomenclatura da planilha vale.** Linha nova entra pela própria tabela
  (herda formato e a fórmula da coluna calculada); fornecedor e naturezas de
  linha que o painel não escreveu não são trocados; fornecedor de linha nova
  repete a grafia que a planilha já usava para o mesmo processo.
* **Grava pelo Excel (COM), nunca com openpyxl.** O arquivo tem segmentações
  de dados, Python no Excel e metadados do SharePoint (customXml): o openpyxl
  descarta os três ao salvar — o mesmo motivo de `entrega/planilha_contas.py`.
* **Cópia do arquivo inteiro antes de gravar**, na pasta de backups do painel.

Como a linha é achada no mês seguinte: a observação que o painel escreve é
"<situação> | <nome do processo>" (ex.: "Recorrente sem autorização (valor
estimado) | Operadora Filial Centro (base out/2026)"). O que vem depois do " | ",
sem o parêntese final, é a `chave` da linha do relatório. Linhas antigas, de
antes do painel, são achadas pela NF ou, só nas contas fixas, pelo
fornecedor (e pelo valor, quando há duas do mesmo fornecedor no mês) — e a
prévia diz qual foi o caso, para conferir.
"""

from __future__ import annotations

import difflib
import gc
import hashlib
import logging
import re
from contextlib import contextmanager
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any, Iterator
from urllib.parse import unquote

import yaml

from automacao.nucleo import config as cfg
from automacao.nucleo.modelos import Competencia, normalizar
from automacao.orcamento.relatorio import Linha, Relatorio

log = logging.getLogger("automacao.orcamento.planilha_online")

ARQUIVO_CONFIG = "planilha_online.yaml"
ABA_PADRAO = "Base"
TABELA_PADRAO = "Tabela1"
#: Como o nome do arquivo começa, para achá-lo aberto no Excel sem endereço.
NOME_ESPERADO = "Previsão Orçamentária - TI"

C_NUM = "#"
C_VENC = "DATA VENCIMENTO"
C_FORN = "FORNECEDOR/BENEFICIÁRIO"
C_N1 = "NATUREZA1/SUBOPERAÇÃO"
C_N2 = "NATUREZA2/DESCRIÇÃO"
C_NF = "NF"
C_VALOR = "VALOR"
C_RECEB = "VALOR RECEB."
C_REST = "VALOR REST."
C_MES = "MÊS"
C_ANO = "ANO"
C_REG = "REGIONAL"
C_COOP = "COOPERATIVA"
C_OBS = "OBSERVAÇÃO"

#: As colunas que a tabela precisa ter. Faltando uma, a planilha mudou de
#: desenho e o painel não escreve nada — melhor parar do que errar de coluna.
OBRIGATORIAS = (C_NUM, C_VENC, C_FORN, C_N1, C_N2, C_NF, C_VALOR, C_RECEB,
                C_REST, C_MES, C_ANO, C_REG, C_COOP, C_OBS)

#: Colunas que o painel nunca escreve: a de quem recebe o pagamento e a
#: fórmula. (# só em linha nova.)
INTOCAVEIS = frozenset({C_RECEB, C_REST})

REGIONAL_PADRAO = "MATRIZ"


class ErroPlanilhaOnline(RuntimeError):
    """Recado para a tela: o que impediu de ler ou gravar a planilha online."""


# --------------------------------------------------------------------------- #
# Configuração: onde está a planilha
# --------------------------------------------------------------------------- #


def caminho_config() -> Path:
    # Lido na hora (testes apontam DIR_CONFIG para pasta temporária).
    return cfg.DIR_CONFIG / ARQUIVO_CONFIG


def configuracao() -> dict:
    p = caminho_config()
    dados = {}
    if p.is_file():
        try:
            dados = yaml.safe_load(p.read_text(encoding="utf-8")) or {}
        except Exception as exc:  # noqa: BLE001
            log.warning("planilha_online.yaml ilegível: %s", exc)
    return {
        "endereco": str(dados.get("endereco") or "").strip(),
        "aba": str(dados.get("aba") or ABA_PADRAO).strip(),
        "tabela": str(dados.get("tabela") or TABELA_PADRAO).strip(),
    }


def salvar_endereco(endereco: str) -> Path:
    """Guarda o endereço (o "Copiar caminho" do Excel) em config/planilha_online.yaml."""
    endereco = (endereco or "").strip().strip('"')
    if not endereco:
        raise ErroPlanilhaOnline("cole o endereço da planilha (Excel › Arquivo › Informações › Copiar caminho)")
    if "_layouts/15/Doc.aspx" in endereco or "/:x:/" in endereco:
        # Link de compartilhamento: o Excel da área de trabalho não abre por ele.
        raise ErroPlanilhaOnline(
            "esse é o link de compartilhamento, que o Excel não abre direto. Abra a "
            "planilha no Excel da área de trabalho e use Arquivo › Informações › "
            "Copiar caminho — o endereço termina em .xlsm.")
    atual = configuracao()
    atual["endereco"] = endereco
    p = caminho_config()
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(
        "# Planilha online que Relatório › Atualizar planilha online mantém em dia.\n"
        "# endereco: o 'Copiar caminho' do Excel (Arquivo › Informações).\n"
        + yaml.safe_dump(atual, allow_unicode=True, sort_keys=False, width=4096),
        encoding="utf-8")
    log.info("planilha online: endereço guardado (%s)", _nome_do_arquivo(endereco))
    return p


def _nome_do_arquivo(endereco: str) -> str:
    return unquote(re.split(r"[\\/]", endereco.rstrip("/\\"))[-1].split("?")[0])


# --------------------------------------------------------------------------- #
# A planilha lida
# --------------------------------------------------------------------------- #


@dataclass
class LinhaPlanilha:
    """Uma linha de dados da tabela. `numero` 1 = primeira linha abaixo do cabeçalho."""

    numero: int
    valores: dict[str, Any]

    def __getitem__(self, coluna: str) -> Any:
        return self.valores.get(coluna)

    @property
    def mes_ano(self) -> tuple[int, int] | None:
        mes, ano = _inteiro(self[C_MES]), _inteiro(self[C_ANO])
        return (mes, ano) if mes and ano else None

    @property
    def prefixo(self) -> str:
        return separar_observacao(self[C_OBS])[0]

    @property
    def chave(self) -> str:
        return separar_observacao(self[C_OBS])[1]


_RE_DETALHE_FINAL = re.compile(
    r"\s*\((?:base|parcela|aporte|compra em|R\$)[^()]*\)\s*$", re.IGNORECASE)


def separar_observacao(texto: Any) -> tuple[str, str]:
    """
    "Recorrente sem autorização (valor estimado) | Operadora Filial Centro (base
    out/2026)" → ("Recorrente sem autorização (valor estimado)", "Operadora
    Filial Centro"). Sem " | ", não é linha no formato do painel: ("", "").
    """
    texto = str(texto or "").strip()
    if " | " not in texto:
        return "", ""
    prefixo, resto = texto.split(" | ", 1)
    anterior = None
    while anterior != resto:
        anterior = resto
        resto = _RE_DETALHE_FINAL.sub("", resto)
    return prefixo.strip(), resto.strip()


def _inteiro(valor: Any) -> int | None:
    try:
        return int(float(str(valor).strip()))
    except (TypeError, ValueError):
        return None


def _data(valor: Any) -> date | None:
    if isinstance(valor, datetime):
        return date(valor.year, valor.month, valor.day)
    if isinstance(valor, date):
        return valor
    return None


def _numero(valor: Any) -> float | None:
    if isinstance(valor, bool):
        return None
    if isinstance(valor, (int, float, Decimal)):
        return float(valor)
    return None


def _texto(valor: Any) -> str:
    if valor is None:
        return ""
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    return str(valor).strip()


def _nf(valor: Any) -> str:
    """NF para comparar: só dígitos, sem zero à esquerda ("0012345" = "12345")."""
    digitos = re.sub(r"\D", "", _texto(valor))
    return digitos.lstrip("0") or digitos


_PALAVRAS_VAZIAS = {"s", "a", "sa", "ltda", "me", "eireli", "epp", "de", "do", "da",
                    "dos", "das", "e", "em", "the", "inc", "pbc", "cia"}


def _palavras_do_nome(nome: Any) -> list[str]:
    limpo = re.sub(r"\([^)]*\)", " ", _texto(nome))       # "(MARCA)", "(COTAÇÃO)"
    limpo = re.sub(r"[^a-z0-9 ]+", " ", normalizar(limpo))
    return [p for p in limpo.split() if p not in _PALAVRAS_VAZIAS]


def mesmo_fornecedor(a: Any, b: Any) -> bool:
    """
    "EMPRESA DE TELECOM S/A (MARCA)" e "EMPRESA DE TELECOM S/A" são o mesmo;
    "ALFA CONSULTORIA" e "ALFA INTELIGENCIA & TECNOLOGIA LTDA" também (a
    planilha abrevia). A primeira palavra decide; sem ela, a semelhança.
    """
    pa, pb = _palavras_do_nome(a), _palavras_do_nome(b)
    if not pa or not pb:
        return False
    if pa[0] == pb[0]:
        return True
    return difflib.SequenceMatcher(None, " ".join(pa), " ".join(pb)).ratio() >= 0.8


# --------------------------------------------------------------------------- #
# O plano
# --------------------------------------------------------------------------- #


@dataclass
class Mudanca:
    """Linha que já está na planilha e muda (ou já está igual)."""

    linha: LinhaPlanilha
    item: Linha
    #: Como foi achada: "nome", "nf", "fornecedor", "fornecedor e valor".
    como: str
    campos: dict[str, tuple[Any, Any]] = field(default_factory=dict)

    @property
    def conferir(self) -> bool:
        """Achada por aproximação: a prévia pede um olho a mais."""
        return self.como.startswith("fornecedor")


@dataclass
class Nova:
    item: Linha
    valores: dict[str, Any]


@dataclass
class SemPar:
    """Item do painel que não foi escrito: a planilha tem candidatas demais."""

    item: Linha
    motivo: str
    candidatas: list[LinhaPlanilha] = field(default_factory=list)


@dataclass
class Plano:
    meses: list[Competencia]
    mudancas: list[Mudanca] = field(default_factory=list)
    iguais: list[Mudanca] = field(default_factory=list)
    novas: list[Nova] = field(default_factory=list)
    sem_par: list[SemPar] = field(default_factory=list)
    #: Itens do relatório que não vão para a planilha (sem valor nenhum).
    fora: list[tuple[Linha, str]] = field(default_factory=list)
    #: Linhas da planilha, nos meses do plano, que o painel não reconheceu.
    alheias: list[LinhaPlanilha] = field(default_factory=list)
    assinatura: str = ""

    @property
    def vazio(self) -> bool:
        return not self.mudancas and not self.novas


def _valores_do_item(item: Linha) -> dict[str, Any]:
    """A linha do relatório nas colunas da planilha online."""
    return {
        C_VENC: item.vencimento,
        C_FORN: item.fornecedor,
        C_N1: item.natureza1,
        C_N2: item.natureza2,
        C_NF: item.nf,
        C_VALOR: (item.valor_centavos / 100) if item.valor_centavos is not None else None,
        C_MES: item.competencia.mes,
        C_ANO: item.competencia.ano,
        C_REG: item.regional,
        C_COOP: item.cooperativa,
        C_OBS: item.observacao,
    }


def _igual(coluna: str, atual: Any, novo: Any) -> bool:
    if coluna == C_VENC:
        return _data(atual) == _data(novo)
    if coluna == C_VALOR:
        a, b = _numero(atual), _numero(novo)
        return a is not None and b is not None and abs(a - b) < 0.005
    if coluna == C_NF:
        return _nf(atual) == _nf(novo)
    return _texto(atual) == _texto(novo)


def _campos_a_mudar(linha: LinhaPlanilha, item: Linha, *, do_painel: bool) -> dict:
    """
    O que muda numa linha achada.

    Valor, vencimento, NF e observação são do painel: é para eles que a
    atualização existe. Naturezas, só na linha que o painel já escreveu antes
    (achada pelo nome) — em linha antiga elas são a nomenclatura da planilha e
    ficam, a não ser que estejam vazias. Fornecedor, regional e cooperativa só
    preenchem célula vazia.
    """
    novo = _valores_do_item(item)
    campos: dict[str, tuple[Any, Any]] = {}

    def propor(coluna: str, valor: Any) -> None:
        if valor in (None, ""):
            return
        if not _igual(coluna, linha[coluna], valor):
            campos[coluna] = (linha[coluna], valor)

    for coluna in (C_VENC, C_VALOR, C_NF, C_OBS):
        propor(coluna, novo[coluna])
    for coluna in (C_N1, C_N2):
        if do_painel or _texto(linha[coluna]) == "":
            propor(coluna, novo[coluna])
    for coluna in (C_FORN, C_REG, C_COOP):
        if _texto(linha[coluna]) == "":
            propor(coluna, novo[coluna] or (REGIONAL_PADRAO if coluna != C_FORN else ""))
    return campos


def planejar(linhas: list[LinhaPlanilha], rel: Relatorio) -> Plano:
    """
    Compara a tabela lida com o relatório e diz o que faria. Não escreve nada.

    Por mês, em três passadas, da mais segura para a menos: o nome do processo
    na observação; a NF; e — só para conta fixa — o fornecedor, desempatando
    pelo valor quando o mesmo fornecedor tem mais de uma linha no mês (operadora
    com várias linhas, fornecedor com duas licenças). Linha disputada por dois itens não vai para nenhum: o item
    fica "sem par" e a prévia mostra as candidatas. Sem candidata nenhuma, o
    item vira linha nova.
    """
    plano = Plano(meses=list(rel.meses))
    meses = {(m.mes, m.ano) for m in rel.meses}
    do_periodo = [l for l in linhas if l.mes_ano in meses]
    usadas: set[int] = set()

    itens: list[Linha] = []
    for item in rel.linhas:
        if item.valor_centavos is None:
            plano.fora.append((item, "sem valor nenhum no painel (nem fatura, nem mês pago, nem valor aproximado)"))
        else:
            itens.append(item)

    def do_mes(item: Linha) -> list[LinhaPlanilha]:
        alvo = (item.competencia.mes, item.competencia.ano)
        return [l for l in do_periodo if l.mes_ano == alvo and l.numero not in usadas]

    achados: dict[int, Mudanca] = {}  # id(item) → mudança

    def casar(item: Linha, linha: LinhaPlanilha, como: str) -> None:
        usadas.add(linha.numero)
        achados[id(item)] = Mudanca(linha, item, como)

    # 1) pelo nome do processo (linha que o painel mesmo escreveu)
    for item in itens:
        chave = normalizar(item.chave)
        if not chave:
            continue
        cands = [l for l in do_mes(item) if normalizar(l.chave) == chave]
        if len(cands) == 1:
            casar(item, cands[0], "nome")

    # 2) pela NF
    for item in itens:
        if id(item) in achados or not _nf(item.nf):
            continue
        cands = [l for l in do_mes(item) if _nf(l[C_NF]) == _nf(item.nf)]
        if len(cands) == 1:
            casar(item, cands[0], "nf")

    # 3) conta fixa: pelo fornecedor, e pelo valor no empate. Linha que já
    #    tem o nome de outro item do painel na observação não entra aqui.
    chaves_do_painel = {normalizar(i.chave) for i in itens if i.chave}
    escolhas: dict[int, tuple[LinhaPlanilha, str]] = {}
    disputadas: dict[int, list[Linha]] = {}
    candidatas_de: dict[int, list[LinhaPlanilha]] = {}
    for item in itens:
        if id(item) in achados:
            continue
        cands = [l for l in do_mes(item)
                 if mesmo_fornecedor(l[C_FORN], item.fornecedor)
                 and normalizar(l.chave) not in chaves_do_painel]
        candidatas_de[id(item)] = cands
        if item.tipo != "recorrente" or not cands:
            continue
        valor = item.valor_centavos / 100
        mesmo_valor = [l for l in cands if _numero(l[C_VALOR]) is not None
                       and abs(_numero(l[C_VALOR]) - valor) < 0.005]
        if len(cands) == 1:
            escolha = (cands[0], "fornecedor")
        elif len(mesmo_valor) == 1:
            escolha = (mesmo_valor[0], "fornecedor e valor")
        else:
            continue
        escolhas[id(item)] = escolha
        disputadas.setdefault(escolha[0].numero, []).append(item)
    for item in itens:
        escolha = escolhas.get(id(item))
        if escolha and len(disputadas[escolha[0].numero]) == 1:
            casar(item, *escolha)

    # O que sobrou: linha nova, ou sem par se há candidata que pode ser ela.
    for item in itens:
        mudanca = achados.get(id(item))
        if mudanca is not None:
            mudanca.campos = _campos_a_mudar(mudanca.linha, item, do_painel=mudanca.como == "nome")
            (plano.mudancas if mudanca.campos else plano.iguais).append(mudanca)
            continue
        cands = [l for l in candidatas_de.get(id(item), []) if l.numero not in usadas]
        if item.tipo != "recorrente":
            # Compra e reserva só se casam pelo nome ou NF. Mesmo fornecedor
            # e mesmo valor no mês é sinal de que já foi lançada à mão.
            valor = item.valor_centavos / 100
            cands = [l for l in cands if _numero(l[C_VALOR]) is not None
                     and abs(_numero(l[C_VALOR]) - valor) < 0.005]
        if cands:
            motivo = ("a planilha tem mais de uma linha que pode ser esta"
                      if len(cands) > 1 else "a planilha tem uma linha parecida, lançada à mão")
            plano.sem_par.append(SemPar(item, motivo, cands))
        else:
            plano.novas.append(Nova(item, {}))

    _numerar_novas(plano, linhas)
    plano.alheias = [l for l in do_periodo if l.numero not in usadas]
    plano.assinatura = _assinatura(linhas, plano)
    return plano


def _numerar_novas(plano: Plano, linhas: list[LinhaPlanilha]) -> None:
    """Valores das linhas novas, em ordem de mês e vencimento, numeradas depois da maior."""
    proximo = max((_inteiro(l[C_NUM]) or 0 for l in linhas), default=0) + 1
    em_ordem = sorted(linhas, key=lambda l: (l.mes_ano or (0, 0))[::-1])  # mais antiga primeiro
    por_chave: dict[str, LinhaPlanilha] = {}
    for l in em_ordem:
        if l.chave:
            por_chave[normalizar(l.chave)] = l  # fica a mais recente
    plano.novas.sort(key=lambda n: (str(n.item.competencia), n.item.vencimento or date.max,
                                    n.item.observacao))
    for nova in plano.novas:
        item = nova.item
        modelo = por_chave.get(normalizar(item.chave))
        valores = _valores_do_item(item)
        valores[C_NUM] = proximo
        proximo += 1
        if modelo is not None:
            # Linha do mesmo processo em outro mês: repete o que ela usava.
            for coluna in (C_N1, C_N2, C_REG, C_COOP):
                valores[coluna] = valores[coluna] or _texto(modelo[coluna])
        # Fornecedor com a grafia da planilha: "EMPRESA DE TELECOM S/A (MARCA)",
        # "LOJA DE INFORMATICA" — a mais recente do mesmo fornecedor. Sem
        # nenhuma, em maiúsculas, como todas as outras linhas dela.
        mesma_grafia = modelo if modelo is not None and _texto(modelo[C_FORN]) else next(
            (l for l in reversed(em_ordem)
             if _texto(l[C_FORN]) and mesmo_fornecedor(l[C_FORN], item.fornecedor)), None)
        valores[C_FORN] = (_texto(mesma_grafia[C_FORN]) if mesma_grafia is not None
                           else (item.fornecedor or "").upper())
        valores[C_REG] = valores[C_REG] or REGIONAL_PADRAO
        valores[C_COOP] = valores[C_COOP] or REGIONAL_PADRAO
        nova.valores = valores


def _assinatura(linhas: list[LinhaPlanilha], plano: Plano) -> str:
    """Muda se a planilha ou o plano mudarem entre a prévia e a gravação."""
    h = hashlib.sha1()
    for l in linhas:
        h.update(repr((l.numero, sorted((k, _texto(v)) for k, v in l.valores.items()))).encode())
    for m in plano.mudancas:
        h.update(repr((m.linha.numero, sorted((k, _texto(v[1])) for k, v in m.campos.items()))).encode())
    for n in plano.novas:
        h.update(repr(sorted((k, _texto(v)) for k, v in n.valores.items())).encode())
    return h.hexdigest()


# --------------------------------------------------------------------------- #
# Excel (COM)
# --------------------------------------------------------------------------- #


@dataclass
class Leitura:
    linhas: list[LinhaPlanilha]
    endereco: str
    nome: str
    aberta_por_voce: bool
    somente_leitura: bool


def _mesmo_arquivo(a: str, b: str) -> bool:
    return unquote(a).replace("\\", "/").casefold() == unquote(b).replace("\\", "/").casefold()


def _procurar_aberta(app_existente, endereco: str):
    """A pasta já aberta no Excel da pessoa: pelo endereço, ou pelo nome esperado."""
    for wb in app_existente.Workbooks:
        try:
            cheio, nome = str(wb.FullName), str(wb.Name)
        except Exception:  # noqa: BLE001 — pasta em estado estranho: ignora
            continue
        if endereco and _mesmo_arquivo(cheio, endereco):
            return wb
        if not endereco and normalizar(nome).startswith(normalizar(NOME_ESPERADO)):
            return wb
    return None


@contextmanager
def _pasta(endereco: str, *, gravar: bool) -> Iterator[tuple[Any, bool]]:
    """
    A pasta de trabalho pelo Excel: a já aberta pela pessoa, se houver (não
    fecha nada dela), ou uma instância própria, invisível e sem macros, que é
    encerrada no fim. Argumentos COM posicionais — por late binding o pywin32
    ignora os nomeados sem avisar (ver `entrega/planilha_contas.py`).
    """
    try:
        import pythoncom
        import win32com.client as com
    except ImportError as exc:  # pragma: no cover
        raise ErroPlanilhaOnline(f"pywin32 não disponível — a planilha online exige o Excel: {exc}") from exc
    from automacao.entrega.planilha_contas import _garantir_morte, _pid_do_excel

    pythoncom.CoInitialize()
    app = wb = None
    nossa = False
    pid = None
    try:
        try:
            existente = com.GetActiveObject("Excel.Application")
            wb = _procurar_aberta(existente, endereco)
            if wb is not None:
                app = existente
                log.info("planilha online: usando a que já está aberta no seu Excel")
        except Exception as exc:  # noqa: BLE001 — sem Excel aberto, segue
            log.debug("nenhum Excel aberto reaproveitável: %s", exc)
            wb = None
        if wb is None:
            if not endereco:
                raise ErroPlanilhaOnline(
                    "o painel ainda não sabe o endereço da planilha online e ela não está "
                    "aberta no seu Excel.")
            app = com.DispatchEx("Excel.Application")
            nossa = True
            app.Visible = False
            app.DisplayAlerts = False
            app.AskToUpdateLinks = False
            try:
                app.AutomationSecurity = 3  # macros desligadas na nossa instância
            except Exception:  # noqa: BLE001
                pass
            pid = _pid_do_excel(app)
            try:
                wb = app.Workbooks.Open(endereco, 0, not gravar)
            except Exception as exc:  # noqa: BLE001
                raise ErroPlanilhaOnline(
                    "o Excel não conseguiu abrir a planilha online. Confira se o endereço é o "
                    "'Copiar caminho' do Excel e se a conta do Office deste computador tem "
                    f"acesso de edição a ela. Detalhe: {_detalhe(exc)}") from exc
        yield wb, not nossa
    finally:
        try:
            if nossa:
                if wb is not None:
                    wb.Close(False)
                if app is not None:
                    app.Quit()
        except Exception:  # noqa: BLE001
            log.exception("falha ao encerrar o Excel da planilha online")
        finally:
            wb = None
            app = None
            gc.collect()
            pythoncom.CoUninitialize()
            if nossa and pid:
                _garantir_morte(pid, Path(_nome_do_arquivo(endereco)))


def _detalhe(exc: Exception) -> str:
    try:
        return str(exc.args[2][2])  # pywintypes.com_error: (hr, msg, (…, fonte, descrição, …))
    except Exception:  # noqa: BLE001
        return str(exc)


def _tabela(wb, conf: dict):
    """(ListObject, cabeçalho) — pela aba e nome configurados, senão pela que tem as colunas."""
    candidatos = []
    for ws in wb.Worksheets:
        for lo in ws.ListObjects:
            candidatos.append((ws, lo))
    preferidos = [(ws, lo) for ws, lo in candidatos
                  if str(ws.Name) == conf["aba"] and str(lo.Name) == conf["tabela"]]
    for ws, lo in preferidos + candidatos:
        cabecalho = [_texto(v) for v in lo.HeaderRowRange.Value[0]]
        if all(c in cabecalho for c in OBRIGATORIAS):
            return lo, cabecalho
    raise ErroPlanilhaOnline(
        f"não achei na planilha a tabela com as colunas {', '.join(OBRIGATORIAS)}. "
        "O desenho dela mudou — nada foi gravado.")


def _ler_tabela(lo, cabecalho: list[str]) -> list[LinhaPlanilha]:
    corpo = lo.DataBodyRange
    if corpo is None:
        return []
    bruto = corpo.Value
    if bruto and not isinstance(bruto[0], (tuple, list)):
        bruto = (bruto,)
    linhas = []
    for numero, valores in enumerate(bruto or (), start=1):
        linhas.append(LinhaPlanilha(numero, _normalizar_linha(dict(zip(cabecalho, valores)))))
    return linhas


def _normalizar_linha(valores: dict[str, Any]) -> dict[str, Any]:
    """
    Data do COM (com fuso) vira date; número inteiro em MÊS/ANO/# vira int.
    Célula com formato de moeda chega do COM como Decimal (VT_CY): vira float,
    senão "381.28" e Decimal("381.28") pareciam valores diferentes e a prévia
    seguinte mandava regravar todas as linhas.
    """
    saida = {}
    for coluna, valor in valores.items():
        if isinstance(valor, Decimal):
            valor = float(valor)
        if isinstance(valor, datetime):
            valor = date(valor.year, valor.month, valor.day)
        elif coluna in (C_NUM, C_MES, C_ANO) and isinstance(valor, float) and valor.is_integer():
            valor = int(valor)
        saida[coluna] = valor
    return saida


def previa(rel: Relatorio) -> tuple[Plano, Leitura]:
    """Lê a planilha online e diz o que mudaria. Não grava nada."""
    conf = configuracao()
    with _pasta(conf["endereco"], gravar=False) as (wb, aberta_por_voce):
        lo, cabecalho = _tabela(wb, conf)
        linhas = _ler_tabela(lo, cabecalho)
        leitura = Leitura(linhas, str(wb.FullName), str(wb.Name), aberta_por_voce, bool(wb.ReadOnly))
    plano = planejar(linhas, rel)
    log.info("planilha online: prévia de %s a %s — %d a mudar, %d novas, %d sem par",
             rel.inicio, rel.fim, len(plano.mudancas), len(plano.novas), len(plano.sem_par))
    return plano, leitura


def _para_celula(coluna: str, valor: Any) -> Any:
    if valor is None:
        return None
    if coluna == C_VENC and isinstance(valor, date):
        # Número de série do Excel, não datetime: o pywin32 converte data sem
        # fuso como hora local, e meia-noite em UTC-3 voltaria um dia. A
        # coluna já tem formato de data — o número aparece como data.
        return (date(valor.year, valor.month, valor.day) - date(1899, 12, 30)).days
    if coluna == C_NF:
        # Apóstrofo: sem ele, "0012345" vira o número 12345.
        return "'" + _texto(valor) if _texto(valor) else None
    return valor


@dataclass
class Gravacao:
    atualizadas: int
    acrescentadas: int
    backup: Path | None
    nome: str


def gravar(rel: Relatorio, assinatura: str, *, amb=None) -> Gravacao:
    """
    Escreve o plano da prévia. Para, sem escrever nada, se a planilha ou o
    painel mudaram desde a prévia (`assinatura` diferente).
    """
    amb = amb or cfg.ambiente()
    if getattr(getattr(amb, "seguranca", None), "simulacao", False):
        # Mesma regra da planilha CONTAS E ACESSOS: em simulação, nada se
        # grava em planilha de fora do painel. A prévia continua valendo.
        raise ErroPlanilhaOnline(
            "o modo simulação está ligado (seguranca.simulacao no settings.yaml): a prévia "
            "funciona, mas nada é gravado na planilha online.")
    conf = configuracao()
    with _pasta(conf["endereco"], gravar=True) as (wb, aberta_por_voce):
        if bool(wb.ReadOnly):
            raise ErroPlanilhaOnline(
                "o Excel abriu a planilha só para leitura (alguém a abriu sem coautoria, ou "
                "a conta deste computador não tem permissão de edição). Nada foi gravado.")
        lo, cabecalho = _tabela(wb, conf)
        linhas = _ler_tabela(lo, cabecalho)
        plano = planejar(linhas, rel)
        if plano.assinatura != assinatura:
            raise ErroPlanilhaOnline(
                "a planilha online ou os valores do painel mudaram desde a prévia. Nada foi "
                "gravado — veja a prévia de novo antes de confirmar.")
        if plano.vazio:
            return Gravacao(0, 0, None, str(wb.Name))

        backup = _backup(wb, amb)
        indice = {c: i + 1 for i, c in enumerate(cabecalho)}
        corpo = lo.DataBodyRange
        for mudanca in plano.mudancas:
            for coluna, (_antes, depois) in mudanca.campos.items():
                if coluna in INTOCAVEIS:  # defesa: o plano nunca propõe estas
                    continue
                corpo.Cells(mudanca.linha.numero, indice[coluna]).Value = _para_celula(coluna, depois)
            log.info("planilha online: linha %s (%s) — %s", mudanca.linha.numero,
                     mudanca.item.chave, ", ".join(mudanca.campos))

        formula_resto = None
        if corpo is not None and corpo.Rows.Count >= 1:
            formula_resto = corpo.Cells(corpo.Rows.Count, indice[C_REST]).Formula
        for nova in plano.novas:
            linha = lo.ListRows.Add()  # no fim da tabela: herda formato e coluna calculada
            celulas = linha.Range
            for coluna, valor in nova.valores.items():
                if coluna in INTOCAVEIS or coluna not in indice:
                    continue
                celulas.Cells(1, indice[coluna]).Value = _para_celula(coluna, valor)
            resto = celulas.Cells(1, indice[C_REST])
            if not str(resto.Formula or "").startswith("=") and formula_resto:
                resto.Formula = formula_resto
            log.info("planilha online: linha nova %s — %s", nova.valores.get(C_NUM), nova.item.observacao)

        wb.Save()
        log.info("planilha online salva: %d linha(s) atualizada(s), %d nova(s); backup em %s",
                 len(plano.mudancas), len(plano.novas), backup)
        return Gravacao(len(plano.mudancas), len(plano.novas), backup, str(wb.Name))


def _backup(wb, amb) -> Path | None:
    """Cópia inteira da planilha como estava, antes de qualquer escrita."""
    try:
        pasta = amb.caminhos.backups / "planilha_online"
        pasta.mkdir(parents=True, exist_ok=True)
        nome = Path(_nome_do_arquivo(str(wb.Name)))
        destino = pasta / f"{nome.stem}_{datetime.now():%Y%m%d-%H%M%S}{nome.suffix or '.xlsm'}"
        wb.SaveCopyAs(str(destino))
        return destino
    except Exception as exc:  # noqa: BLE001
        raise ErroPlanilhaOnline(
            f"não consegui fazer a cópia de segurança antes de gravar ({_detalhe(exc)}). "
            "Nada foi gravado.") from exc


# --------------------------------------------------------------------------- #
# Leitura sem Excel — só para conferência e teste, nunca para gravar
# --------------------------------------------------------------------------- #


def ler_copia_local(caminho: Path, conf: dict | None = None) -> list[LinhaPlanilha]:
    """A tabela de uma CÓPIA local, pelo openpyxl em modo leitura. Nunca salva."""
    import warnings

    from openpyxl import load_workbook

    conf = conf or {"aba": ABA_PADRAO, "tabela": TABELA_PADRAO}
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = load_workbook(caminho, data_only=False)
    try:
        ws = wb[conf["aba"]] if conf["aba"] in wb.sheetnames else wb.worksheets[0]
        ref = dict(ws.tables.items()).get(conf["tabela"])
        if not ref:
            raise ErroPlanilhaOnline(f"tabela {conf['tabela']} não encontrada na cópia")
        celulas = ws[ref]
        cabecalho = [_texto(c.value) for c in celulas[0]]
        return [LinhaPlanilha(i, _normalizar_linha(dict(zip(cabecalho, [c.value for c in linha]))))
                for i, linha in enumerate(celulas[1:], start=1)]
    finally:
        wb.close()
