"""
Cartões, lançamentos não recorrentes e reservas — e as regras de calendário.

Três cadastros pequenos, gravados no mesmo `dados/estado.db` do resto do
painel (em tabelas próprias). Valor é guardado em **centavos inteiros**: com
`REAL`, R$ 0,10 + R$ 0,20 vira 0,30000000000000004 e a soma das parcelas
deixa de bater com o total — que é exatamente a conferência que o financeiro
faz.

Nada aqui apaga linha. Cancelar marca a data e quem cancelou; o lançamento
continua na lista, riscado, e sai da soma. O mesmo vale para reserva e cartão
(cartão é desativado, não removido: lançamento antigo ainda aponta para ele).
"""

from __future__ import annotations

import logging
import sqlite3
from contextlib import contextmanager
from dataclasses import dataclass
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from typing import Any, Iterator

from automacao.nucleo import estado
from automacao.nucleo.modelos import Competencia

log = logging.getLogger("automacao.orcamento.lancamentos")

ESQUEMA = """
CREATE TABLE IF NOT EXISTS cartao (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    apelido         TEXT NOT NULL DEFAULT '',
    -- Só os 4 últimos números. O número inteiro nunca entra aqui.
    final           TEXT NOT NULL DEFAULT '',
    -- Sem uso desde 12/11/2026: a 1ª parcela passou a seguir o vencimento da
    -- autorização, informado pelo financeiro. As colunas ficam porque o banco
    -- já foi criado com elas como NOT NULL, e SQLite não afrouxa restrição
    -- sem recriar a tabela; o código grava 0 e nunca lê.
    dia_fechamento  INTEGER NOT NULL DEFAULT 0,
    dia_vencimento  INTEGER NOT NULL DEFAULT 0,
    ativo           INTEGER NOT NULL DEFAULT 1,
    criado_em       TEXT NOT NULL,
    atualizado_em   TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS reserva (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    descricao       TEXT NOT NULL,
    valor_centavos  INTEGER NOT NULL,
    inicio          TEXT NOT NULL,   -- AAAA-MM do primeiro aporte
    alvo            TEXT NOT NULL,   -- AAAA-MM do último aporte (mês da compra)
    observacao      TEXT NOT NULL DEFAULT '',
    -- Mês do último aporte quando a compra saiu antes do previsto. Os meses
    -- seguintes deixam de aportar; os anteriores não mudam de valor.
    encerrada_em    TEXT,
    criado_por      TEXT NOT NULL DEFAULT '',
    criado_em       TEXT NOT NULL,
    atualizado_em   TEXT NOT NULL,
    cancelado_em    TEXT,
    cancelado_por   TEXT NOT NULL DEFAULT ''
);

CREATE TABLE IF NOT EXISTS lancamento (
    id                   INTEGER PRIMARY KEY AUTOINCREMENT,
    descricao            TEXT NOT NULL,
    beneficiario         TEXT NOT NULL DEFAULT '',
    valor_centavos       INTEGER NOT NULL,
    data_compra          TEXT NOT NULL,
    forma                TEXT NOT NULL,
    parcelas             INTEGER NOT NULL DEFAULT 1,
    cartao_id            INTEGER REFERENCES cartao (id),
    vencimento           TEXT,
    -- Mês da 1ª parcela, calculado AO GRAVAR (mês do vencimento, ou da
    -- compra sem vencimento). Fica guardado de propósito: se a regra mudar de
    -- novo, compra antiga não pode pular de mês sozinha.
    primeira_competencia TEXT NOT NULL,
    reserva_id           INTEGER REFERENCES reserva (id),
    pagante              TEXT NOT NULL DEFAULT '',
    observacao           TEXT NOT NULL DEFAULT '',
    origem               TEXT NOT NULL DEFAULT 'manual',
    criado_por           TEXT NOT NULL DEFAULT '',
    criado_em            TEXT NOT NULL,
    atualizado_em        TEXT NOT NULL,
    cancelado_em         TEXT,
    cancelado_por        TEXT NOT NULL DEFAULT '',
    motivo_cancelamento  TEXT NOT NULL DEFAULT '',
    -- O processo da autorização (documentos → autorização → PDF → publicação
    -- → e-mail). Os três ficam congelados ao iniciar: o mês decide a pasta de
    -- trabalho e a chave do processamento, e o nome do arquivo não pode mudar
    -- depois que a planilha foi gerada com ele.
    processo_competencia TEXT,
    processo_nome        TEXT,
    processo_pasta       TEXT,
    -- Onde a pasta do beneficiário fica no OneDrive, quando não é a pasta
    -- padrão (TI). NULL = a padrão do settings.yaml.
    processo_raiz        TEXT,
    -- F29 e H29 da autorização (NATUREZA 1 / SUB OPERAÇÃO e NATUREZA 2 /
    -- DESCRIÇÃO). Vazio = ainda não escolhida.
    natureza1            TEXT NOT NULL DEFAULT '',
    natureza2            TEXT NOT NULL DEFAULT '',
    -- F26 da autorização (MOTIVO). Vazio = o que o modelo traz.
    motivo               TEXT NOT NULL DEFAULT ''
);

CREATE INDEX IF NOT EXISTS idx_lancamento_primeira ON lancamento (primeira_competencia);
"""

#: Colunas que vieram depois da primeira versão da tabela. `CREATE TABLE IF
#: NOT EXISTS` não mexe em tabela que já existe, então quem criou o banco
#: antes precisa ganhá-las por ALTER TABLE — que só acrescenta, nada apaga.
_COLUNAS_NOVAS = {
    "lancamento": (
        ("processo_competencia", "TEXT"),
        ("processo_nome", "TEXT"),
        ("processo_pasta", "TEXT"),
        # 25/11/2026: o caminho no OneDrive passou a ser editável.
        ("processo_raiz", "TEXT"),
        # 25/11/2026: as naturezas passaram a ser escolhidas no lançamento.
        ("natureza1", "TEXT NOT NULL DEFAULT ''"),
        ("natureza2", "TEXT NOT NULL DEFAULT ''"),
        # 17/12/2026: o MOTIVO (F26) passou a ser escolhido no lançamento.
        ("motivo", "TEXT NOT NULL DEFAULT ''"),
    ),
}

FORMAS: dict[str, str] = {
    "cartao": "Cartão de crédito",
    "boleto": "Boleto",
    "pix": "Pix",
    "transferencia": "Transferência",
}

#: Teto de parcelas. Acima disso é quase certo erro de digitação (120 em vez
#: de 12), e o erro só apareceria dez anos à frente na previsão.
MAXIMO_PARCELAS = 48


class ErroLancamento(ValueError):
    """Dado recusado. A mensagem vai direto para a tela."""


def _agora() -> str:
    return datetime.now().isoformat(timespec="seconds")


@contextmanager
def _conexao() -> Iterator[sqlite3.Connection]:
    # `estado.conexao()` lê `estado.CAMINHO_BANCO` na hora da chamada: é o que
    # permite ao teste apontar para um banco temporário sem tocar no real.
    with estado.conexao() as con:
        con.executescript(ESQUEMA)
        for tabela, colunas in _COLUNAS_NOVAS.items():
            existentes = {l["name"] for l in con.execute(f"PRAGMA table_info({tabela})")}
            for nome, tipo in colunas:
                if nome not in existentes:
                    con.execute(f"ALTER TABLE {tabela} ADD COLUMN {nome} {tipo}")
        yield con


# --------------------------------------------------------------------------- #
# Dinheiro e calendário
# --------------------------------------------------------------------------- #


def centavos(valor: Any) -> int:
    """
    Reais → centavos inteiros, arredondando na 2ª casa.

    Aceita número ou texto no jeito brasileiro ("1.234,56") e no americano
    ("1234.56"). Arredonda meio-para-cima, que é como a calculadora do
    financeiro faz — `round()` do Python arredonda 0,125 para 0,12.
    """
    if valor is None or valor == "":
        raise ErroLancamento("valor em branco")
    if isinstance(valor, str):
        texto = valor.replace("R$", "").strip()
        if "," in texto:
            texto = texto.replace(".", "").replace(",", ".")
        valor = texto
    try:
        decimal = Decimal(str(valor))
    except InvalidOperation:
        raise ErroLancamento(f"valor não reconhecido: {valor!r}") from None
    return int((decimal * 100).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def reais(cents: int) -> float:
    return cents / 100


def dividir(total_centavos: int, partes: int) -> list[int]:
    """
    Divide em `partes` valores de no máximo 2 casas que somam o total exato.

    O centavo que não divide igual vai para a 1ª parcela, como a maioria dos
    cartões faz: R$ 100,00 em 3x = 33,34 + 33,33 + 33,33.
    """
    if partes < 1:
        raise ErroLancamento("número de parcelas precisa ser pelo menos 1")
    base, resto = divmod(total_centavos, partes)
    return [base + resto] + [base] * (partes - 1)


def meses_entre(inicio: Competencia, fim: Competencia) -> list[Competencia]:
    """De `inicio` a `fim`, os dois inclusos. Vazio se `fim` vem antes."""
    meses = []
    atual = inicio
    while str(atual) <= str(fim):
        meses.append(atual)
        atual = atual.proxima()
    return meses


def _data(texto: str | None) -> date | None:
    return date.fromisoformat(texto) if texto else None


def _comp(texto: str | None) -> Competencia | None:
    return Competencia.de_texto(texto) if texto else None


# --------------------------------------------------------------------------- #
# Cartões
# --------------------------------------------------------------------------- #


@dataclass
class Cartao:
    id: int
    apelido: str
    final: str
    ativo: bool = True

    @property
    def rotulo(self) -> str:
        if self.apelido and self.final:
            return f"{self.apelido} (final {self.final})"
        return self.apelido or f"Cartão final {self.final}"

    @classmethod
    def da_linha(cls, l: sqlite3.Row) -> Cartao:
        return cls(l["id"], l["apelido"], l["final"], bool(l["ativo"]))


def salvar_cartao(*, apelido: str, final: str, id_: int | None = None) -> Cartao:
    """
    Cartão é só identificação: apelido e/ou os 4 últimos números.

    O dia de fechamento e o de vencimento saíram do cadastro: quem diz em que
    mês começa a cobrança é o vencimento da autorização, que o financeiro
    informa compra a compra.
    """
    apelido = (apelido or "").strip()
    final = "".join(c for c in (final or "") if c.isdigit())
    if final and len(final) != 4:
        raise ErroLancamento("final do cartão: são os 4 últimos números, nem mais nem menos")
    if not apelido and not final:
        raise ErroLancamento("informe o apelido ou os 4 últimos números do cartão")

    agora = _agora()
    with _conexao() as con:
        if id_ is None:
            # Os dois 0 explícitos: no banco criado antes da mudança essas
            # colunas não têm DEFAULT, e omitir daria "NOT NULL constraint".
            cur = con.execute(
                "INSERT INTO cartao (apelido, final, dia_fechamento, dia_vencimento, "
                "criado_em, atualizado_em) VALUES (?, ?, 0, 0, ?, ?)",
                (apelido, final, agora, agora),
            )
            id_ = int(cur.lastrowid)
        else:
            con.execute(
                "UPDATE cartao SET apelido = ?, final = ?, atualizado_em = ? WHERE id = ?",
                (apelido, final, agora, id_),
            )
    log.info("cartão %s gravado", id_)
    return obter_cartao(id_)  # type: ignore[return-value]


def definir_cartao_ativo(id_: int, ativo: bool) -> None:
    with _conexao() as con:
        con.execute("UPDATE cartao SET ativo = ?, atualizado_em = ? WHERE id = ?",
                    (1 if ativo else 0, _agora(), id_))


def obter_cartao(id_: int) -> Cartao | None:
    with _conexao() as con:
        linha = con.execute("SELECT * FROM cartao WHERE id = ?", (id_,)).fetchone()
    return Cartao.da_linha(linha) if linha else None


def listar_cartoes(incluir_inativos: bool = False) -> list[Cartao]:
    with _conexao() as con:
        linhas = con.execute("SELECT * FROM cartao ORDER BY ativo DESC, apelido, final").fetchall()
    cartoes = [Cartao.da_linha(l) for l in linhas]
    return cartoes if incluir_inativos else [c for c in cartoes if c.ativo]


# --------------------------------------------------------------------------- #
# Reservas
# --------------------------------------------------------------------------- #


@dataclass
class Reserva:
    id: int
    descricao: str
    valor_centavos: int
    inicio: Competencia
    alvo: Competencia
    observacao: str = ""
    encerrada_em: Competencia | None = None
    criado_por: str = ""
    criado_em: str = ""
    cancelado_em: str | None = None
    cancelado_por: str = ""

    @property
    def cancelada(self) -> bool:
        return bool(self.cancelado_em)

    @property
    def valor(self) -> float:
        return reais(self.valor_centavos)

    @property
    def meses(self) -> list[Competencia]:
        return meses_entre(self.inicio, self.alvo)

    def aportes(self) -> dict[Competencia, int]:
        """
        Quanto se separa em cada mês.

        O valor é dividido pelos meses do plano original, mesmo depois de
        encerrada: encerrar antes do alvo só corta os meses seguintes. Se o
        aporte fosse recalculado, a previsão de meses que já passaram mudaria
        de número sem ninguém ter mexido neles.
        """
        if self.cancelada:
            return {}
        meses = self.meses
        valores = dividir(self.valor_centavos, len(meses))
        return {
            m: v for m, v in zip(meses, valores)
            if self.encerrada_em is None or str(m) <= str(self.encerrada_em)
        }

    @property
    def aporte_mensal(self) -> int:
        return dividir(self.valor_centavos, len(self.meses))[-1] if self.meses else 0

    @classmethod
    def da_linha(cls, l: sqlite3.Row) -> Reserva:
        return cls(
            id=l["id"], descricao=l["descricao"], valor_centavos=l["valor_centavos"],
            inicio=Competencia.de_texto(l["inicio"]), alvo=Competencia.de_texto(l["alvo"]),
            observacao=l["observacao"], encerrada_em=_comp(l["encerrada_em"]),
            criado_por=l["criado_por"], criado_em=l["criado_em"],
            cancelado_em=l["cancelado_em"], cancelado_por=l["cancelado_por"],
        )


def salvar_reserva(
    *, descricao: str, valor: Any, inicio: Competencia, alvo: Competencia,
    observacao: str = "", usuario: str = "", id_: int | None = None,
) -> Reserva:
    descricao = (descricao or "").strip()
    if not descricao:
        raise ErroLancamento("dê um nome à reserva (ex.: renovação do parque de notebooks)")
    valor_c = centavos(valor)
    if valor_c <= 0:
        raise ErroLancamento("o valor da reserva precisa ser maior que zero")
    if str(alvo) < str(inicio):
        raise ErroLancamento("o mês da compra não pode vir antes do primeiro aporte")

    agora = _agora()
    with _conexao() as con:
        if id_ is None:
            cur = con.execute(
                "INSERT INTO reserva (descricao, valor_centavos, inicio, alvo, observacao, "
                "criado_por, criado_em, atualizado_em) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                (descricao, valor_c, str(inicio), str(alvo), observacao.strip(),
                 usuario, agora, agora),
            )
            id_ = int(cur.lastrowid)
        else:
            con.execute(
                "UPDATE reserva SET descricao = ?, valor_centavos = ?, inicio = ?, alvo = ?, "
                "observacao = ?, atualizado_em = ? WHERE id = ?",
                (descricao, valor_c, str(inicio), str(alvo), observacao.strip(), agora, id_),
            )
    log.info("reserva %s gravada por %s", id_, usuario or "?")
    return obter_reserva(id_)  # type: ignore[return-value]


def encerrar_reserva(id_: int, ultimo_aporte: Competencia | None) -> None:
    """`None` reabre: os aportes voltam a correr até o mês alvo."""
    with _conexao() as con:
        con.execute("UPDATE reserva SET encerrada_em = ?, atualizado_em = ? WHERE id = ?",
                    (str(ultimo_aporte) if ultimo_aporte else None, _agora(), id_))


def cancelar_reserva(id_: int, usuario: str) -> None:
    with _conexao() as con:
        con.execute(
            "UPDATE reserva SET cancelado_em = ?, cancelado_por = ?, atualizado_em = ? "
            "WHERE id = ? AND cancelado_em IS NULL",
            (_agora(), usuario, _agora(), id_),
        )
    log.info("reserva %s cancelada por %s", id_, usuario or "?")


def reativar_reserva(id_: int) -> None:
    with _conexao() as con:
        con.execute("UPDATE reserva SET cancelado_em = NULL, cancelado_por = '', "
                    "atualizado_em = ? WHERE id = ?", (_agora(), id_))


def obter_reserva(id_: int) -> Reserva | None:
    with _conexao() as con:
        linha = con.execute("SELECT * FROM reserva WHERE id = ?", (id_,)).fetchone()
    return Reserva.da_linha(linha) if linha else None


def listar_reservas(incluir_canceladas: bool = True) -> list[Reserva]:
    with _conexao() as con:
        linhas = con.execute("SELECT * FROM reserva ORDER BY alvo, descricao").fetchall()
    reservas = [Reserva.da_linha(l) for l in linhas]
    return reservas if incluir_canceladas else [r for r in reservas if not r.cancelada]


# --------------------------------------------------------------------------- #
# Lançamentos não recorrentes
# --------------------------------------------------------------------------- #


@dataclass
class Parcela:
    numero: int
    de: int
    competencia: Competencia
    valor_centavos: int

    @property
    def valor(self) -> float:
        return reais(self.valor_centavos)

    @property
    def rotulo(self) -> str:
        return "à vista" if self.de == 1 else f"{self.numero}/{self.de}"


@dataclass
class Lancamento:
    id: int
    descricao: str
    beneficiario: str
    valor_centavos: int
    data_compra: date
    forma: str
    parcelas: int
    primeira_competencia: Competencia
    cartao_id: int | None = None
    vencimento: date | None = None
    reserva_id: int | None = None
    pagante: str = ""
    observacao: str = ""
    origem: str = "manual"
    criado_por: str = ""
    criado_em: str = ""
    atualizado_em: str = ""
    cancelado_em: str | None = None
    cancelado_por: str = ""
    motivo_cancelamento: str = ""
    processo_competencia: Competencia | None = None
    processo_nome: str = ""
    processo_pasta: str = ""
    #: Pasta do OneDrive onde fica a do beneficiário. Vazio = a padrão (TI).
    processo_raiz: str = ""
    #: F29 (NATUREZA 1 / SUB OPERAÇÃO) e H29 (NATUREZA 2 / DESCRIÇÃO).
    natureza1: str = ""
    natureza2: str = ""
    #: F26 (MOTIVO). Vazio = o que o modelo traz ("MATERIAIS").
    motivo: str = ""

    @property
    def cancelado(self) -> bool:
        return bool(self.cancelado_em)

    @property
    def processo_iniciado(self) -> bool:
        return self.processo_competencia is not None

    @property
    def valor(self) -> float:
        return reais(self.valor_centavos)

    @property
    def forma_rotulo(self) -> str:
        return FORMAS.get(self.forma, self.forma)

    def lista_de_parcelas(self) -> list[Parcela]:
        valores = dividir(self.valor_centavos, self.parcelas)
        return [
            Parcela(i + 1, self.parcelas, self.primeira_competencia.somar(i), v)
            for i, v in enumerate(valores)
        ]

    def parcela_em(self, competencia: Competencia) -> Parcela | None:
        indice = (competencia.ano * 12 + competencia.mes) - (
            self.primeira_competencia.ano * 12 + self.primeira_competencia.mes)
        if 0 <= indice < self.parcelas:
            return self.lista_de_parcelas()[indice]
        return None

    @property
    def ultima_competencia(self) -> Competencia:
        return self.primeira_competencia.somar(self.parcelas - 1)

    @classmethod
    def da_linha(cls, l: sqlite3.Row) -> Lancamento:
        return cls(
            id=l["id"], descricao=l["descricao"], beneficiario=l["beneficiario"],
            valor_centavos=l["valor_centavos"], data_compra=date.fromisoformat(l["data_compra"]),
            forma=l["forma"], parcelas=l["parcelas"],
            primeira_competencia=Competencia.de_texto(l["primeira_competencia"]),
            cartao_id=l["cartao_id"], vencimento=_data(l["vencimento"]),
            reserva_id=l["reserva_id"], pagante=l["pagante"], observacao=l["observacao"],
            origem=l["origem"], criado_por=l["criado_por"], criado_em=l["criado_em"],
            atualizado_em=l["atualizado_em"], cancelado_em=l["cancelado_em"],
            cancelado_por=l["cancelado_por"], motivo_cancelamento=l["motivo_cancelamento"],
            processo_competencia=_comp(l["processo_competencia"]),
            processo_nome=l["processo_nome"] or "", processo_pasta=l["processo_pasta"] or "",
            processo_raiz=l["processo_raiz"] or "",
            natureza1=l["natureza1"] or "", natureza2=l["natureza2"] or "",
            motivo=l["motivo"] or "",
        )


def primeira_competencia_de(data_compra: date, vencimento: date | None) -> Competencia:
    """
    Em que mês cai a 1ª parcela: o do vencimento da autorização.

    Vale para toda forma de pagamento, cartão inclusive. Antes o cartão
    seguia o dia de fechamento, mas o financeiro passou a dizer a vigência de
    cada compra pelo vencimento da autorização — e é esse o dado que a
    previsão precisa acompanhar. Sem vencimento, conta o mês da compra.
    """
    return Competencia.de_data(vencimento or data_compra)


def _validar_e_montar(campos: dict[str, Any]) -> dict[str, Any]:
    """Confere tudo e devolve as colunas prontas para gravar."""
    descricao = str(campos.get("descricao") or "").strip()
    if not descricao:
        raise ErroLancamento("descreva a compra (o que foi comprado ou consertado)")

    forma = str(campos.get("forma") or "").strip()
    if forma not in FORMAS:
        raise ErroLancamento(f"forma de pagamento inválida: {forma!r}")

    valor_c = centavos(campos.get("valor"))
    if valor_c <= 0:
        raise ErroLancamento("o valor precisa ser maior que zero")

    try:
        parcelas = int(str(campos.get("parcelas") or "1").strip())
    except ValueError:
        raise ErroLancamento("número de parcelas inválido") from None
    if not 1 <= parcelas <= MAXIMO_PARCELAS:
        raise ErroLancamento(f"parcelas: de 1 a {MAXIMO_PARCELAS}")

    data_compra = campos.get("data_compra")
    if not isinstance(data_compra, date):
        raise ErroLancamento("informe a data da compra")
    vencimento = campos.get("vencimento")
    if vencimento is not None and not isinstance(vencimento, date):
        raise ErroLancamento("vencimento inválido")

    cartao_id = campos.get("cartao_id")
    if forma == "cartao":
        if not cartao_id:
            raise ErroLancamento("compra no cartão: escolha qual cartão")
        if obter_cartao(int(cartao_id)) is None:
            raise ErroLancamento("cartão não encontrado")
    else:
        cartao_id = None

    reserva_id = campos.get("reserva_id") or None
    if reserva_id is not None:
        reserva = obter_reserva(int(reserva_id))
        if reserva is None or reserva.cancelada:
            raise ErroLancamento("reserva não encontrada ou cancelada")
        reserva_id = reserva.id

    primeira = primeira_competencia_de(data_compra, vencimento)
    return {
        "descricao": descricao,
        "beneficiario": str(campos.get("beneficiario") or "").strip(),
        "valor_centavos": valor_c,
        "data_compra": data_compra.isoformat(),
        "forma": forma,
        "parcelas": parcelas,
        "cartao_id": int(cartao_id) if cartao_id else None,
        "vencimento": vencimento.isoformat() if vencimento else None,
        "primeira_competencia": str(primeira),
        "reserva_id": reserva_id,
        "pagante": str(campos.get("pagante") or "").strip(),
        "observacao": str(campos.get("observacao") or "").strip(),
        "natureza1": str(campos.get("natureza1") or "").strip(),
        "natureza2": str(campos.get("natureza2") or "").strip(),
        "motivo": " ".join(str(campos.get("motivo") or "").split()).upper(),
    }


def criar_lancamento(campos: dict[str, Any], usuario: str = "", origem: str = "manual") -> Lancamento:
    colunas = _validar_e_montar(campos)
    agora = _agora()
    colunas.update(origem=origem, criado_por=usuario, criado_em=agora, atualizado_em=agora)
    nomes = ", ".join(colunas)
    marcas = ", ".join("?" for _ in colunas)
    with _conexao() as con:
        cur = con.execute(f"INSERT INTO lancamento ({nomes}) VALUES ({marcas})",
                          tuple(colunas.values()))
        id_ = int(cur.lastrowid)
    log.info("lançamento %s criado por %s: %d parcela(s) a partir de %s",
             id_, usuario or "?", colunas["parcelas"], colunas["primeira_competencia"])
    return obter_lancamento(id_)  # type: ignore[return-value]


def atualizar_lancamento(id_: int, mudancas: dict[str, Any]) -> Lancamento:
    """
    Regrava o lançamento com o que veio em `mudancas` por cima do atual.

    Campo ausente em `mudancas` mantém o valor gravado — formulário parcial
    (coluna tirada da tela, campo desabilitado) não pode zerar nada. Foi assim
    que um POST de teste já zerou o valor estimado de uma conta real.

    O mês da 1ª parcela é recalculado pela regra de hoje (vencimento).
    """
    atual = obter_lancamento(id_)
    if atual is None:
        raise ErroLancamento("lançamento não encontrado")
    campos: dict[str, Any] = {
        "descricao": atual.descricao, "beneficiario": atual.beneficiario,
        "valor": reais(atual.valor_centavos), "data_compra": atual.data_compra,
        "forma": atual.forma, "parcelas": atual.parcelas, "cartao_id": atual.cartao_id,
        "vencimento": atual.vencimento, "reserva_id": atual.reserva_id,
        "pagante": atual.pagante, "observacao": atual.observacao,
        "natureza1": atual.natureza1, "natureza2": atual.natureza2,
        "motivo": atual.motivo,
    }
    campos.update(mudancas)
    colunas = _validar_e_montar(campos)
    colunas["atualizado_em"] = _agora()
    atribuicoes = ", ".join(f"{nome} = ?" for nome in colunas)
    with _conexao() as con:
        con.execute(f"UPDATE lancamento SET {atribuicoes} WHERE id = ?",
                    (*colunas.values(), id_))
    log.info("lançamento %s atualizado", id_)
    return obter_lancamento(id_)  # type: ignore[return-value]


def gravar_processo(id_: int, *, competencia: Competencia, nome: str, pasta: str,
                    raiz: str | None = None) -> None:
    """
    Congela mês, nome do arquivo, pasta e caminho no OneDrive do processo.

    `raiz` vazia ou `None` = a pasta padrão das compras (TI), que segue o
    settings.yaml se um dia ele mudar.
    """
    with _conexao() as con:
        con.execute(
            "UPDATE lancamento SET processo_competencia = ?, processo_nome = ?, "
            "processo_pasta = ?, processo_raiz = ?, atualizado_em = ? WHERE id = ?",
            (str(competencia), nome, pasta, raiz or None, _agora(), id_),
        )
    log.info("lançamento %s: processo em %s como %r%s", id_, competencia, nome,
             f" em {raiz}" if raiz else "")


def gravar_natureza(id_: int, natureza1: str, natureza2: str) -> None:
    """
    As naturezas escolhidas na etapa 3 da compra voltam para o lançamento.

    O lançamento é a fonte do relatório; sem isto, trocar a natureza ao gerar
    a autorização deixaria a tela do lançamento e o relatório com a antiga.
    """
    with _conexao() as con:
        con.execute(
            "UPDATE lancamento SET natureza1 = ?, natureza2 = ?, atualizado_em = ? WHERE id = ?",
            (natureza1.strip(), natureza2.strip(), _agora(), id_),
        )
    log.info("lançamento %s: natureza %s / %s", id_, natureza1, natureza2)


def raizes_personalizadas() -> set[str]:
    """Os caminhos de OneDrive escolhidos à mão — a trava de exclusão os protege."""
    with _conexao() as con:
        linhas = con.execute(
            "SELECT DISTINCT processo_raiz FROM lancamento "
            "WHERE processo_raiz IS NOT NULL AND processo_raiz != ''").fetchall()
    return {l["processo_raiz"] for l in linhas}


def cancelar_lancamento(id_: int, usuario: str, motivo: str = "") -> None:
    with _conexao() as con:
        con.execute(
            "UPDATE lancamento SET cancelado_em = ?, cancelado_por = ?, "
            "motivo_cancelamento = ?, atualizado_em = ? WHERE id = ? AND cancelado_em IS NULL",
            (_agora(), usuario, (motivo or "").strip(), _agora(), id_),
        )
    log.info("lançamento %s cancelado por %s", id_, usuario or "?")


def reativar_lancamento(id_: int) -> None:
    with _conexao() as con:
        con.execute(
            "UPDATE lancamento SET cancelado_em = NULL, cancelado_por = '', "
            "motivo_cancelamento = '', atualizado_em = ? WHERE id = ?", (_agora(), id_))
    log.info("lançamento %s reativado", id_)


def obter_lancamento(id_: int) -> Lancamento | None:
    with _conexao() as con:
        linha = con.execute("SELECT * FROM lancamento WHERE id = ?", (id_,)).fetchone()
    return Lancamento.da_linha(linha) if linha else None


def listar_lancamentos(incluir_cancelados: bool = True) -> list[Lancamento]:
    with _conexao() as con:
        linhas = con.execute(
            "SELECT * FROM lancamento ORDER BY data_compra DESC, id DESC").fetchall()
    lista = [Lancamento.da_linha(l) for l in linhas]
    return lista if incluir_cancelados else [l for l in lista if not l.cancelado]


def lancamentos_com_parcela_em(competencia: Competencia) -> list[tuple[Lancamento, Parcela]]:
    """Os lançamentos ativos que têm parcela caindo neste mês."""
    saida = []
    for lanc in listar_lancamentos(incluir_cancelados=False):
        parcela = lanc.parcela_em(competencia)
        if parcela is not None:
            saida.append((lanc, parcela))
    return saida
