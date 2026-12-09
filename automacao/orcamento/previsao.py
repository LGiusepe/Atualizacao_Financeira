"""
A grade da previsão: quanto a T.I. vai precisar em cada mês, e de onde vem cada real.

Três parcelas por mês:

* **recorrentes** — as contas do registro de fornecedores. Valor real quando
  a fatura já foi lida; senão o mesmo palpite da tela inicial (último pago,
  depois o cadastro), marcado como previsto;
* **não recorrentes** — as parcelas de lançamentos que caem no mês;
* **reservas** — os aportes mensais para compra planejada.

A regra que evita contar duas vezes: compra ligada a uma reserva é paga com o
que a reserva juntou. Ela aparece na lista do mês (para se ver que saiu), mas
só soma no total a parte que **passa** do saldo reservado — o resto já tinha
entrado no orçamento, mês a mês, como aporte.
"""

from __future__ import annotations

from dataclasses import dataclass, field

from automacao.nucleo import estado
from automacao.nucleo.config import contas
from automacao.nucleo.modelos import Competencia
from automacao.orcamento.lancamentos import (
    Lancamento,
    Parcela,
    Reserva,
    centavos,
    listar_lancamentos,
    listar_reservas,
    meses_entre,
)


@dataclass
class ItemRecorrente:
    conta: object
    valor_centavos: int | None
    #: "pago" (as etapas fecharam), "lido" (valor da fatura), "previsto"
    #: (palpite: último pago ou cadastro).
    situacao: str
    #: De que mês veio o palpite; `None` = do cadastro ou da própria fatura.
    origem: Competencia | None = None
    #: O estado do mês, quando já existe (vencimento lido, nº da nota, data
    #: do envio). O relatório precisa dele; a tela da previsão, não.
    processamento: object | None = None


@dataclass
class ItemNaoRecorrente:
    lancamento: Lancamento
    parcela: Parcela
    #: Quanto desta parcela a reserva ligada cobriu. O resto soma no mês.
    coberto_centavos: int = 0

    @property
    def excedente_centavos(self) -> int:
        return self.parcela.valor_centavos - self.coberto_centavos


@dataclass
class ItemReserva:
    reserva: Reserva
    aporte_centavos: int
    saldo_centavos: int


@dataclass
class MesPrevisto:
    competencia: Competencia
    recorrentes: list[ItemRecorrente] = field(default_factory=list)
    nao_recorrentes: list[ItemNaoRecorrente] = field(default_factory=list)
    reservas: list[ItemReserva] = field(default_factory=list)

    @property
    def total_recorrentes(self) -> int:
        return sum(i.valor_centavos or 0 for i in self.recorrentes)

    @property
    def recorrentes_previstos(self) -> int:
        """A parte dos recorrentes que é palpite — a tela avisa o tamanho dela."""
        return sum(i.valor_centavos or 0 for i in self.recorrentes if i.situacao == "previsto")

    @property
    def recorrentes_sem_valor(self) -> int:
        return sum(1 for i in self.recorrentes if i.valor_centavos is None)

    @property
    def total_nao_recorrentes(self) -> int:
        return sum(i.parcela.valor_centavos for i in self.nao_recorrentes)

    @property
    def coberto_por_reserva(self) -> int:
        return sum(i.coberto_centavos for i in self.nao_recorrentes)

    @property
    def total_aportes(self) -> int:
        return sum(i.aporte_centavos for i in self.reservas)

    @property
    def total(self) -> int:
        return (self.total_recorrentes + self.total_nao_recorrentes
                - self.coberto_por_reserva + self.total_aportes)


def _contas_do_mes(competencia: Competencia, registro) -> list:
    # Mesma regra da tela inicial: mês configurado no painel manda; mês nunca
    # configurado (todo mês futuro) herda o do último mês configurado antes
    # dele, e só sem nenhum vale o `ativo` do registro.
    escolhidas, _ = estado.contas_herdadas(competencia)
    if escolhidas is None:
        return [c for c in registro if c.ativo]
    return [c for c in registro if c.id in escolhidas]


def _recorrentes(competencia: Competencia, registro, hoje: Competencia) -> list[ItemRecorrente]:
    # Mês futuro não tem processamento; só abre o banco conta a conta quando
    # pode haver o que ler.
    procs = estado.carregar_competencia(competencia) if str(competencia) <= str(hoje) else {}
    historico = estado.valores_anteriores(competencia)
    itens = []
    for conta in _contas_do_mes(competencia, registro):
        proc = procs.get(conta.id)
        if proc is not None and proc.valor is not None:
            situacao = "pago" if proc.concluido else "lido"
            itens.append(ItemRecorrente(conta, centavos(proc.valor), situacao,
                                        processamento=proc))
            continue
        anterior = historico.get(conta.id)
        if anterior is not None:
            itens.append(ItemRecorrente(conta, centavos(anterior[0]), "previsto", anterior[1],
                                        processamento=proc))
        elif conta.valor_estimado is not None:
            itens.append(ItemRecorrente(conta, centavos(conta.valor_estimado), "previsto",
                                        processamento=proc))
        else:
            itens.append(ItemRecorrente(conta, None, "previsto", processamento=proc))
    # Maior primeiro; conta sem valor nenhum vai para o fim. Ordenar no Jinja
    # quebrava: comparar número com None dá TypeError e derruba a tela.
    itens.sort(key=lambda i: (i.valor_centavos is None, -(i.valor_centavos or 0)))
    return itens


def _cobertura(
    reservas: list[Reserva], lancamentos: list[Lancamento], ate: Competencia,
) -> tuple[dict[tuple[int, str], int], dict[int, dict[str, int]]]:
    """
    Corre cada reserva mês a mês: entra o aporte, saem as parcelas ligadas.

    Devolve quanto de cada parcela foi coberto, por (lançamento, mês), e o
    saldo de cada reserva no fim de cada mês. Começa no primeiro aporte (ou na
    primeira parcela, se a compra saiu antes): uma janela que começasse no
    mês da tela perderia o que se juntou antes dele.
    """
    coberto: dict[tuple[int, str], int] = {}
    saldos: dict[int, dict[str, int]] = {}
    for reserva in reservas:
        if reserva.cancelada:
            continue
        aportes = {str(m): v for m, v in reserva.aportes().items()}
        ligadas: dict[str, list[tuple[int, int]]] = {}
        for lanc in lancamentos:
            if lanc.reserva_id != reserva.id or lanc.cancelado:
                continue
            for p in lanc.lista_de_parcelas():
                ligadas.setdefault(str(p.competencia), []).append((lanc.id, p.valor_centavos))
        meses = sorted(set(aportes) | set(ligadas))
        if not meses:
            continue
        fim = max(meses[-1], str(ate))
        saldo = 0
        saldos[reserva.id] = {}
        for m in meses_entre(Competencia.de_texto(meses[0]), Competencia.de_texto(fim)):
            chave = str(m)
            saldo += aportes.get(chave, 0)
            for lanc_id, valor in ligadas.get(chave, []):
                usado = min(valor, saldo)
                saldo -= usado
                coberto[(lanc_id, chave)] = usado
            saldos[reserva.id][chave] = saldo
    return coberto, saldos


def montar(inicio: Competencia, quantos: int = 12) -> list[MesPrevisto]:
    """A previsão de `quantos` meses a partir de `inicio`."""
    registro = contas()
    hoje = Competencia.atual()
    meses = [inicio.somar(i) for i in range(quantos)]
    lancamentos = listar_lancamentos(incluir_cancelados=False)
    reservas = listar_reservas(incluir_canceladas=False)
    coberto, saldos = _cobertura(reservas, lancamentos, meses[-1])

    grade = []
    for m in meses:
        mes = MesPrevisto(m, recorrentes=_recorrentes(m, registro, hoje))
        for lanc in lancamentos:
            parcela = lanc.parcela_em(m)
            if parcela is not None:
                mes.nao_recorrentes.append(
                    ItemNaoRecorrente(lanc, parcela, coberto.get((lanc.id, str(m)), 0)))
        for reserva in reservas:
            aporte = reserva.aportes().get(m, 0)
            saldo = saldos.get(reserva.id, {}).get(str(m))
            if aporte or saldo:
                mes.reservas.append(ItemReserva(reserva, aporte, saldo or 0))
        mes.nao_recorrentes.sort(key=lambda i: (i.lancamento.data_compra, i.lancamento.id))
        grade.append(mes)
    return grade


def saldo_atual_das_reservas(ate: Competencia) -> dict[int, int]:
    """Quanto cada reserva tem juntado no fim de `ate` — para a tela de reservas."""
    reservas = listar_reservas(incluir_canceladas=False)
    _, saldos = _cobertura(reservas, listar_lancamentos(incluir_cancelados=False), ate)
    resultado = {}
    for reserva in reservas:
        por_mes = saldos.get(reserva.id, {})
        anteriores = [m for m in por_mes if m <= str(ate)]
        resultado[reserva.id] = por_mes[max(anteriores)] if anteriores else 0
    return resultado
