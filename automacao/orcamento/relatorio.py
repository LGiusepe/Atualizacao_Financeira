"""
O relatório da previsão orçamentária: a mesma conta da tela Previsão, em
forma de tabela, uma linha por pagamento — e a planilha Excel que vai para o
financeiro.

O desenho da tabela segue a planilha que o financeiro já usava ("Previsão
Orçamentária - TI", aba Base): as mesmas colunas, na mesma ordem, mais
**PARCELA** logo depois de VALOR (pedido de 25/11/2026). Numa compra de
R$ 1.000,00 em 10x, cada mês mostra VALOR 100,00 e PARCELA 1/10, 2/10…; a
conta recorrente mostra MENSAL, e o aporte de reserva, o número do aporte.

De onde vem cada coluna — nada aqui é digitado à parte:

* recorrente: o registro (`autorizacao.beneficiario`, `centro_custo`,
  `natureza`, `regional`, `cooperativa`) e o processamento do mês
  (vencimento lido, nº da nota, valor, a natureza escolhida na etapa 3).
  Sem fatura lida, o valor e o vencimento são os mesmos palpites da tela
  inicial, e a observação diz isso;
* não recorrente: o lançamento e a parcela, com a natureza escolhida nele;
  regional e cooperativa só quando a autorização já foi gerada (lidas dela);
* reserva: o aporte do mês.

A observação segue a nomenclatura da planilha online (pedido de 07/12/2026):
"<situação> | <nome do processo>", como "Recorrente sem autorização (valor
estimado) | Operadora Filial Centro (base out/2026)" ou "Autorização emitida |
Operadora Filial Centro". O que vem depois do " | " (`Linha.chave`) é o que
`planilha_online` usa para achar a linha de novo no mês seguinte.

A planilha é montada em memória e devolvida em bytes: nada é gravado em
disco, nem na bancada nem no OneDrive.
"""

from __future__ import annotations

import io
import logging
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

from automacao.nucleo import estado
from automacao.nucleo.modelos import Competencia
from automacao.orcamento import previsao
from automacao.orcamento.lancamentos import listar_reservas, meses_entre

log = logging.getLogger("automacao.orcamento.relatorio")

#: Os três tipos de linha, na ordem em que aparecem dentro do mesmo dia.
TIPOS: dict[str, str] = {
    "recorrente": "Recorrente",
    "nao_recorrente": "Não recorrente",
    "reserva": "Reserva",
}

#: Teto de meses num relatório. Acima disso a previsão vira chute: conta
#: recorrente repete o último valor pago por dois anos.
MAXIMO_MESES = 24

#: (cabeçalho, largura, alinhamento). Larguras e alinhamentos copiados da
#: planilha de referência, para quem já usa a dela não estranhar esta.
COLUNAS: tuple[tuple[str, float, str | None], ...] = (
    ("#", 6.7, "center"),
    ("DATA VENCIMENTO", 18.5, "center"),
    ("FORNECEDOR/BENEFICIÁRIO", 52.0, None),
    ("NATUREZA1/SUBOPERAÇÃO", 28.0, None),
    ("NATUREZA2/DESCRIÇÃO", 30.0, None),
    ("NF", 16.0, None),
    ("VALOR", 15.0, None),
    ("PARCELA", 10.5, "center"),
    ("VALOR RECEB.", 15.9, None),
    ("VALOR REST.", 15.0, None),
    ("MÊS", 7.5, "center"),
    ("ANO", 8.0, "center"),
    ("REGIONAL", 13.0, "center"),
    ("COOPERATIVA", 15.0, "center"),
    ("OBSERVAÇÃO", 80.0, None),
    ("TIPO", 16.0, "center"),
)

FORMATO_REAIS = '"R$"\\ #,##0.00'
FORMATO_DATA = "dd/mm/yyyy"
LINHA_CABECALHO = 7


@dataclass
class Linha:
    tipo: str
    competencia: Competencia
    vencimento: date | None
    fornecedor: str
    natureza1: str
    natureza2: str
    nf: str
    valor_centavos: int | None
    parcela: str
    regional: str
    cooperativa: str
    observacao: str
    #: Valor que ainda é palpite (sem fatura lida). A tela mostra apagado.
    previsto: bool = False
    #: Parte da parcela paga com o saldo de uma reserva — já entrou na
    #: previsão como aporte, mês a mês.
    coberto_centavos: int = 0
    #: Aonde o clique leva na tela (a conta do mês, o lançamento, a reserva).
    endereco: str = ""
    #: O que identifica a linha na planilha online, depois do " | " da
    #: observação: o nome do processo (conta fixa) ou a descrição (compra,
    #: reserva). É por ele que a atualização acha a linha no mês seguinte.
    chave: str = ""


#: O fornecedor de reserva e de compra sem beneficiário, com a grafia que a
#: planilha online já usava (nomenclatura dela, pedido de 07/12/2026).
FORNECEDOR_A_DEFINIR = "FORNECEDOR A DEFINIR (COTAÇÃO)"

#: Começos da observação, os mesmos da planilha online. Quem lê a planilha
#: filtra por eles; a atualização usa o que vem depois do " | ".
PREFIXO_EMITIDA = "Autorização emitida"
PREFIXO_ESTIMADO = "Recorrente sem autorização (valor estimado)"
PREFIXO_FATURA = "Recorrente sem autorização (valor da fatura)"
PREFIXO_SEM_VALOR = "Recorrente sem autorização (sem valor estimado)"
PREFIXO_AVULSA = "Não recorrente sem autorização"
PREFIXO_RESERVA = "Aquisição planejada"

_MESES_CURTOS = ("jan", "fev", "mar", "abr", "mai", "jun",
                 "jul", "ago", "set", "out", "nov", "dez")


def mes_curto(c: Competencia) -> str:
    """outubro de 2026 → "out/2026", como no exemplo do pedido."""
    return f"{_MESES_CURTOS[c.mes - 1]}/{c.ano}"


def nome_do_processo(conta) -> str:
    """
    O nome da conta como a observação mostra: "Operadora — Filial Centro" →
    "Operadora Filial Centro" (o exemplo do pedido de 07/12/2026). É o nome de
    tela da conta, só sem os travessões entre pasta e sub-unidade.
    """
    return re.sub(r"\s+[–—-]\s+", " ", conta.rotulo or "").strip()


@dataclass
class Relatorio:
    inicio: Competencia
    fim: Competencia
    tipos: tuple[str, ...]
    linhas: list[Linha] = field(default_factory=list)

    @property
    def meses(self) -> list[Competencia]:
        return meses_entre(self.inicio, self.fim)

    @property
    def desconta_reserva(self) -> bool:
        """
        Compra paga com reserva só sai da soma quando os aportes estão nela.

        Com as reservas fora do relatório, a compra conta inteira — é o que
        de fato sai do caixa naquele mês. Com elas dentro, a parte coberta
        já foi contada como aporte nos meses anteriores e sairia duas vezes.
        """
        return "reserva" in self.tipos

    def resumo(self) -> list[dict]:
        """Um total por mês, por tipo — a aba Resumo e o rodapé da tela."""
        saida = []
        for m in self.meses:
            do_mes = [l for l in self.linhas if l.competencia == m]
            por_tipo = {t: sum(l.valor_centavos or 0 for l in do_mes if l.tipo == t)
                        for t in self.tipos}
            coberto = sum(l.coberto_centavos for l in do_mes) if self.desconta_reserva else 0
            soma = sum(por_tipo.values())
            saida.append({
                "competencia": m,
                "por_tipo": por_tipo,
                "soma": soma,
                "coberto": coberto,
                "total": soma - coberto,
                "linhas": len(do_mes),
                "sem_valor": sum(1 for l in do_mes if l.valor_centavos is None),
                "previsto": sum(l.valor_centavos or 0 for l in do_mes if l.previsto),
            })
        return saida

    @property
    def total(self) -> int:
        return sum(m["total"] for m in self.resumo())

    def quadros(self) -> list[dict]:
        """
        Os quadros do alto da tela — total do período e um por tipo — com
        rótulo, centavos e a nota de baixo, na mesma regra da tela
        (relatorio.html). A planilha repete os mesmos (pedido de 26/11/2026);
        o teste confere que tela e planilha dizem os mesmos números.
        """
        resumo = self.resumo()
        pagamentos, meses = len(self.linhas), len(resumo)
        previsto = sum(m["previsto"] for m in resumo)
        coberto = sum(m["coberto"] for m in resumo)
        saida = [{
            "rotulo": "Total no período",
            "centavos": sum(m["total"] for m in resumo),
            "nota": (f"{pagamentos} pagamento{'s' if pagamentos != 1 else ''} em "
                     f"{meses} {'mês' if meses == 1 else 'meses'}"),
        }]
        for tipo in self.tipos:
            nota = ""
            if tipo == "recorrente" and previsto:
                nota = f"{_moeda(previsto)} ainda é previsto"
            elif tipo == "nao_recorrente" and coberto:
                nota = f"{_moeda(coberto)} pagos com reserva, fora do total"
            saida.append({
                "rotulo": f"{TIPOS[tipo]}s",
                "centavos": sum(m["por_tipo"][tipo] for m in resumo),
                "nota": nota,
            })
        return saida


# --------------------------------------------------------------------------- #
# Montagem das linhas
# --------------------------------------------------------------------------- #


def _moeda(cents: int) -> str:
    texto = f"{cents / 100:,.2f}"
    return "R$ " + texto.replace(",", "·").replace(".", ",").replace("·", ".")


def _sem_travessao(texto: str) -> str:
    """O rótulo das contas usa "–" entre pasta e sub-unidade; na planilha, hífen."""
    return (texto or "").replace(" – ", " - ").replace(" — ", " - ").strip()


def _de_recorrente(m: Competencia, item: previsao.ItemRecorrente,
                   escolhidas: dict[str, tuple] | None = None) -> Linha:
    conta = item.conta
    proc = item.processamento
    dados = conta.autorizacao
    escolha_n1, escolha_n2 = (escolhidas or {}).get(conta.id, (None, None))

    vencimento = getattr(proc, "vencimento", None)
    if vencimento is None and conta.vencimento_dia:
        vencimento = m.dia_vencimento(conta.vencimento_dia)

    # Mesma ordem de quem preenche a autorização: o que foi escolhido no mês,
    # depois o registro. O rótulo da conta é o último recurso — melhor um
    # nome de tela do que a célula vazia.
    fornecedor = (getattr(proc, "beneficiario", None) or dados.beneficiario
                  or _sem_travessao(conta.rotulo))

    # Observação no formato da planilha online (pedido de 07/12/2026):
    # "Recorrente sem autorização (valor estimado) | Operadora Filial Centro
    # (base out/2026)". A base é o mês pago de onde saiu o palpite; sem mês
    # pago, o valor aproximado do cadastro.
    nome = nome_do_processo(conta)
    concluido = bool(proc is not None and proc.concluido)
    if concluido:
        observacao = f"{PREFIXO_EMITIDA} | {nome}"
    elif item.situacao == "lido":
        observacao = f"{PREFIXO_FATURA} | {nome}"
    elif item.valor_centavos is None:
        observacao = f"{PREFIXO_SEM_VALOR} | {nome}"
    elif item.origem is not None:
        observacao = f"{PREFIXO_ESTIMADO} | {nome} (base {mes_curto(item.origem)})"
    else:
        observacao = f"{PREFIXO_ESTIMADO} | {nome} (base cadastro)"

    return Linha(
        tipo="recorrente",
        competencia=m,
        vencimento=vencimento,
        fornecedor=fornecedor,
        # A escolhida na etapa 3 deste mês, senão a da conta.
        natureza1=(getattr(proc, "centro_custo", None) or escolha_n1
                   or dados.centro_custo or ""),
        natureza2=(getattr(proc, "natureza", None) or escolha_n2
                   or dados.natureza or ""),
        nf=str(getattr(proc, "numero_documento", None) or ""),
        valor_centavos=item.valor_centavos,
        parcela="MENSAL",
        regional=dados.regional or "",
        cooperativa=dados.cooperativa or "",
        observacao=observacao,
        previsto=item.situacao == "previsto",
        endereco=f"/conta/{conta.id}?competencia={m}",
        chave=nome,
    )


#: (caminho, data de modificação) → campos lidos. A tela e a planilha pedem
#: a mesma autorização várias vezes seguidas; abrir o xlsx a cada pedido
#: custaria um segundo por compra.
_CACHE_AUTORIZACAO: dict[tuple[str, float], dict] = {}


def _campos_da_autorizacao(caminho: Path | None, aba: str) -> dict:
    """
    Natureza, centro de custo, regional e cooperativa da autorização gerada.

    Só leitura, com `data_only=True` (o valor em cache das células) e sem
    salvar — o modo que não destrói as fórmulas é justamente o de não gravar.
    Arquivo ausente, aberto de um jeito que não deixa ler ou de layout
    estranho dá campos em branco: o relatório não pode cair por isso.
    """
    if caminho is None:
        return {}
    try:
        chave = (str(caminho), caminho.stat().st_mtime)
    except OSError:
        return {}
    if chave in _CACHE_AUTORIZACAO:
        return _CACHE_AUTORIZACAO[chave]
    campos: dict = {}
    try:
        from openpyxl import load_workbook

        wb = load_workbook(caminho, data_only=True, read_only=True)
        try:
            ws = wb[aba] if aba in wb.sheetnames else wb.worksheets[0]
            for nome, celula in (("natureza", "H29"), ("centro_custo", "F29"),
                                 ("regional", "J26"), ("cooperativa", "J29")):
                valor = ws[celula].value
                if valor not in (None, "") and not str(valor).startswith("#"):
                    campos[nome] = str(valor).strip()
        finally:
            wb.close()
    except Exception as exc:  # noqa: BLE001 — relatório não cai por uma planilha
        log.warning("não li a autorização %s para o relatório: %s", caminho.name, exc)
    _CACHE_AUTORIZACAO[chave] = campos
    return campos


def _de_nao_recorrente(m: Competencia, item: previsao.ItemNaoRecorrente,
                       reservas: dict[int, str]) -> Linha:
    # Import local: `processo` registra o provedor de contas `nr-` ao ser
    # importado, e quem só monta a previsão não precisa disso.
    from automacao.orcamento import processo

    lanc, parcela = item.lancamento, item.parcela
    vencimento = m.dia_vencimento(lanc.vencimento.day) if lanc.vencimento else None

    proc = None
    campos: dict = {}
    if lanc.processo_iniciado:
        try:
            proc = processo.processamento_de(lanc)
            conta = processo.conta_de(lanc)
            # A planilha da bancada some na limpeza depois que a conta fecha;
            # aí vale a publicada no OneDrive — só leitura, nunca gravada.
            xlsx = proc.xlsx if proc.xlsx and Path(proc.xlsx).is_file() else None
            if xlsx is None:
                from automacao.nucleo.config import ambiente

                publicada = (ambiente().destino_onedrive(conta, lanc.processo_competencia)
                             / f"{lanc.processo_nome}.xlsx")
                xlsx = publicada if publicada.is_file() else None
            campos = _campos_da_autorizacao(xlsx, conta.aba_autorizacao)
        except Exception as exc:  # noqa: BLE001
            log.warning("lançamento %s: não li o processo para o relatório: %s", lanc.id, exc)

    # No formato da planilha online: "Autorização emitida | <descrição>" ou
    # "Não recorrente sem autorização | <descrição>", com a parcela e a parte
    # paga com reserva entre parênteses no fim.
    prefixo = PREFIXO_EMITIDA if proc is not None and proc.concluido else PREFIXO_AVULSA
    detalhes = []
    if parcela.de > 1:
        detalhes.append(f"parcela {parcela.numero}/{parcela.de}")
    if item.coberto_centavos:
        nome = reservas.get(lanc.reserva_id or 0, "reserva")
        detalhes.append(f"{_moeda(item.coberto_centavos)} da reserva {nome}")
    descricao = (lanc.descricao or "").strip()
    observacao = f"{prefixo} | {descricao}" + (f" ({'; '.join(detalhes)})" if detalhes else "")

    return Linha(
        tipo="nao_recorrente",
        competencia=m,
        vencimento=vencimento,
        fornecedor=lanc.beneficiario or FORNECEDOR_A_DEFINIR,
        # Escolhida na etapa 3 ou no lançamento (as duas andam juntas); a
        # célula da planilha só para compra antiga, de antes da escolha.
        natureza1=(getattr(proc, "centro_custo", None) or lanc.natureza1
                   or campos.get("centro_custo", "")),
        natureza2=(getattr(proc, "natureza", None) or lanc.natureza2
                   or campos.get("natureza", "")),
        nf=str(getattr(proc, "numero_documento", None) or ""),
        valor_centavos=parcela.valor_centavos,
        parcela=f"{parcela.numero}/{parcela.de}",
        regional=campos.get("regional", ""),
        cooperativa=campos.get("cooperativa", ""),
        observacao=observacao,
        coberto_centavos=item.coberto_centavos,
        endereco=f"/lancamentos/{lanc.id}?competencia={m}",
        chave=descricao,
    )


def _de_reserva(m: Competencia, item: previsao.ItemReserva) -> Linha:
    reserva = item.reserva
    meses = reserva.meses
    numero = meses.index(m) + 1 if m in meses else 0
    # "Aquisição planejada | <descrição>" é como a planilha online já chamava
    # compra futura; o aporte e o mês da compra vão entre parênteses.
    descricao = (reserva.descricao or "").strip()
    detalhes = [f"aporte {numero}/{len(meses)}"] if numero else []
    detalhes.append(f"compra em {mes_curto(reserva.alvo)}")
    observacao = f"{PREFIXO_RESERVA} | {descricao} ({', '.join(detalhes)})"
    return Linha(
        tipo="reserva",
        competencia=m,
        vencimento=None,
        fornecedor=FORNECEDOR_A_DEFINIR,
        natureza1="",
        natureza2="",
        nf="",
        valor_centavos=item.aporte_centavos,
        parcela=f"{numero}/{len(meses)}" if numero else "",
        regional="",
        cooperativa="",
        observacao=observacao,
        endereco=f"/lancamentos/reservas?competencia={m}",
        chave=descricao,
    )


def montar(inicio: Competencia, fim: Competencia,
           tipos: tuple[str, ...] | list[str] | None = None) -> Relatorio:
    """As linhas de `inicio` a `fim` (inclusive), dos tipos pedidos."""
    if fim < inicio:
        inicio, fim = fim, inicio
    quantos = len(meses_entre(inicio, fim))
    if quantos > MAXIMO_MESES:
        fim = inicio.somar(MAXIMO_MESES - 1)
        quantos = MAXIMO_MESES
    tipos = tuple(t for t in TIPOS if t in (tipos or TIPOS))

    rel = Relatorio(inicio, fim, tipos)
    grade = previsao.montar(inicio, quantos)
    nomes_reservas = {r.id: r.descricao for r in listar_reservas()}
    ordem = {t: i for i, t in enumerate(TIPOS)}

    for mes in grade:
        do_mes: list[Linha] = []
        if "recorrente" in tipos:
            escolhidas = estado.naturezas_do_mes(mes.competencia)
            do_mes += [_de_recorrente(mes.competencia, i, escolhidas) for i in mes.recorrentes]
        if "nao_recorrente" in tipos:
            do_mes += [_de_nao_recorrente(mes.competencia, i, nomes_reservas)
                       for i in mes.nao_recorrentes]
        if "reserva" in tipos:
            do_mes += [_de_reserva(mes.competencia, i) for i in mes.reservas
                       if i.aporte_centavos]
        # Pela data, como a planilha de referência. Sem data (aporte de
        # reserva, compra sem vencimento) vai para o fim do mês.
        do_mes.sort(key=lambda l: (l.vencimento is None, l.vencimento or date.max,
                                   ordem[l.tipo], l.fornecedor.casefold()))
        rel.linhas += do_mes
    return rel


# --------------------------------------------------------------------------- #
# A planilha
# --------------------------------------------------------------------------- #


def nome_do_arquivo(rel: Relatorio) -> str:
    periodo = str(rel.inicio) if rel.inicio == rel.fim else f"{rel.inicio} a {rel.fim}"
    return f"Previsão Orçamentária - TI - {periodo}.xlsx"


def planilha(rel: Relatorio, *, logo: Path | None = None,
             gerado_em: datetime | None = None) -> bytes:
    """
    O .xlsx do relatório, em bytes.

    Duas abas: **Base**, a tabela (uma Tabela do Excel, com filtro em cada
    cabeçalho, como a de referência) com os quadros da tela no alto, e
    **Resumo**, um total por mês e por tipo. As segmentações de dados (MÊS, ANO, NATUREZA1) da planilha de
    referência o openpyxl não sabe criar; o filtro da tabela faz o mesmo
    papel, e a segmentação se insere no Excel em dois cliques.
    """
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.table import Table, TableStyleInfo

    gerado_em = gerado_em or datetime.now()
    wb = Workbook()
    wb.properties.creator = "Automação Financeira"
    wb.properties.title = "Previsão orçamentária - T.I."
    # A coluna VALOR REST. é fórmula; sem isto o Excel pode abrir mostrando
    # zero até alguém mandar recalcular.
    wb.calculation.fullCalcOnLoad = True

    ws = wb.active
    ws.title = "Base"
    ws.sheet_view.showGridLines = False

    # ---- cabeçalho da folha (linhas 1 a 6, como na referência) ---------- #
    if logo is not None and logo.is_file():
        try:
            from openpyxl.drawing.image import Image

            imagem = Image(str(logo))
            # Altura de umas cinco linhas, sem distorcer.
            escala = 95 / imagem.height if imagem.height else 1
            imagem.height = int(imagem.height * escala)
            imagem.width = int(imagem.width * escala)
            ws.add_image(imagem, "A1")
        except Exception as exc:  # noqa: BLE001 — sem logo a planilha serve igual
            log.warning("logo fora do relatório: %s", exc)

    periodo = (rel.inicio.extenso if rel.inicio == rel.fim
               else f"{rel.inicio.extenso} a {rel.fim.extenso}")
    # Coluna D, e não C: a logo ocupa de A até o meio de C, e o título em C
    # ficava atrás dela (visto no Excel em 25/11/2026).
    ws["D2"] = "Previsão orçamentária - T.I."
    ws["D2"].font = Font(bold=True, size=16)
    ws["D3"] = f"Período: {periodo}"
    ws["D4"] = "Inclui: " + ", ".join(TIPOS[t].lower() for t in rel.tipos)
    ws["D5"] = f"Gerado pelo painel em {gerado_em.strftime('%d/%m/%Y %H:%M')}"
    for ref in ("D3", "D4", "D5"):
        ws[ref].font = Font(size=10, color="595959")
    ws.row_dimensions[6].height = 17.25
    _quadros_do_resumo(ws, rel)

    # ---- a tabela ----------------------------------------------------- #
    for indice, (titulo, largura, _) in enumerate(COLUNAS, start=1):
        ws.cell(row=LINHA_CABECALHO, column=indice, value=titulo)
        ws.column_dimensions[get_column_letter(indice)].width = largura

    alinhamentos = {i: Alignment(horizontal=a) for i, (_, _, a) in enumerate(COLUNAS, start=1) if a}
    for numero, linha in enumerate(rel.linhas, start=1):
        r = LINHA_CABECALHO + numero
        valores = (
            numero,
            linha.vencimento,
            linha.fornecedor,
            linha.natureza1 or None,
            linha.natureza2 or None,
            linha.nf or None,
            (linha.valor_centavos / 100) if linha.valor_centavos is not None else None,
            linha.parcela or None,
            None,  # VALOR RECEB.: o financeiro preenche
            f"=G{r}-I{r}",
            linha.competencia.mes,
            linha.competencia.ano,
            linha.regional or None,
            linha.cooperativa or None,
            linha.observacao,
            TIPOS[linha.tipo],
        )
        for coluna, valor in enumerate(valores, start=1):
            celula = ws.cell(row=r, column=coluna, value=valor)
            if coluna in alinhamentos:
                celula.alignment = alinhamentos[coluna]
        ws.cell(row=r, column=2).number_format = FORMATO_DATA
        for coluna in (7, 9, 10):
            ws.cell(row=r, column=coluna).number_format = FORMATO_REAIS

    ultima = get_column_letter(len(COLUNAS))
    if rel.linhas:
        fim_tabela = LINHA_CABECALHO + len(rel.linhas)
        tabela = Table(displayName="Previsao", ref=f"A{LINHA_CABECALHO}:{ultima}{fim_tabela}")
        tabela.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium5", showRowStripes=True, showColumnStripes=False,
            showFirstColumn=False, showLastColumn=False)
        ws.add_table(tabela)
    else:
        ws.cell(row=LINHA_CABECALHO + 1, column=3,
                value="Nenhum pagamento previsto no período.")
        for coluna in range(1, len(COLUNAS) + 1):
            ws.cell(row=LINHA_CABECALHO, column=coluna).font = Font(bold=True)
    ws.freeze_panes = f"A{LINHA_CABECALHO + 1}"

    _aba_resumo(wb, rel)

    saida = io.BytesIO()
    wb.save(saida)
    return saida.getvalue()


#: Coluna onde começam os quadros (F). Antes dela ficam a logo (A a C) e o
#: título (D, que transborda para E).
COLUNA_QUADROS = 6


def _quadros_do_resumo(ws, rel: Relatorio) -> None:
    """
    Os quadros da tela (total no período, recorrentes, não recorrentes,
    reservas) nas linhas 2 a 4, a partir da coluna F — pedido de 26/11/2026.

    Cada quadro ocupa duas colunas mescladas: rótulo, valor e a nota de
    baixo. Mescladas porque uma coluna só (NF tem 16 de largura) não cabe
    "R$ 364.315,08" em corpo 14 — número que não cabe vira "####", ele não
    transborda para a vizinha como texto. Os valores são números de verdade,
    com o formato de reais, para dar para somar e conferir no Excel.
    """
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    fundo = PatternFill("solid", fgColor="F2F2F2")
    traco, nada = Side(style="thin", color="BFBFBF"), Side()
    linhas = (
        (2, Font(bold=True, size=9, color="595959"), Alignment(vertical="bottom", indent=1)),
        (3, Font(bold=True, size=14), Alignment(horizontal="left", vertical="center", indent=1)),
        (4, Font(size=9, color="7F7F7F"), Alignment(vertical="top", wrap_text=True, indent=1)),
    )
    for indice, quadro in enumerate(rel.quadros()):
        c1 = COLUNA_QUADROS + 2 * indice
        c2 = c1 + 1
        valores = {2: quadro["rotulo"].upper(), 3: quadro["centavos"] / 100,
                   4: quadro["nota"] or None}
        for linha, fonte, alinhamento in linhas:
            ws.merge_cells(start_row=linha, start_column=c1, end_row=linha, end_column=c2)
            celula = ws.cell(row=linha, column=c1, value=valores[linha])
            celula.font = fonte
            celula.alignment = alinhamento
            if linha == 3:
                celula.number_format = FORMATO_REAIS
            # Fundo e contorno em cada célula do bloco: na mesclada, o Excel
            # desenha a borda de cada uma, não a do bloco.
            for coluna in (c1, c2):
                c = ws.cell(row=linha, column=coluna)
                c.fill = fundo
                c.border = Border(left=traco if coluna == c1 else nada,
                                  right=traco if coluna == c2 else nada,
                                  top=traco if linha == 2 else nada,
                                  bottom=traco if linha == 4 else nada)
        log.debug("quadro %s em %s2:%s4", quadro["rotulo"],
                  get_column_letter(c1), get_column_letter(c2))
    # Mesclada não entra no ajuste automático de altura do Excel: sem altura
    # fixa, o valor em corpo 14 sai cortado e a nota longa, em uma linha só.
    ws.row_dimensions[3].height = 22
    ws.row_dimensions[4].height = 26


def _aba_resumo(wb, rel: Relatorio) -> None:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    ws = wb.create_sheet("Resumo")
    ws.sheet_view.showGridLines = False
    titulos = ["MÊS"] + [TIPOS[t].upper() for t in rel.tipos]
    resumo = rel.resumo()
    com_cobertura = any(m["coberto"] for m in resumo)
    if com_cobertura:
        titulos.append("PAGO COM RESERVA")
    titulos.append("TOTAL")

    cabeca = PatternFill("solid", fgColor="1F3864")
    for coluna, titulo in enumerate(titulos, start=1):
        celula = ws.cell(row=1, column=coluna, value=titulo)
        celula.font = Font(bold=True, color="FFFFFF")
        celula.fill = cabeca
        celula.alignment = Alignment(horizontal="center")
        ws.column_dimensions[get_column_letter(coluna)].width = 20 if coluna > 1 else 18

    for indice, mes in enumerate(resumo, start=2):
        ws.cell(row=indice, column=1, value=mes["competencia"].extenso.capitalize())
        coluna = 2
        for t in rel.tipos:
            ws.cell(row=indice, column=coluna, value=mes["por_tipo"][t] / 100)
            coluna += 1
        if com_cobertura:
            ws.cell(row=indice, column=coluna, value=-mes["coberto"] / 100)
            coluna += 1
        primeira, ultima = get_column_letter(2), get_column_letter(coluna - 1)
        ws.cell(row=indice, column=coluna, value=f"=SUM({primeira}{indice}:{ultima}{indice})")
        for c in range(2, coluna + 1):
            ws.cell(row=indice, column=c).number_format = FORMATO_REAIS

    linha_total = len(resumo) + 2
    traco = Border(top=Side(style="thin"))
    ws.cell(row=linha_total, column=1, value="Total do período").font = Font(bold=True)
    for c in range(2, len(titulos) + 1):
        letra = get_column_letter(c)
        celula = ws.cell(row=linha_total, column=c, value=f"=SUM({letra}2:{letra}{linha_total - 1})")
        celula.number_format = FORMATO_REAIS
        celula.font = Font(bold=True)
        celula.border = traco
    ws.cell(row=linha_total, column=1).border = traco
    ws.freeze_panes = "B2"
