"""
O processo da autorização de uma compra não recorrente.

A compra avulsa passa pelas mesmas etapas de uma conta fixa — documentos,
autorização, PDF, publicação e e-mail — e por isso não ganhou um fluxo à
parte. Cada lançamento com processo iniciado vira uma `Conta` montada na hora,
de id `nr-<n>`, entregue por `config.conta_por_id`. O orquestrador, a tela da
conta e o upload funcionam sem saber a diferença; quem gera a planilha
continua sendo `documentos/`, e quem publica e manda e-mail, `entrega/`.

O que muda em relação à conta do registro (decisões do usuário, 12/11/2026):

* o modelo é um só, `TI - NAO RECORRENTE.xlsx`, para toda compra;
* o destino é `Autorizações de pagamento/TI/<pasta do beneficiário>/<MM-AAAA>/`;
* o arquivo é `TI - <NOME> - AAAA-MM`; a segunda compra com o mesmo nome no
  mesmo mês vira `TI - <NOME> 02 - AAAA-MM`;
* parcelado ou não, é UMA autorização, pelo valor total;
* não há checklist CONTAS E ACESSOS (`orquestrador.etapa_checklist` pula).

O mês, o nome do arquivo e a pasta ficam congelados no lançamento ao iniciar
(`lancamentos.gravar_processo`): o mês é a chave do processamento e da pasta
de trabalho, e o nome não pode mudar depois que a planilha foi gerada com ele —
um arquivo com o nome velho na bancada voltaria como "documento" na coleta.
"""

from __future__ import annotations

import logging
import os
import re
from pathlib import Path

from automacao.nucleo import config as cfg
from automacao.nucleo import estado
from automacao.nucleo.modelos import (
    Competencia,
    ConfigEmail,
    Conta,
    DadosAutorizacao,
    Etapa,
    Situacao,
    normalizar,
)
from automacao.orcamento.lancamentos import (
    Lancamento,
    gravar_processo,
    listar_lancamentos,
    obter_cartao,
    obter_lancamento,
    raizes_personalizadas,
)

log = logging.getLogger("automacao.orcamento.processo")

PREFIXO_CONTA = "nr-"

#: Valem quando o settings.yaml não tem o bloco `nao_recorrentes`.
PADRAO = {
    # Pasta, dentro de "Autorizações de pagamento", que guarda as compras.
    "pasta": "TI",
    # Começo do nome do arquivo: "TI - <NOME> - AAAA-MM".
    "prefixo_arquivo": "TI",
    # Caminho do modelo, relativo a "Autorizações de pagamento" ou absoluto.
    # Vazio = procurar `nome_modelo` na pasta acima e um nível abaixo dela.
    "modelo": "",
    "nome_modelo": "TI - NAO RECORRENTE.xlsx",
}

#: Forma do lançamento → MEIO DE PGTO (J18), na grafia da lista do modelo.
MEIO_DE_PAGAMENTO = {
    "cartao": "CREDITO",
    "boleto": "BOLETO",
    "pix": "PIX",
    "transferencia": "TRANSFERENCIA",
}

#: PGTO PREVISTO (C42). Compra avulsa não estava na previsão de pagamentos,
#: então é "NÃO" — decisão do financeiro em 12/11/2026, mesmo com o modelo
#: trazendo "SIM". A grafia é a da lista AFIRMAÇÃO do modelo ("SIM"/"NÃO");
#: "NAO" sem til ficaria fora da validação da célula.
PGTO_PREVISTO = "NÃO"

CONCLUIDAS = (Situacao.OK, Situacao.ATENCAO, Situacao.PULADO)


class ErroProcesso(ValueError):
    """Pedido recusado. A mensagem vai direto para a tela."""


# --------------------------------------------------------------------------- #
# Regras e pastas
# --------------------------------------------------------------------------- #


def regras(amb=None) -> dict:
    amb = amb or cfg.ambiente()
    bloco = amb.bruto.get("nao_recorrentes") or {}
    return {**PADRAO, **{k: str(v).strip() for k, v in bloco.items() if v}}


def pasta_raiz(amb=None) -> Path:
    """A pasta padrão das compras (TI), onde nasce a pasta de cada beneficiário."""
    amb = amb or cfg.ambiente()
    return amb.caminhos.autorizacoes / regras(amb)["pasta"]


def raiz_do_lancamento(lanc: Lancamento, amb=None) -> Path:
    """
    Onde a pasta do beneficiário deste lançamento fica no OneDrive.

    É a padrão (TI) até alguém escolher outra na tela do lançamento —
    pedido de 25/11/2026: compra que não é de T.I. propriamente dita, ou
    beneficiário que já tem pasta em outro lugar, não precisa ir para TI.
    """
    if lanc.processo_raiz:
        return Path(lanc.processo_raiz)
    return pasta_raiz(amb)


def resolver_raiz(bruto: str | None, amb=None) -> str | None:
    """
    O caminho digitado na tela → o que se grava no lançamento.

    `None` = a pasta padrão (campo vazio, ou o próprio caminho padrão
    digitado): assim a compra continua acompanhando o settings.yaml.

    Recusa, com o motivo na mensagem:

    * caminho fora do OneDrive — a automação só publica no que sincroniza;
    * pasta inexistente — a etapa 2 e o publicador só criam a pasta do
      beneficiário e a do mês, nunca a de cima (é o "teto" do publicador);
    * a bancada do painel, ou pasta que a contém — a limpeza mensal apaga o
      que está na bancada, e uma raiz que a contivesse entraria na lista de
      produção e travaria a própria limpeza.
    """
    amb = amb or cfg.ambiente()
    texto = (bruto or "").strip().strip('"').strip()
    if not texto:
        return None
    alvo = Path(os.path.expandvars(texto))
    if not alvo.is_absolute():
        alvo = amb.caminhos.onedrive / alvo
    try:
        alvo = alvo.resolve()
    except OSError as exc:
        raise ErroProcesso(f"caminho não reconhecido: {texto} ({exc})") from None
    if alvo == pasta_raiz(amb).resolve():
        return None
    if not amb._dentro_de(alvo, amb.caminhos.onedrive):
        raise ErroProcesso(
            f"o caminho precisa ficar dentro do OneDrive ({amb.caminhos.onedrive})")
    _recusar_bancada(alvo, amb)
    if not alvo.is_dir():
        raise ErroProcesso(
            f"a pasta “{alvo}” não existe — crie-a no OneDrive ou escolha outra. "
            "O painel só cria a pasta do beneficiário e a do mês, dentro dela")
    return str(alvo)


def _recusar_bancada(alvo: Path, amb) -> None:
    for bancada in amb.pastas_do_painel():
        if amb._dentro_de(alvo, bancada) or amb._dentro_de(bancada, alvo):
            raise ErroProcesso(
                f"“{alvo}” é ou contém a bancada do painel ({bancada}), que a "
                "limpeza mensal esvazia — escolha uma pasta de arquivo")


def _raizes_de_producao() -> set[str]:
    try:
        return raizes_personalizadas()
    except Exception:  # noqa: BLE001 — banco fora do ar não derruba a trava
        return set()


# Caminho escolhido à mão entra na lista do que nunca se apaga, como a
# `raiz_onedrive` das contas do registro.
cfg.registrar_provedor_de_raizes(_raizes_de_producao)


def localizar_modelo(amb=None) -> Path | None:
    """
    O xlsx de onde toda autorização não recorrente é copiada.

    Sem caminho no settings.yaml, procura pelo nome: o modelo hoje mora dentro
    da pasta da primeira compra feita assim. Fixar essa pasta no código
    poria o nome de um fornecedor no repositório — e quebraria no dia em que
    alguém mudasse o modelo de lugar.
    """
    amb = amb or cfg.ambiente()
    r = regras(amb)
    if r["modelo"]:
        bruto = Path(r["modelo"])
        alvo = bruto if bruto.is_absolute() else amb.caminhos.autorizacoes / bruto
        return alvo if alvo.is_file() else None
    raiz = pasta_raiz(amb)
    candidatos = [raiz / r["nome_modelo"]]
    try:
        candidatos += sorted(raiz.glob(f"*/{r['nome_modelo']}"))
    except OSError:
        pass
    return next((c for c in candidatos if c.is_file()), None)


def pastas_existentes(amb=None) -> list[str]:
    """As pastas de compra que já existem — viram sugestão no formulário."""
    try:
        return sorted(
            (p.name for p in pasta_raiz(amb).iterdir() if p.is_dir()), key=str.casefold
        )
    except OSError:
        return []


_PROIBIDOS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def limpar_nome(texto: str | None) -> str:
    """
    Nome que o Windows aceita como pasta e arquivo.

    Barra viraria subpasta sem ninguém pedir; ponto ou espaço no fim o
    Explorer remove sozinho, e aí o caminho gravado não bate com o do disco.
    """
    limpo = _PROIBIDOS.sub(" ", texto or "")
    return re.sub(r"\s+", " ", limpo).strip().rstrip(". ")


# --------------------------------------------------------------------------- #
# Nomes
# --------------------------------------------------------------------------- #


def id_da_conta(lanc_id: int) -> str:
    return f"{PREFIXO_CONTA}{lanc_id}"


def lancamento_da_conta(conta_id: str) -> int | None:
    if not conta_id.startswith(PREFIXO_CONTA):
        return None
    numero = conta_id[len(PREFIXO_CONTA):]
    return int(numero) if numero.isdigit() else None


def nome_do_arquivo(prefixo: str, curto: str, competencia: Competencia, sequencia: int) -> str:
    extra = "" if sequencia <= 1 else f" {sequencia:02d}"
    return f"{prefixo} - {curto}{extra} - {competencia.ano:04d}-{competencia.mes:02d}"


def curto_do_nome(nome: str, prefixo: str) -> str:
    """O NOME de volta de "TI - NOME 02 - 2026-11" — para sugerir na próxima compra."""
    achado = re.match(rf"^{re.escape(prefixo)} - (.+?)(?: \d{{2}})? - \d{{4}}-\d{{2}}$", nome or "")
    return achado.group(1) if achado else ""


def sugerir(lanc: Lancamento, amb=None) -> tuple[str, str, str]:
    """
    (nome no arquivo, pasta, caminho no OneDrive) para um lançamento que
    ainda não começou.

    Beneficiário que já teve compra processada repete os nomes daquela vez —
    inclusive o caminho, se tinha sido escolhido à mão. Senão: a primeira
    palavra do nome, a pasta existente que começa com ela — é como as pastas
    foram batizadas à mão ("CONCEITO" → "CONCEITO COMERCIO") — e a pasta
    padrão (TI).
    """
    amb = amb or cfg.ambiente()
    prefixo = regras(amb)["prefixo_arquivo"]
    padrao = str(pasta_raiz(amb))
    if lanc.processo_iniciado:
        return (curto_do_nome(lanc.processo_nome, prefixo), lanc.processo_pasta,
                str(raiz_do_lancamento(lanc, amb)))
    alvo = normalizar(lanc.beneficiario or "")
    if not alvo:
        return "", "", padrao
    for outro in listar_lancamentos():
        if (outro.id != lanc.id and outro.processo_iniciado
                and normalizar(outro.beneficiario) == alvo):
            curto = curto_do_nome(outro.processo_nome, prefixo)
            if curto:
                return curto, outro.processo_pasta, str(raiz_do_lancamento(outro, amb))
    curto = limpar_nome(lanc.beneficiario.split()[0]) if lanc.beneficiario.split() else ""
    chave = normalizar(curto)
    pasta = next((p for p in pastas_existentes(amb) if normalizar(p).startswith(chave)), curto)
    return curto, pasta, padrao


def _nome_livre(lanc: Lancamento, curto: str, pasta: str, competencia: Competencia, amb,
                raiz: Path) -> str:
    """
    O primeiro nome que não colide — com outra compra nem com arquivo no destino.

    Lançamento cancelado continua reservando o nome: os arquivos dele podem
    estar publicados. E o destino é olhado porque a compra pode ter sido feita
    à mão antes do painel; sobrescrever aquela planilha seria o pior engano.
    """
    prefixo = regras(amb)["prefixo_arquivo"]
    destino = raiz / pasta / competencia.nome_pasta("MM-AAAA")
    usados = {
        o.processo_nome.casefold()
        for o in listar_lancamentos()
        if o.id != lanc.id and o.processo_competencia == competencia and o.processo_nome
    }
    for sequencia in range(1, 100):
        nome = nome_do_arquivo(prefixo, curto, competencia, sequencia)
        no_disco = any((destino / f"{nome}{ext}").exists() for ext in (".xlsx", ".pdf"))
        if nome.casefold() not in usados and not no_disco:
            return nome
    raise ErroProcesso("não achei um nome livre para o arquivo (mais de 99 compras?)")


# --------------------------------------------------------------------------- #
# A conta montada
# --------------------------------------------------------------------------- #


def forma_de_pagamento(lanc: Lancamento) -> str:
    """FORMA DE PGTO (F18). Parcelado é uma autorização só, pelo total."""
    return "À VISTA" if lanc.parcelas == 1 else "PARCELADO"


def conta_de(lanc: Lancamento, amb=None) -> Conta:
    """
    A `Conta` que leva este lançamento pelas etapas.

    O destino usa `raiz_onedrive` apontando para a pasta TI (ou a escolhida
    à mão no lançamento), e não a pasta do beneficiário: a etapa 2 e o
    publicador exigem que a "pasta do fornecedor" exista, e para beneficiário
    novo ela ainda não existe. Com TI como raiz,
    a pasta do beneficiário entra no molde da pasta do mês e nasce junto com
    ela, na publicação — que é a única etapa que cria pasta no OneDrive.
    """
    amb = amb or cfg.ambiente()
    modelo = localizar_modelo(amb)
    cartao = obter_cartao(lanc.cartao_id) if lanc.forma == "cartao" and lanc.cartao_id else None
    descricao = lanc.descricao if len(lanc.descricao) <= 60 else lanc.descricao[:57] + "…"
    return Conta(
        id=id_da_conta(lanc.id),
        pasta=lanc.processo_pasta,
        apelido=f"Não recorrente · {lanc.processo_pasta} — {descricao}",
        raiz_onedrive=str(raiz_do_lancamento(lanc, amb)),
        padrao_nome_pasta=f"{lanc.processo_pasta}/{{MM}}-{{AAAA}}",
        padrao_nome_arquivo=lanc.processo_nome,
        formato_mes="MM-AAAA",
        modelo_base=str(modelo) if modelo else None,
        valor_estimado=lanc.valor,
        autorizacao=DadosAutorizacao(
            pagante=lanc.pagante or None,
            beneficiario=lanc.beneficiario or None,
            forma_pgto=forma_de_pagamento(lanc),
            meio_pgto=MEIO_DE_PAGAMENTO.get(lanc.forma),
            descricao=lanc.descricao,
            pgto_previsto=PGTO_PREVISTO,
            cartao=f"...{cartao.final}" if cartao and cartao.final else None,
            # Sem isto o modelo saía com o que já trazia em F29/H29
            # (CUSTOS OPERACIONAIS / SOFTWARE) para toda compra.
            centro_custo=lanc.natureza1 or None,
            natureza=lanc.natureza2 or None,
        ),
        email=ConfigEmail(nome_empresa=lanc.beneficiario or lanc.processo_pasta),
        nao_recorrente=True,
    )


def _provedor(conta_id: str) -> Conta | None:
    numero = lancamento_da_conta(conta_id)
    if numero is None:
        return None
    lanc = obter_lancamento(numero)
    if lanc is None or not lanc.processo_iniciado:
        return None
    return conta_de(lanc)


cfg.registrar_provedor_de_conta(_provedor)


# --------------------------------------------------------------------------- #
# Iniciar, acompanhar, sincronizar
# --------------------------------------------------------------------------- #


def o_que_falta(lanc: Lancamento, amb=None) -> list[str]:
    """O que impede de iniciar — a tela lista antes de oferecer o botão."""
    faltas = []
    if lanc.cancelado:
        faltas.append("o lançamento está cancelado")
    if not lanc.beneficiario:
        faltas.append("o beneficiário (C13 da autorização)")
    elif cfg.beneficiario_por_nome(lanc.beneficiario) is None:
        # Nome solto, de antes do cadastro por CNPJ: sem o registro, CNPJ e
        # dados bancários da autorização sairiam como #N/D.
        faltas.append(f"cadastrar o beneficiário “{lanc.beneficiario}” (digite o CNPJ em Editar)")
    if not lanc.vencimento:
        faltas.append("o vencimento da autorização (H7, e é ele que dá o mês)")
    if localizar_modelo(amb) is None:
        r = regras(amb)
        faltas.append(f"o modelo “{r['nome_modelo']}” na pasta {r['pasta']}")
    return faltas


def processamento_de(lanc: Lancamento):
    return estado.carregar(id_da_conta(lanc.id), lanc.processo_competencia)


def nomes_editaveis(lanc: Lancamento) -> bool:
    """Nome e pasta mudam até a planilha ser gerada; depois, nunca."""
    if not lanc.processo_iniciado:
        return True
    return Etapa.AUTORIZACAO not in processamento_de(lanc).resultados


def iniciar(lanc_id: int, *, curto: str, pasta: str, raiz: str | None = None,
            amb=None) -> Lancamento:
    """
    Congela mês, nome e pasta, e deixa os dados do lançamento à espera da
    etapa 3.

    Os dados vão para o processamento porque lá eles vencem o que a coleta
    ler dos documentos — e numa compra parcelada o boleto traz a parcela, não
    o total que a autorização precisa. Na etapa 3 tudo continua editável.

    Chamado de novo antes da planilha existir, só troca nome, pasta e
    caminho. `raiz=None` (campo ausente do formulário) mantém o caminho que
    já estava; texto vazio volta para a pasta padrão.
    """
    amb = amb or cfg.ambiente()
    lanc = obter_lancamento(lanc_id)
    if lanc is None:
        raise ErroProcesso("lançamento não encontrado")
    faltas = o_que_falta(lanc, amb)
    if faltas:
        raise ErroProcesso("para iniciar falta: " + "; ".join(faltas))
    curto, pasta = limpar_nome(curto), limpar_nome(pasta)
    if not curto or not pasta:
        raise ErroProcesso("informe o nome que vai no arquivo e a pasta do beneficiário")
    if not nomes_editaveis(lanc):
        raise ErroProcesso(
            f"a autorização já foi gerada como “{lanc.processo_nome}” — nome e pasta "
            "não mudam mais (o arquivo antigo voltaria como documento na coleta)")

    # Campo ausente do formulário (None) mantém o que estava; em branco
    # volta à pasta padrão.
    raiz_gravada = (lanc.processo_raiz or None) if raiz is None else resolver_raiz(raiz, amb)
    raiz_efetiva = Path(raiz_gravada) if raiz_gravada else pasta_raiz(amb)
    # A pasta do beneficiário também não pode cair dentro da bancada: com a
    # raiz em "Documentos" e a pasta "Painel Temp", o arquivo publicado iria
    # para onde a limpeza apaga.
    _recusar_bancada((raiz_efetiva / pasta).resolve(), amb)

    primeira_vez = not lanc.processo_iniciado
    competencia = lanc.processo_competencia or Competencia.de_data(lanc.vencimento)
    nome = _nome_livre(lanc, curto, pasta, competencia, amb, raiz_efetiva)
    gravar_processo(lanc.id, competencia=competencia, nome=nome, pasta=pasta,
                    raiz=raiz_gravada)
    if primeira_vez:
        estado.salvar_dados(
            id_da_conta(lanc.id), competencia,
            valor=lanc.valor, vencimento=lanc.vencimento, descricao=lanc.descricao,
            beneficiario=lanc.beneficiario or None, pagante=lanc.pagante or None,
            meio_pgto=MEIO_DE_PAGAMENTO.get(lanc.forma), forma_pgto=forma_de_pagamento(lanc),
        )
    return obter_lancamento(lanc.id)  # type: ignore[return-value]


def sincronizar(antes: Lancamento, depois: Lancamento) -> list[str]:
    """
    Leva para o processo o que mudou no lançamento. Devolve o que foi levado.

    Só o que mudou nesta edição: se a pessoa corrigiu o valor na etapa 3 e
    depois só trocou a observação do lançamento, a correção dela fica.
    """
    if not depois.processo_iniciado:
        return []
    mudancas: dict = {}
    if antes.valor_centavos != depois.valor_centavos:
        mudancas["valor"] = depois.valor
    if antes.vencimento != depois.vencimento and depois.vencimento:
        mudancas["vencimento"] = depois.vencimento
    if antes.descricao != depois.descricao:
        mudancas["descricao"] = depois.descricao
    if antes.beneficiario != depois.beneficiario and depois.beneficiario:
        mudancas["beneficiario"] = depois.beneficiario
    if antes.pagante != depois.pagante and depois.pagante:
        mudancas["pagante"] = depois.pagante
    if antes.forma != depois.forma:
        mudancas["meio_pgto"] = MEIO_DE_PAGAMENTO.get(depois.forma)
    if forma_de_pagamento(antes) != forma_de_pagamento(depois):
        mudancas["forma_pgto"] = forma_de_pagamento(depois)
    # A natureza da etapa 3 vale sobre a do lançamento; trocada aqui, ela
    # precisa ir junto, senão a autorização seguiria com a antiga.
    if antes.natureza1 != depois.natureza1 and depois.natureza1:
        mudancas["centro_custo"] = depois.natureza1
    if antes.natureza2 != depois.natureza2 and depois.natureza2:
        mudancas["natureza"] = depois.natureza2
    if mudancas:
        estado.salvar_dados(id_da_conta(depois.id), depois.processo_competencia, **mudancas)
        log.info("lançamento %s: levado ao processo — %s", depois.id, ", ".join(mudancas))
    return list(mudancas)


def resumo(lanc: Lancamento) -> dict | None:
    """Onde o processo está, para a lista e para a tela do lançamento."""
    if not lanc.processo_iniciado:
        return None
    proc = processamento_de(lanc)
    etapas = cfg.etapas_ativas()
    feitas = [e for e in etapas if proc.situacao_de(e) in CONCLUIDAS]
    proxima = next((e for e in etapas if proc.situacao_de(e) not in CONCLUIDAS), None)
    raiz = raiz_do_lancamento(lanc)
    return {
        "conta_id": id_da_conta(lanc.id),
        "competencia": lanc.processo_competencia,
        "nome": lanc.processo_nome,
        "pasta": lanc.processo_pasta,
        "raiz": str(raiz),
        "raiz_personalizada": bool(lanc.processo_raiz),
        # O caminho inteiro da pasta do mês, como a publicação vai montar.
        "destino": str(raiz / lanc.processo_pasta
                       / lanc.processo_competencia.nome_pasta("MM-AAAA")),
        "feitas": len(feitas),
        "total": len(etapas),
        "concluido": proxima is None,
        "proxima": proxima,
        "com_erro": proc.tem_erro,
        "editavel": Etapa.AUTORIZACAO not in proc.resultados,
        "documentos": len(proc.documentos),
        "mes_diferente": (lanc.vencimento is not None
                          and Competencia.de_data(lanc.vencimento) != lanc.processo_competencia),
    }
