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

#: Tipo de conta (I42) quando o pagamento não é no cartão. "CC" é o primeiro
#: item da lista TIPOCONTA do modelo e o que a autorização feita à mão traz.
TIPO_CONTA = "CC"

#: Sugestões do campo Motivo (F26). O modelo traz "MATERIAIS"; o resto entra
#: pelo que já foi usado nos lançamentos.
MOTIVOS_SUGERIDOS = ("MATERIAIS", "MANUTENÇÃO DE EQUIPAMENTOS", "SERVIÇOS", "SOFTWARE")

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
        atual = (curto_do_nome(lanc.processo_nome, prefixo), lanc.processo_pasta,
                 str(raiz_do_lancamento(lanc, amb)))
        # Pasta marcada no cadastro depois de o processo começar (o caso que
        # motivou o cadastro de pastas, em 17/12/2026): enquanto der para
        # trocar, o formulário já vem com ela. Só vale ao clicar em Salvar.
        mapeada = pasta_do_beneficiario(cfg.beneficiario_por_nome(lanc.beneficiario), amb)
        if (mapeada is not None and (mapeada.name, str(mapeada.parent)) != atual[1:]
                and nomes_editaveis(lanc)):
            return primeira_palavra(lanc.beneficiario), mapeada.name, str(mapeada.parent)
        return atual
    alvo = normalizar(lanc.beneficiario or "")
    if not alvo:
        return "", "", padrao
    curto = primeira_palavra(lanc.beneficiario)
    # 1) A pasta marcada no cadastro do beneficiário vale sobre tudo.
    mapeada = pasta_do_beneficiario(cfg.beneficiario_por_nome(lanc.beneficiario), amb)
    if mapeada is not None:
        return curto, mapeada.name, str(mapeada.parent)
    # 2) A da última compra dele pelo painel.
    for outro in listar_lancamentos():
        if (outro.id != lanc.id and outro.processo_iniciado
                and normalizar(outro.beneficiario) == alvo):
            anterior = curto_do_nome(outro.processo_nome, prefixo)
            if anterior:
                return anterior, outro.processo_pasta, str(raiz_do_lancamento(outro, amb))
    # 3) Palpite: pasta de TI que começa com a primeira palavra do nome.
    chave = normalizar(curto)
    pasta = next((p for p in pastas_existentes(amb) if normalizar(p).startswith(chave)), curto)
    return curto, pasta, padrao


def motivos_sugeridos() -> list[str]:
    """Os motivos de sempre mais os já usados em lançamentos, sem repetir."""
    vistos: dict[str, str] = {}
    try:
        usados = [l.motivo for l in listar_lancamentos() if l.motivo]
    except Exception:  # noqa: BLE001 — lista de sugestão não derruba a tela
        usados = []
    for m in (*MOTIVOS_SUGERIDOS, *usados):
        vistos.setdefault(normalizar(m), m)
    return sorted(vistos.values(), key=str.casefold)


def primeira_palavra(nome: str | None) -> str:
    """
    A primeira palavra do nome que não é número.

    Razão social de MEI começa pelo CNPJ ("12.345.678 FULANO DE TAL"): a
    primeira palavra crua batizava a pasta e o arquivo de "12.345.678"
    (17/12/2026). O nome que se quer ali é o da pessoa.
    """
    for palavra in (nome or "").split():
        if re.search(r"[^\W\d_]", palavra):
            return limpar_nome(palavra)
    return limpar_nome((nome or "").split()[0]) if (nome or "").split() else ""


def pasta_do_beneficiario(benef, amb=None) -> Path | None:
    """
    A pasta do cadastro do beneficiário, absoluta — ou `None` sem cadastro.

    Relativa a "Autorizações de pagamento" ("TI/Serviços/Fulano"),
    ou absoluta dentro do OneDrive. A pasta do beneficiário pode ainda não
    existir (a publicação a cria); a de cima precisa, e quem confere é
    `resolver_raiz` ao iniciar.
    """
    bruto = (getattr(benef, "pasta", None) or "").strip().strip('"').strip()
    if not bruto:
        return None
    amb = amb or cfg.ambiente()
    caminho = Path(os.path.expandvars(bruto.replace("/", os.sep)))
    if not caminho.is_absolute():
        caminho = amb.caminhos.autorizacoes / caminho
    return caminho


#: Palavras que não ajudam a achar a pasta de alguém.
_PALAVRAS_VAZIAS = {
    "ltda", "eireli", "me", "mei", "epp", "sa", "s/a", "comercio", "comércio", "servicos",
    "serviços", "de", "da", "do", "das", "dos", "e", "em", "industria", "indústria",
    "tecnologia", "informatica", "informática", "solucoes", "soluções", "brasil",
    "telecom", "mobile", "digitais", "consultoria", "plataforma", "comunicacao",
}
# Pasta de mês em qualquer das grafias que existem no OneDrive: "11-2026",
# "03- 2026", "2026-11", "Fornecedor - 2026-02".
_MES_NO_NOME = re.compile(r"(?<!\d)(\d{1,2}\s*[-_. ]\s*\d{4}|\d{4}\s*[-_. ]\s*\d{1,2})(?!\d)")


def _palavras_do_nome(nome: str) -> list[str]:
    return [p for p in (normalizar(x) for x in re.split(r"[\s./\-]+", nome or ""))
            if len(p) >= 4 and not p.isdigit() and p not in _PALAVRAS_VAZIAS]


def pastas_de_autorizacoes(amb=None, niveis: int = 3) -> list[str]:
    """
    As pastas de "Autorizações de pagamento" até `niveis` de profundidade,
    relativas e com "/". Pastas de mês ("11-2026", "2026-11") não entram nem
    são abertas — são centenas e não dizem de quem é a pasta. Só lista.
    """
    amb = amb or cfg.ambiente()
    base = amb.caminhos.autorizacoes
    achadas: list[str] = []
    nivel = [base]
    for _ in range(niveis):
        proximo = []
        for pasta in nivel:
            try:
                filhas = [p for p in pasta.iterdir() if p.is_dir()]
            except OSError:
                continue
            for filha in filhas:
                if _MES_NO_NOME.search(filha.name):
                    continue
                proximo.append(filha)
                achadas.append(filha.relative_to(base).as_posix())
        nivel = proximo
    return achadas


def pastas_parecidas(nome: str | None, amb=None, limite: int = 8,
                     pastas: list[str] | None = None) -> list[str]:
    """
    Pastas cujo nome tem alguma palavra do beneficiário — para mapear quem já
    tinha pasta feita à mão antes do painel. As de mais palavras em comum
    vêm antes. `pastas` evita varrer o OneDrive de novo para cada nome.
    """
    palavras = set(_palavras_do_nome(nome or ""))
    if not palavras:
        return []
    if pastas is None:
        pastas = pastas_de_autorizacoes(amb)
    achados = []
    for relativo in pastas:
        comuns = palavras & set(_palavras_do_nome(relativo.rsplit("/", 1)[-1]))
        if comuns:
            achados.append((len(comuns), relativo))
    achados.sort(key=lambda a: (-a[0], a[1].count("/"), a[1].casefold()))
    return [r for _, r in achados[:limite]]


def situacao_das_pastas(lista, amb=None) -> list[dict]:
    """
    Para a tela de beneficiários: onde cada um arquiva e, para quem ainda não
    tem pasta marcada, as pastas parecidas que já existem no OneDrive.
    """
    amb = amb or cfg.ambiente()
    pastas = pastas_de_autorizacoes(amb)
    saida = []
    for b in lista:
        caminho = pasta_do_beneficiario(b, amb)
        saida.append({
            "nome": b.nome,
            "pasta": b.pasta or "",
            "caminho": str(caminho) if caminho else "",
            "existe": bool(caminho and caminho.is_dir()),
            "pai_existe": bool(caminho and caminho.parent.is_dir()),
            "parecidas": [] if caminho else pastas_parecidas(b.nome, amb, 5, pastas),
        })
    return saida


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
            # Fora do cartão a linha 42 vira CONTA / CC / conta do beneficiário.
            tipo_conta=None if lanc.forma == "cartao" else TIPO_CONTA,
            # MOTIVO (F26): o do lançamento; vazio, fica o do modelo.
            motivo=lanc.motivo or None,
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
    """
    Nome e pasta mudam até a publicação no OneDrive; depois, nunca.

    Até 17/12/2026 travavam já na planilha gerada, e uma compra que nasceu na
    pasta errada não tinha como ir para a certa. Antes de publicar, tudo o
    que existe está na bancada: trocar o nome guarda o que foi gerado com o
    nome velho (`_guardar_gerados`) e reabre as etapas a partir da 3.
    """
    if not lanc.processo_iniciado:
        return True
    return Etapa.PUBLICACAO not in processamento_de(lanc).resultados


#: Etapas refeitas quando nome ou pasta mudam depois da planilha gerada.
ETAPAS_DO_NOME = (Etapa.AUTORIZACAO, Etapa.PDF_AUTORIZACAO, Etapa.PDF_FINAL,
                  Etapa.PUBLICACAO, Etapa.EMAIL)

#: Subpasta da bancada que recebe o que foi gerado com o nome anterior.
PASTA_SUBSTITUIDOS = "substituidos"


def _guardar_gerados(lanc: Lancamento, amb) -> list[str]:
    """
    Tira da bancada o que a automação gerou com o nome anterior.

    Ficando, o `…__autorizacao.pdf` velho voltaria como documento na próxima
    coleta (ela só pula o que começa com o nome ATUAL). Nada é apagado: vai
    para `substituidos/` dentro da própria bancada, que a coleta não abre.
    """
    if not lanc.processo_nome or lanc.processo_competencia is None:
        return []
    bancada = amb.pasta_trabalho(id_da_conta(lanc.id), lanc.processo_competencia)
    destino = bancada / PASTA_SUBSTITUIDOS
    movidos = []
    for arq in sorted(bancada.iterdir()):
        if arq.is_file() and arq.stem.startswith(lanc.processo_nome):
            destino.mkdir(exist_ok=True)
            alvo = destino / arq.name
            n = 2
            while alvo.exists():
                alvo = destino / f"{arq.stem} ({n}){arq.suffix}"
                n += 1
            arq.rename(alvo)
            movidos.append(arq.name)
    if movidos:
        log.info("lançamento %s: nome trocado; guardados em %s: %s",
                 lanc.id, destino, ", ".join(movidos))
    return movidos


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
            f"a autorização “{lanc.processo_nome}” já foi publicada no OneDrive — nome "
            "e pasta não mudam mais (o arquivo publicado ficaria órfão na pasta antiga)")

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
    mudou = (not primeira_vez and (
        nome != lanc.processo_nome or pasta != lanc.processo_pasta
        or (raiz_gravada or "") != (lanc.processo_raiz or "")))
    if mudou and Etapa.AUTORIZACAO in processamento_de(lanc).resultados:
        # Planilha já gerada com o nome velho: guarda o que foi gerado e
        # reabre da etapa 3 em diante. Coleta e pasta do mês ficam.
        _guardar_gerados(lanc, amb)
        for etapa in ETAPAS_DO_NOME:
            estado.reabrir(id_da_conta(lanc.id), competencia, etapa)
        log.info("lançamento %s: nome/pasta trocados (%s → %s); etapas 3 a 7 reabertas",
                 lanc.id, lanc.processo_nome, nome)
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
    levados = list(mudancas)
    # Motivo e forma (linha 42) não passam pelo processamento: a conta é
    # montada do lançamento a cada etapa. Entram na lista só para o recado
    # pedir que a planilha seja gerada de novo.
    if antes.motivo != depois.motivo:
        levados.append("motivo")
    return levados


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
        "editavel": Etapa.PUBLICACAO not in proc.resultados,
        "planilha_gerada": Etapa.AUTORIZACAO in proc.resultados,
        "documentos": len(proc.documentos),
        "mes_diferente": (lanc.vencimento is not None
                          and Competencia.de_data(lanc.vencimento) != lanc.processo_competencia),
    }
