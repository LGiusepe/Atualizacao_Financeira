"""
Exporta a base do painel para o app "orcamento-ti" do Portal BI (modelo v2).

    python scripts/exportar_base_portal.py [saida]

Sem `saida`, grava em `dados/portal/base-orcamento-ti.json` — dentro de
`dados/`, que está no .gitignore. O arquivo tem DADO REAL (valores de fatura,
CNPJ, dados bancários de pagantes e beneficiários): não copie para pasta
versionada nem para o repositório do portal. O caminho é importar o JSON pela
tela do app (Configuração › importar base).

Somente leitura. É a regra que mais importa aqui, porque as funções do
próprio painel que este script reaproveita GRAVAM quando chamadas do jeito
normal:

* `estado.conexao()` roda o esquema (CREATE/ALTER) e dá COMMIT a cada uso;
* `lancamentos._conexao()` idem, com as colunas novas;
* `config.ambiente()` cria as pastas da bancada (`preparar_locais`), que
  podem morar no OneDrive.

Antes de qualquer leitura, as três são trocadas por versões que só leem: o
banco é aberto com `mode=ro` (o SQLite recusa qualquer escrita, mesmo que
algum caminho de código esquecido tente) e a criação de pastas vira no-op.
No fim, o script confere que `estado.db` e os YAML de `config/` saíram
byte a byte iguais — e diz isso na saída.

Por que importar as funções do painel em vez de ler as tabelas direto: a
previsão do app (`regras.js`) é porte da do painel, e os números só batem se
os dados forem lidos com as MESMAS regras — quais contas valem no mês, o que
é "concluída", como reais viram centavos. Reimplementar seria abrir espaço
para os dois divergirem sem ninguém ver.

Ao final, o script confere os totais: monta a previsão do painel
(`orcamento.previsao.montar`) para os meses recentes e compara com o que o
JSON produz pela regra do app (reimplementada aqui só para conferência).
Imprime "bate" ou a diferença em %, sem valores — a saída pode ir para um
print de tela ou um chamado sem levar dado da empresa junto.
"""

from __future__ import annotations

import hashlib
import json
import re
import sqlite3
import sys
from contextlib import contextmanager
from datetime import date, datetime
from pathlib import Path
from typing import Iterator

RAIZ = Path(__file__).resolve().parents[1]
# `python scripts/x.py` põe só `scripts/` no path; o pacote mora na raiz.
if str(RAIZ) not in sys.path:
    sys.path.insert(0, str(RAIZ))

SAIDA_PADRAO = RAIZ / "dados" / "portal" / "base-orcamento-ti.json"
#: Os parâmetros vão num arquivo à parte porque, no portal, moram num
#: documento à parte (`./api/base/doc/parametros`): só o papel Administrador
#: grava. Importa-se pela tela Configuração › Parâmetros do sistema.
SAIDA_PARAMETROS = "parametros-orcamento-ti.json"

#: Quem "marcou" as etapas que vieram do painel. O painel não guarda autor por
#: etapa (só o momento), e o app mostra "marcado por …": um nome fixo deixa
#: claro, na tela do portal, que aquilo foi importado e não marcado lá.
POR_IMPORTACAO = "Painel do PC (importado)"

#: As 7 etapas do app, na ordem do painel. A 8ª do painel (checklist CONTAS E
#: ACESSOS) foi desligada em 05/10/2026 e o app não a tem: fica de fora.
ETAPAS_DO_APP = ("coleta", "pasta", "autorizacao", "pdf_autorizacao",
                 "pdf_final", "publicacao", "email")
SITUACOES_DO_APP = {"pendente", "ok", "atencao", "erro", "pulado"}


# --------------------------------------------------------------------------- #
# Travas de somente leitura — instaladas ANTES de qualquer leitura
# --------------------------------------------------------------------------- #

from automacao.nucleo import config as cfg  # noqa: E402
from automacao.nucleo import estado  # noqa: E402

CAMINHO_BANCO = estado.CAMINHO_BANCO


@contextmanager
def _conexao_leitura(caminho: Path | None = None) -> Iterator[sqlite3.Connection]:
    """
    Substituta de `estado.conexao` e `lancamentos._conexao`: abre com
    `mode=ro`, não roda esquema e nunca dá commit.

    `mode=ro` e não só "não chamar função que grava": a garantia fica no
    SQLite. Se algum caminho do painel tentar um INSERT que não previ, o
    erro "attempt to write a readonly database" aparece aqui, em vez de o
    dado real mudar em silêncio.
    """
    alvo = (caminho or CAMINHO_BANCO).resolve()
    if not alvo.is_file():
        raise FileNotFoundError(f"banco do painel não encontrado: {alvo}")
    con = sqlite3.connect(f"file:{alvo.as_posix()}?mode=ro", uri=True)
    con.row_factory = sqlite3.Row
    try:
        yield con
    finally:
        con.close()


estado.conexao = _conexao_leitura
# `config.ambiente()` cria trabalho/entrada/backups se faltarem. Essas pastas
# podem estar no OneDrive ("Painel Temp"); este script não cria nada lá.
cfg.Caminhos.preparar_locais = lambda self: None  # type: ignore[method-assign]

from automacao.nucleo.modelos import Competencia, Etapa, Situacao  # noqa: E402
from automacao.orcamento import lancamentos as lanc_mod  # noqa: E402

lanc_mod._conexao = _conexao_leitura  # type: ignore[assignment]

from automacao.orcamento import naturezas as nat_mod  # noqa: E402
from automacao.orcamento import previsao  # noqa: E402
from automacao.orcamento import processo  # noqa: E402
from automacao.orcamento.lancamentos import centavos  # noqa: E402


# --------------------------------------------------------------------------- #
# Utilidades
# --------------------------------------------------------------------------- #


def _iso(valor) -> str | None:
    if valor is None:
        return None
    if isinstance(valor, datetime):
        return valor.isoformat(timespec="seconds")
    if isinstance(valor, date):
        return valor.isoformat()
    return str(valor)


def _texto(valor) -> str:
    return "" if valor is None else str(valor).strip()


def _centavos_ou_none(valor) -> int | None:
    # A regra do painel (Decimal, meio-para-cima), e não round(valor*100):
    # `round` do Python arredonda 0,125 para 0,12 e o float de 1,005 vira
    # 100,4999…; o painel daria 1 centavo a mais e a conferência acusaria
    # diferença que não existe.
    return None if valor is None else centavos(valor)


def _impressao(caminho: Path) -> str | None:
    try:
        return hashlib.sha256(caminho.read_bytes()).hexdigest()
    except OSError:
        return None


def _protegidos() -> list[Path]:
    """O que este script promete não tocar: o banco e os cadastros."""
    return [CAMINHO_BANCO, *sorted(cfg.DIR_CONFIG.glob("*.yaml"))]


def _linhas(sql: str, parametros: tuple = ()) -> list[sqlite3.Row]:
    with _conexao_leitura() as con:
        return con.execute(sql, parametros).fetchall()


def _ultima_etapa_ativa() -> Etapa:
    return cfg.etapas_ativas()[-1]


# --------------------------------------------------------------------------- #
# Etapas e registro do mês
# --------------------------------------------------------------------------- #


_ENVIO_EXTERNO = re.compile(r"enviada fora da ferramenta em [0-9/]+(?: — (.*))?$", re.S)


def _etapas(proc) -> dict:
    """
    As etapas gravadas, no formato do app.

    Os nomes e situações do painel (`Etapa`, `Situacao`) já são as chaves do
    app — o app foi desenhado a partir deles —, então o mapeamento é 1 para 1;
    só a do checklist sai. Etapa nunca gravada não vai: no app, ausente é
    "pendente", igual ao painel.
    """
    saida = {}
    for etapa in ETAPAS_DO_APP:
        r = proc.resultados.get(Etapa(etapa))
        if r is None:
            continue
        situacao = r.situacao.value
        if situacao not in SITUACOES_DO_APP:  # não acontece hoje; guarda para o futuro
            situacao = "atencao"
        saida[etapa] = {
            "situacao": situacao,
            "observacao": r.mensagem or "",
            "por": POR_IMPORTACAO,
            "em": _iso(r.atualizado_em),
        }
    return saida


def _enviado_por_fora(proc, atualizado_em: str | None) -> dict | None:
    """
    O "enviei por fora" do painel.

    O painel guarda a data (`enviado_em`) e põe a observação dentro da
    mensagem de cada etapa ("enviada fora da ferramenta em dd/mm/aaaa —
    <observação>"); o app guarda as duas num objeto só. Daqui a observação
    é tirada de volta da mensagem.
    """
    if not proc.enviado_por_fora:
        return None
    observacao = ""
    for r in proc.resultados.values():
        achado = _ENVIO_EXTERNO.search(r.mensagem or "")
        if achado:
            observacao = (achado.group(1) or "").strip()
            break
    return {
        "data": _iso(proc.enviado_em) or (atualizado_em or "")[:10] or None,
        "observacao": observacao,
        "por": POR_IMPORTACAO,
        "em": atualizado_em,
    }


def _quando_foi_despachada(proc) -> date | None:
    """
    Mesma regra de `painel/app.py::_quando_foi_despachada` (não importo o
    app.py: ele monta o FastAPI inteiro, lê chave de sessão e usuários).
    `enviado_em` primeiro; senão, quando fechou a última etapa ligada.
    """
    if proc.enviado_em:
        return proc.enviado_em
    if not proc.concluido:
        return None
    ultima = proc.resultados.get(_ultima_etapa_ativa())
    return ultima.atualizado_em.date() if ultima and ultima.atualizado_em else None


def _registro_do_mes(proc, atualizado_em: str | None) -> dict:
    """
    Um processamento do painel → `valores_mensais[id][AAAA-MM]` do app.

    `situacao` vai explícita ("pago"/"lido") e não deduzida das etapas no
    app, por uma diferença de regra: no painel, etapa em ATENÇÃO conta como
    concluída (`Processamento.concluido`); no `andamento()` do app, só ok e
    pulado fecham. Sem o "pago" gravado, conta que o painel dá como paga
    viraria "lido" no relatório do portal. `recorrentesDoMes` respeita o
    campo quando ele vem.
    """
    reg: dict = {}
    valor = _centavos_ou_none(proc.valor)
    if valor is not None:
        reg["valor_centavos"] = valor
        reg["situacao"] = "pago" if proc.concluido else "lido"
    reg["nf"] = _texto(proc.numero_documento)
    reg["vencimento"] = _iso(proc.vencimento)
    # As naturezas escolhidas na etapa 3 só deste mês. Sem escolha, o app cai
    # na da conta — como o relatório do painel.
    if proc.centro_custo:
        reg["natureza1"] = proc.centro_custo
    if proc.natureza:
        reg["natureza2"] = proc.natureza
    etapas = _etapas(proc)
    if etapas:
        reg["etapas"] = etapas
    por_fora = _enviado_por_fora(proc, atualizado_em)
    if por_fora:
        reg["enviado_por_fora"] = por_fora
    if proc.concluido:
        quando = _quando_foi_despachada(proc)
        if quando:
            reg["concluida_em"] = quando.isoformat()
    return reg


# --------------------------------------------------------------------------- #
# Montagem da base
# --------------------------------------------------------------------------- #


def _recorrentes(registro) -> tuple[list[dict], dict[str, int]]:
    """
    As contas do `fornecedores.yaml` → recorrentes do app.

    O app usa id numérico; o painel, texto ("claro-spc"). O número é a
    posição no registro (1, 2, 3…), estável enquanto ninguém reordenar o
    YAML, e o id original vai em `id_painel` — é por ele que uma próxima
    importação (ou uma pessoa) acha a conta de volta.

    Todas vão, inclusive as desligadas (`ativo: false`): os meses passados
    em que elas valiam precisam do cadastro para aparecer no histórico.
    Quem decide o mês é `ativas_por_mes`, não o `ativo`.
    """
    lista, ids = [], {}
    for numero, conta in enumerate(registro, start=1):
        ids[conta.id] = numero
        aut = conta.autorizacao
        dia = conta.vencimento_dia
        try:
            dia = int(dia) if dia not in (None, "") else None
        except (TypeError, ValueError):
            dia = None
        if dia is not None and not 1 <= dia <= 31:
            dia = None
        lista.append({
            "id": numero,
            "id_painel": conta.id,
            # O nome de tela do painel (apelido, ou pasta — sub-unidade).
            "nome": conta.rotulo,
            # O relatório do painel usa o beneficiário da autorização como
            # FORNECEDOR/BENEFICIÁRIO; o do app usa `fornecedor`.
            "fornecedor": _texto(aut.beneficiario),
            "natureza1": _texto(aut.centro_custo),
            "natureza2": _texto(aut.natureza),
            "regional": _texto(aut.regional),
            "cooperativa": _texto(aut.cooperativa),
            "dia_vencimento": dia,
            "valor_estimado_centavos": _centavos_ou_none(conta.valor_estimado),
            "ativo": bool(conta.ativo),
            # O registro do painel não tem início nem fim: o que liga e
            # desliga conta por mês é `conta_do_mes` (→ ativas_por_mes).
            "inicio": None,
            "fim": None,
            "grupo": _texto(conta.email.grupo),
            "pagante": _texto(aut.pagante),
            "beneficiario": _texto(aut.beneficiario),
            "descricao": _texto(aut.descricao),
            "pasta": conta.pasta,
        })
    return lista, ids


def _valores_mensais(ids: dict[str, int], sem_par: dict) -> dict:
    """
    Todo processamento das contas do registro, mês a mês.

    Vão TODOS os meses com processamento, e não só os da lista de ativas:
    o palpite do mês sem fatura é "o último valor informado antes dele",
    procurado em qualquer mês (`estado.valores_anteriores`), e o app faz a
    mesma busca em `valores_mensais`. Cortar meses mudaria o palpite.

    Os `nr-<n>` (compras avulsas) não entram aqui: vão no `processo` do
    lançamento, como o app espera.
    """
    atualizados = {
        (l["conta_id"], l["competencia"]): l["atualizado_em"]
        for l in _linhas("SELECT conta_id, competencia, atualizado_em FROM processamento")
    }
    meses = [l["competencia"] for l in _linhas(
        "SELECT DISTINCT competencia FROM processamento ORDER BY competencia")]
    saida: dict[str, dict] = {}
    for mes in meses:
        try:
            comp = Competencia.de_texto(mes)
        except ValueError:
            sem_par.setdefault("competencia ilegível em processamento", set()).add(mes)
            continue
        for conta_id, proc in estado.carregar_competencia(comp).items():
            if conta_id.startswith(processo.PREFIXO_CONTA):
                continue
            numero = ids.get(conta_id)
            if numero is None:
                sem_par.setdefault("processamento de conta fora do registro", set()).add(conta_id)
                continue
            reg = _registro_do_mes(proc, atualizados.get((conta_id, mes)))
            if reg.get("valor_centavos") is None and not reg.get("etapas") \
                    and not reg.get("enviado_por_fora") and not reg["nf"] and not reg["vencimento"]:
                continue  # linha vazia: nada a levar
            saida.setdefault(str(numero), {})[str(comp)] = reg
    return saida


def _ativas_por_mes(ids: dict[str, int], sem_par: dict) -> dict:
    """
    `conta_do_mes` → `ativas_por_mes`. Só os meses configurados: a herança
    (mês novo repete o último configurado) é calculada pelos dois lados com
    a mesma regra, e gravá-la aqui a congelaria.
    """
    saida = {}
    for mes in sorted(estado.meses_configurados()):
        comp = Competencia.de_texto(mes)
        escolhidas = estado.contas_do_mes(comp)
        if escolhidas is None:  # só linhas inativas: o painel trata como não configurado
            continue
        fora = sorted(i for i in escolhidas if i not in ids)
        if fora:
            sem_par.setdefault("conta ativa no mês mas fora do registro", set()).update(
                f"{mes}:{i}" for i in fora)
        saida[str(comp)] = sorted(ids[i] for i in escolhidas if i in ids)
    return saida


def _lancamentos(sem_par: dict) -> list[dict]:
    """
    Lançamentos não recorrentes, cancelados inclusive (com `cancelado_em`):
    no painel nada é apagado, e o app também mostra o cancelado riscado.

    Quando o processo da autorização foi iniciado no painel, as etapas da
    conta `nr-<n>` vão em `processo.etapas`; NF e "emitida" saem do mesmo
    processamento, e regional/cooperativa da planilha gerada — exatamente
    de onde o relatório do painel tira essas colunas.
    """
    from automacao.orcamento import relatorio

    saida = []
    for l in sorted(lanc_mod.listar_lancamentos(incluir_cancelados=True), key=lambda x: x.id):
        autorizacao = {"emitida": False, "nf": "", "regional": "", "cooperativa": ""}
        item = {
            "id": l.id,
            "descricao": l.descricao,
            "beneficiario": l.beneficiario,
            "valor_centavos": l.valor_centavos,
            "data_compra": _iso(l.data_compra),
            "forma": l.forma,
            "parcelas": l.parcelas,
            "cartao_id": l.cartao_id,
            "vencimento": _iso(l.vencimento),
            # Copiada, não recalculada: o painel congela o mês da 1ª parcela
            # ao gravar, e recalcular pela regra de hoje poderia mover
            # compra antiga de mês.
            "primeira_competencia": str(l.primeira_competencia),
            "reserva_id": l.reserva_id,
            "pagante": l.pagante,
            "observacao": l.observacao,
            "natureza1": l.natureza1,
            "natureza2": l.natureza2,
            "autorizacao": autorizacao,
            "criado_por": l.criado_por,
            "criado_em": l.criado_em,
            "atualizado_em": l.atualizado_em,
            "cancelado_em": l.cancelado_em,
            "cancelado_por": l.cancelado_por or "",
            "motivo_cancelamento": l.motivo_cancelamento or "",
        }
        if l.processo_iniciado:
            proc = processo.processamento_de(l)
            # A natureza escolhida na etapa 3 vence a do lançamento, como no
            # relatório do painel (as duas andam juntas, mas não custa).
            if proc.centro_custo:
                item["natureza1"] = proc.centro_custo
            if proc.natureza:
                item["natureza2"] = proc.natureza
            autorizacao["emitida"] = bool(proc.concluido)
            autorizacao["nf"] = _texto(proc.numero_documento)
            autorizacao.update(_regional_cooperativa(l, proc, relatorio, sem_par))
            atualizado = next((r["atualizado_em"] for r in _linhas(
                "SELECT atualizado_em FROM processamento WHERE conta_id = ? AND competencia = ?",
                (processo.id_da_conta(l.id), str(l.processo_competencia)))), None)
            proc_app: dict = {"competencia": str(l.processo_competencia), "etapas": _etapas(proc)}
            por_fora = _enviado_por_fora(proc, atualizado)
            if por_fora:
                proc_app["enviado_por_fora"] = por_fora
            if proc.concluido:
                quando = _quando_foi_despachada(proc)
                if quando:
                    proc_app["concluida_em"] = quando.isoformat()
            item["processo"] = proc_app
        saida.append(item)
    return saida


def _regional_cooperativa(l, proc, relatorio, sem_par: dict) -> dict:
    """
    J26/J29 da autorização gerada — só leitura (openpyxl `read_only`,
    `data_only`), pela própria função do relatório do painel. Planilha que
    não abre não derruba a exportação: fica em branco e vai para o relato.
    """
    try:
        conta = processo.conta_de(l)
        xlsx = proc.xlsx if proc.xlsx and Path(proc.xlsx).is_file() else None
        if xlsx is None:
            publicada = (cfg.ambiente().destino_onedrive(conta, l.processo_competencia)
                         / f"{l.processo_nome}.xlsx")
            xlsx = publicada if publicada.is_file() else None
        campos = relatorio._campos_da_autorizacao(xlsx, conta.aba_autorizacao)
    except Exception as exc:  # noqa: BLE001
        sem_par.setdefault("regional/cooperativa não lidas da autorização", set()).add(
            f"lançamento {l.id}: {type(exc).__name__}")
        return {}
    if not campos:
        sem_par.setdefault("regional/cooperativa não lidas da autorização", set()).add(
            f"lançamento {l.id}: planilha ausente ou sem as células")
    return {k: campos[k] for k in ("regional", "cooperativa") if k in campos}


def _reservas() -> list[dict]:
    return [{
        "id": r.id,
        "descricao": r.descricao,
        "valor_centavos": r.valor_centavos,
        "inicio": str(r.inicio),
        "alvo": str(r.alvo),
        "observacao": r.observacao,
        "encerrada_em": str(r.encerrada_em) if r.encerrada_em else None,
        "criado_por": r.criado_por,
        "criado_em": r.criado_em,
        "cancelado_em": r.cancelado_em,
        "cancelado_por": r.cancelado_por or "",
    } for r in sorted(lanc_mod.listar_reservas(incluir_canceladas=True), key=lambda x: x.id)]


def _cartoes() -> list[dict]:
    # Só apelido e os 4 últimos: o número inteiro nunca esteve no painel.
    return [{"id": c.id, "apelido": c.apelido, "final": c.final, "ativo": c.ativo}
            for c in sorted(lanc_mod.listar_cartoes(incluir_inativos=True), key=lambda x: x.id)]


def _parametros() -> dict:
    """
    Parâmetros do sistema e e-mail, como a tela Configuração › Parâmetros mostra.

    Os moldes em branco no settings.yaml saem com o texto padrão do painel —
    é o que vale de fato hoje, e o portal não conhece as constantes do Python.
    """
    from automacao.entrega import email_outlook as eo

    amb = cfg.ambiente()
    cru = amb.bruto.get("caminhos") or {}

    def pessoas(chave: str) -> list[dict]:
        return [{"nome": _texto(p.get("nome")), "endereco": _texto(p.get("endereco"))}
                for p in (amb.email.get(chave) or []) if isinstance(p, dict)]

    try:
        janela = int(amb.outlook.get("janela_dias") or 0) or None
    except (TypeError, ValueError):
        janela = None
    return {
        "versao_modelo": 1,
        "observacao": "Parâmetros importados do painel do PC. Contém e-mails reais: não versionar.",
        "caminhos": {
            "onedrive": _texto(cru.get("onedrive")),
            "autorizacoes": _texto(cru.get("autorizacoes")),
            "planilha_contas": _texto(cru.get("planilha_contas")),
        },
        "email": {
            "para": pessoas("para"),
            "copia": pessoas("copia"),
            "assunto": eo._molde(amb, "assunto", eo.ASSUNTO_PADRAO),
            "corpo": eo._molde(amb, "corpo", eo.CORPO_PADRAO),
            "corpo_agrupado": eo._molde(amb, "corpo_agrupado", eo.CORPO_AGRUPADO_PADRAO),
            "assinatura_empresa": eo.empresa_da_assinatura(amb),
            "assinatura": _assinatura_global(eo, amb),
        },
        "outlook": {"janela_dias": janela},
        "pdf": {"ordem": [str(x) for x in (amb.pdf.get("ordem") or [])]},
        "checklist": {"cor_enviado": _texto(amb.checklist.get("cor_enviado"))},
    }


def _assinatura_global(eo, amb) -> dict:
    """
    Telefone geral, site, endereço e logo da assinatura (`email.assinatura`).

    A logo vai como data URL: no portal ela mora dentro do documento de
    parâmetros, no volume do servidor, e não no GitHub.
    """
    import base64

    g = eo.globais_da_assinatura(amb)
    logo = ""
    if g["logo_caminho"]:
        caminho = Path(g["logo_caminho"])
        tipo = "image/jpeg" if caminho.suffix.lower() in (".jpg", ".jpeg") else "image/png"
        logo = f"data:{tipo};base64," + base64.b64encode(caminho.read_bytes()).decode("ascii")
    return {
        "telefone_geral": g["telefone_geral"],
        "site": g["site"],
        "endereco": g["endereco"],
        "logo": logo,
        "html": bool(g["html"]),
    }


def _email_pessoas() -> dict:
    """
    Função, setor e molde pessoal de cada usuário do painel, pelo e-mail.

    No portal isso fica na base (cada um edita o seu em Configuração ›
    E-mail), e a ligação com a pessoa é o e-mail do cadastro do portal.
    Só lê o usuarios.yaml — senha e grupo não saem daqui.
    """
    from automacao.acesso import usuarios as us

    saida = {}
    for u in us.carregar():
        if not (u.funcao or u.setor or u.corpo_email or u.telefone):
            continue
        saida[us.normalizar_email(u.email)] = {
            "nome": u.nome, "funcao": u.funcao, "setor": u.setor,
            "telefone": u.telefone, "corpo": u.corpo_email}
    return saida


def _proximo(tabela: str, ids: list[int]) -> int:
    """
    Max(id, sqlite_sequence) + 1: o AUTOINCREMENT do painel nunca reusa
    número, e o app também não deve — um id reusado faria um lançamento
    novo do portal se confundir com um antigo do painel.
    """
    seq = next((int(l["seq"]) for l in _linhas(
        "SELECT seq FROM sqlite_sequence WHERE name = ?", (tabela,))), 0)
    return max([seq, *ids]) + 1


def montar_base() -> tuple[dict, dict]:
    sem_par: dict[str, set] = {}
    registro = cfg.contas()
    recorrentes, ids = _recorrentes(registro)
    cartoes, reservas, lancamentos = _cartoes(), _reservas(), _lancamentos(sem_par)
    hoje = datetime.now().isoformat(timespec="seconds")
    base = {
        "versao_modelo": 2,
        "observacao": (f"Base importada do painel do PC (Automação Financeira) em {hoje}. "
                       "Contém dados reais: não versionar."),
        "proximo_id": {
            "cartao": _proximo("cartao", [c["id"] for c in cartoes]),
            # O app não numera natureza (é lista de nomes); fica no 1 como na base vazia.
            "natureza": 1,
            "recorrente": len(recorrentes) + 1,
            "lancamento": _proximo("lancamento", [l["id"] for l in lancamentos]),
            "reserva": _proximo("reserva", [r["id"] for r in reservas]),
        },
        "naturezas": [{"natureza1": g.nome, "natureza2": list(g.itens)} for g in nat_mod.listar()],
        "cartoes": cartoes,
        "recorrentes": recorrentes,
        "valores_mensais": _valores_mensais(ids, sem_par),
        "reservas": reservas,
        "lancamentos": lancamentos,
        # `nome_na_planilha` não existe no app; vai junto (o app ignora campo
        # a mais) para não perder a grafia antiga que o painel usa no VLOOKUP.
        "pagantes": [{"nome": p.nome, "cnpj": p.cnpj or "", "banco": p.banco or "",
                      "agencia": p.agencia or "", "conta": p.conta or "",
                      "nome_na_planilha": p.nome_na_planilha or ""} for p in cfg.pagantes()],
        "beneficiarios": [{"nome": b.nome, "cnpj": b.cnpj or "", "contato": b.contato or "",
                           "telefone": b.telefone or "", "banco": b.banco or "",
                           "agencia": b.agencia or "", "conta": b.conta or ""}
                          for b in cfg.beneficiarios()],
        "ativas_por_mes": _ativas_por_mes(ids, sem_par),
        "email_pessoas": _email_pessoas(),
    }
    return base, sem_par


# --------------------------------------------------------------------------- #
# Conferência dos totais: painel × regra do app sobre o JSON
# --------------------------------------------------------------------------- #


def _recorrentes_pela_regra_do_app(base: dict, m: str) -> int:
    """
    `recorrentesDoMes` de regras.js, só a soma — para conferir sem node.
    (Conferir também com o próprio regras.js é melhor; esta é a rede de baixo.)
    """
    porm = base["ativas_por_mes"]
    if m in porm:
        ativas = set(porm[m])
    else:
        antes = sorted(k for k in porm if k < m)
        ativas = (set(porm[antes[-1]]) if antes else
                  {c["id"] for c in base["recorrentes"] if c["ativo"] is not False
                   and (not c["inicio"] or c["inicio"] <= m) and (not c["fim"] or m <= c["fim"])})
    total = 0
    for c in base["recorrentes"]:
        if c["id"] not in ativas:
            continue
        por_mes = base["valores_mensais"].get(str(c["id"]), {})
        doMes = por_mes.get(m)
        if doMes and doMes.get("valor_centavos") is not None:
            total += doMes["valor_centavos"]
            continue
        anteriores = sorted(k for k, v in por_mes.items() if k < m and v.get("valor_centavos") is not None)
        if anteriores:
            total += por_mes[anteriores[-1]]["valor_centavos"]
        else:
            total += c["valor_estimado_centavos"] or 0
    return total


def _comparar(rotulo: str, painel: int, app: int) -> str:
    if painel == app:
        return f"{rotulo}: bate"
    pct = (abs(app - painel) / painel * 100) if painel else float("inf")
    return f"{rotulo}: NÃO bate (diferença de {pct:.2f}%)"


def conferir(base: dict, meses: int = 3) -> list[str]:
    hoje = Competencia.atual()
    inicio = hoje.somar(-(meses - 1))
    linhas = []
    for mes in previsao.montar(inicio, meses):
        m = str(mes.competencia)
        linhas.append(_comparar(f"{m} recorrentes", mes.total_recorrentes,
                                _recorrentes_pela_regra_do_app(base, m)))
    return linhas


def totais_do_painel(inicio: Competencia, quantos: int) -> list[dict]:
    """Os totais da previsão do painel, para a conferência com o regras.js."""
    return [{
        "competencia": str(m.competencia),
        "total_recorrentes": m.total_recorrentes,
        "recorrentes_previstos": m.recorrentes_previstos,
        "recorrentes_sem_valor": m.recorrentes_sem_valor,
        "total_nao_recorrentes": m.total_nao_recorrentes,
        "coberto_por_reserva": m.coberto_por_reserva,
        "total_aportes": m.total_aportes,
        "total": m.total,
        "itens": len(m.recorrentes),
        "pagos": sum(1 for i in m.recorrentes if i.situacao == "pago"),
        "lidos": sum(1 for i in m.recorrentes if i.situacao == "lido"),
    } for m in previsao.montar(inicio, quantos)]


# --------------------------------------------------------------------------- #


def main(argv: list[str]) -> int:
    # Saída redirecionada (Git Bash, arquivo de log) sai em cp1252 no Windows
    # e os acentos viram "�". No console de verdade o Python já usa Unicode.
    if not sys.stdout.isatty():
        try:
            sys.stdout.reconfigure(encoding="utf-8")  # type: ignore[attr-defined]
        except (AttributeError, ValueError):
            pass
    saida =Path(argv[1]).resolve() if len(argv) > 1 else SAIDA_PADRAO
    antes = {p: _impressao(p) for p in _protegidos()}

    base, sem_par = montar_base()

    saida.parent.mkdir(parents=True, exist_ok=True)
    saida.write_text(json.dumps(base, ensure_ascii=False, indent=1), encoding="utf-8")

    arq_param = saida.parent / SAIDA_PARAMETROS
    param = _parametros()
    arq_param.write_text(json.dumps(param, ensure_ascii=False, indent=1), encoding="utf-8")

    print(f"Base gravada em {saida}")
    print(f"Parâmetros gravados em {arq_param}")
    print(f"  e-mail: {len(param['email']['para'])} em Para, {len(param['email']['copia'])} em Cópia; "
          f"assinaturas pessoais: {len(base['email_pessoas'])}")
    print("Contagens:")
    print(f"  recorrentes ............ {len(base['recorrentes'])} "
          f"({sum(1 for c in base['recorrentes'] if c['ativo'])} ativas no cadastro)")
    print(f"  ativas_por_mes ......... " + ", ".join(
        f"{m}: {len(v)}" for m, v in base["ativas_por_mes"].items()))
    print(f"  valores_mensais ........ {sum(len(v) for v in base['valores_mensais'].values())} "
          f"registros em {len(base['valores_mensais'])} contas")
    print(f"  lançamentos ............ {len(base['lancamentos'])} "
          f"({sum(1 for l in base['lancamentos'] if l['cancelado_em'])} cancelados, "
          f"{sum(1 for l in base['lancamentos'] if 'processo' in l)} com processo)")
    print(f"  reservas ............... {len(base['reservas'])} "
          f"({sum(1 for r in base['reservas'] if r['cancelado_em'])} canceladas)")
    print(f"  cartões ................ {len(base['cartoes'])}")
    print(f"  naturezas (grupos) ..... {len(base['naturezas'])}")
    print(f"  pagantes ............... {len(base['pagantes'])}")
    print(f"  beneficiários .......... {len(base['beneficiarios'])}")

    print("Conferência de totais (previsão do painel × regra do app sobre o JSON):")
    for linha in conferir(base):
        print("  " + linha)

    if sem_par:
        print("Sem correspondência:")
        for motivo, itens in sem_par.items():
            print(f"  {motivo}: {len(itens)}")

    depois = {p: _impressao(p) for p in _protegidos()}
    mudou = [p.name for p in antes if antes[p] != depois[p]]
    print("Somente leitura: " + ("OK — banco e config/*.yaml idênticos ao início"
                                 if not mudou else f"ATENÇÃO, mudaram: {mudou}"))
    return 1 if mudou else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
