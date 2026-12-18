"""
E-mail de autorização, pelo Outlook clássico (COM).

Regras deste módulo:

* **O envio direto NÃO funciona nesta máquina, e o motivo importa.** O COM
  só conversa com o Outlook **clássico**. Aqui quem fica aberto é o Outlook
  **novo** (`olk`), que tem armazenamento próprio; o clássico é iniciado sem
  janela pela automação. Nesse arranjo o `Send()` apenas move a mensagem para
  a *Caixa de Saída* do perfil clássico, e ninguém esvazia essa fila: o
  processo headless morre antes de transmitir e o Outlook novo nem enxerga
  aquela pasta. Testado em 02/09/2026 — cinco mensagens ficaram paradas e o
  painel dizia "enviado". Por isso `email.enviar_automaticamente` está em
  `false` e a etapa volta a só rascunhar. Despacho de verdade exigiria
  Microsoft Graph, que é outro projeto.
* **O rascunho tem o mesmo problema, em menor grau.** O `Save()` grava no
  `.ost` (cache local) do perfil clássico; quem leva ao servidor é o próprio
  clássico, e o processo sem janela fechava segundos depois — o rascunho
  nunca chegava ao Outlook novo, que só lê do servidor. Visto em 01/10/2026:
  o painel dizia "rascunho salvo" e os Rascunhos do novo estavam vazios.
  Por isso `_segurar_para_sincronizar` mantém o clássico de pé por
  `email.segundos_para_sincronizar` (90 s) numa thread, sem prender a tela.
* **Nunca abrir a janela do clássico.** Era o `Display()` do rascunho: o
  usuário clicava Enviar ali, a mensagem ia para a Caixa de Saída do clássico
  e morria junto com o processo. Assim se acumularam 27 e-mails de fatura
  entre 31/08 e 01/10 que nunca saíram. Quem envia é o Outlook novo.
* **Se alguém religar o flag, a mentira não passa.** `_montar_mensagem`
  confere se a mensagem saiu da Caixa de Saída e, se não saiu, a etapa termina
  em ERRO dizendo exatamente isso — em vez de anunciar um envio que não
  aconteceu.
* **Simulação sempre vence.** Com `seguranca.simulacao: true` a mensagem é
  rascunhada mesmo que o envio esteja ligado. Modo de teste não fala com
  gente de fora.
* **Enviar é irreversível.** Não existe "desenviar". Por isso o despacho é
  guardado no banco (`email_enviado`/`enviado_em`) e a etapa se recusa a
  repetir — ver `etapa_email` no orquestrador. Rascunho duplicado é chateação;
  e-mail duplicado para o financeiro é retrabalho de outra pessoa.
* **Toda chamada COM é posicional.** O pywin32 em *late binding* descarta
  argumentos nomeados em silêncio — `Copy(After=x)` já virou `Copy()` neste
  projeto e apagou uma aba. Por isso é `Attachments.Add(caminho)` e nunca
  `Attachments.Add(Source=caminho)`.
* **`previa()` não toca no Outlook.** O painel monta a prévia a cada
  carregamento de página; acordar o COM ali travaria a interface. Prévia é
  texto puro; COM só em `criar_rascunho*()`.

Dois formatos de mensagem:

* **Individual** — `previa()` / `criar_rascunho()`: uma conta, um PDF anexo.
* **Agrupado** — `previa_agrupada()` / `criar_rascunho_agrupado()`: várias
  contas do mesmo fornecedor num único e-mail, **um anexo por fatura**. Foi a
  decisão do usuário para o fornecedor que tem quatro faturas por mês, uma
  por serviço contratado: um e-mail só, quatro PDFs separados — nada de
  mesclar tudo num arquivo, nada de quatro e-mails.
"""

from __future__ import annotations

import logging
import re
import shutil
import threading
import time
from contextlib import contextmanager
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any, Iterator, Sequence

from automacao.nucleo.config import RAIZ_PROJETO, Ambiente, ambiente
from automacao.nucleo.modelos import Competencia, Conta, Etapa, ResultadoEtapa, Situacao

# Texto longo e já revisado: reaproveitado em vez de reescrito.
from automacao.coleta.outlook import MENSAGEM_SEM_OUTLOOK

log = logging.getLogger("automacao.entrega.email_outlook")

__all__ = [
    "ErroEmail",
    "previa",
    "previa_agrupada",
    "criar_rascunho",
    "criar_rascunho_agrupado",
    "empresa_da_assinatura",
    "assinatura_de",
    "globais_da_assinatura",
    "html_da_assinatura",
    "Assinatura",
    "montar_corpo",
    "formatar_valor",
    "formatar_data",
    "LIMITE_ANEXOS_MB",
]

# Constantes do modelo de objetos do Outlook.
ITEM_DE_EMAIL = 0        # olMailItem
PASTA_CAIXA_DE_SAIDA = 4  # olFolderOutbox

#: Quanto tempo o Outlook clássico fica de pé depois de salvar o rascunho, para
#: o cache subir ao servidor. Em 01/10/2026 um minuto e pouco bastou; 90 s dá
#: folga para o clássico, recém-acordado, terminar de conectar.
SEGUNDOS_PARA_SINCRONIZAR_PADRAO = 90

# Teto prático de anexos por mensagem no Exchange corporativo. Acima disso o
# servidor recusa na hora do envio — e o usuário só descobre depois de clicar.
LIMITE_ANEXOS_MB = 20.0
LIMITE_ANEXOS_BYTES = int(LIMITE_ANEXOS_MB * 1024 * 1024)

# Usados quando o settings.yaml não traz o molde correspondente.
ASSUNTO_PADRAO = "Fatura {empresa}"
TRECHO_CIDADE_PADRAO = " — unidade {cidade}"

CORPO_PADRAO = """\
Boa tarde.

Segue em anexo a autorização de pagamento referente à fatura da {empresa}{trecho_cidade}, competência {competencia_extenso}.

Vencimento: {vencimento}
Valor: {valor}

Qualquer dúvida, estou à disposição.

Atenciosamente,
"""

CORPO_AGRUPADO_PADRAO = """\
Boa tarde.

Seguem em anexo as autorizações de pagamento referentes às faturas da {empresa}, competência {competencia_extenso}. Cada fatura vai em um anexo separado:

{lista_faturas}

Valor total: {valor_total}

Qualquer dúvida, estou à disposição.

Atenciosamente,
"""

# Como não temos o dado, é isso que aparece no lugar do valor/vencimento.
A_CONFIRMAR = "(a confirmar)"


class ErroEmail(RuntimeError):
    """Não foi possível preparar ou rascunhar a mensagem."""


# --------------------------------------------------------------------------- #
# Formatação
# --------------------------------------------------------------------------- #


def formatar_valor(valor: float | int | str | None) -> str:
    """`1234.56` vira `'R$ 1.234,56'`. Sem valor, devolve `'(a confirmar)'`."""
    if valor is None or valor == "":
        return A_CONFIRMAR
    try:
        numero = float(valor)
    except (TypeError, ValueError):
        return str(valor)
    # Formata no padrão americano e troca os separadores de uma vez só.
    americano = f"{numero:,.2f}"
    return "R$ " + americano.replace(",", "\x00").replace(".", ",").replace("\x00", ".")


def formatar_data(quando: date | datetime | str | None) -> str:
    """Qualquer data vira `'dd/mm/aaaa'`. Sem data, devolve `'(a confirmar)'`."""
    if quando in (None, ""):
        return A_CONFIRMAR
    if isinstance(quando, datetime):
        return quando.strftime("%d/%m/%Y")
    if isinstance(quando, date):
        return quando.strftime("%d/%m/%Y")
    texto = str(quando).strip()
    for molde in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(texto, molde).strftime("%d/%m/%Y")
        except ValueError:
            continue
    return texto


class _Valores(dict):
    """Dicionário de placeholders que não explode com chave desconhecida."""

    def __missing__(self, chave: str) -> str:
        log.warning("placeholder {%s} não existe neste molde de e-mail", chave)
        return "{" + chave + "}"


def _preencher(molde: str, **valores: Any) -> str:
    """`str.format` tolerante: molde com placeholder errado não derruba o painel."""
    try:
        return molde.format_map(_Valores(valores))
    except (IndexError, ValueError) as exc:
        log.warning("molde de e-mail malformado (%s) — usando o texto cru", exc)
        return molde


def montar_corpo(molde: str, assinatura: str = "", **valores: Any) -> str:
    """
    Preenche o molde e garante a assinatura no fim — uma vez só.

    Três situações, e as três precisam sair certas:

    * o molde traz `{assinatura}` — `_preencher` já colocou no lugar escolhido
      por quem escreveu o texto, e não há o que acrescentar;
    * o molde não traz (é o caso de todo `settings.yaml` escrito antes da tela
      de Configuração › E-mail) — o bloco entra no fim, separado por uma linha
      em branco;
    * o molde já termina com a assinatura **digitada à mão** — foi assim que o
      settings.yaml de produção nasceu, com as três linhas batidas no texto.
      Acrescentar de novo sairia duplicado no e-mail do fornecedor.

    O `rstrip` no fim não é cosmético: os moldes em uso terminam em
    "Atenciosamente," seguido de linhas em branco, e uma assinatura três
    linhas abaixo do resto parece anexo de outra mensagem. Sem assinatura
    nenhuma, essas linhas também não podem sobrar.
    """
    texto = _preencher(molde, assinatura=assinatura, **valores)
    if "{assinatura}" in molde:
        return texto

    limpo = texto.rstrip()
    bloco = (assinatura or "").strip()
    if not bloco or limpo.endswith(bloco):
        return limpo + "\n"
    return f"{limpo}\n\n{bloco}\n"


# --------------------------------------------------------------------------- #
# Destinatários e moldes, lidos de `ambiente().email`
# --------------------------------------------------------------------------- #


def _pessoas(bruto: Any) -> list[tuple[str, str]]:
    """
    Normaliza o bloco `email.para` / `email.copia` para `[(nome, endereço)]`.

    Aceita as três formas que já apareceram na configuração: lista de
    dicionários `{nome, endereco}`, lista de strings e string única.
    """
    if not bruto:
        return []
    if isinstance(bruto, str):
        bruto = [bruto]
    pessoas: list[tuple[str, str]] = []
    for item in bruto:
        if isinstance(item, dict):
            endereco = str(item.get("endereco") or item.get("email") or "").strip()
            nome = str(item.get("nome") or "").strip()
        else:
            endereco, nome = str(item).strip(), ""
        if endereco:
            pessoas.append((nome, endereco))
    return pessoas


def _para_humano(pessoas: Sequence[tuple[str, str]]) -> str:
    """`'Fulana de Tal <fulana@exemplo.com.br>'` — é o que o painel mostra."""
    return "; ".join(f"{n} <{e}>" if n else e for n, e in pessoas) or "(ninguém configurado)"


def _para_outlook(pessoas: Sequence[tuple[str, str]]) -> str:
    """Só os endereços, como o campo `To`/`CC` do Outlook espera."""
    return "; ".join(e for _n, e in pessoas)


def _molde(amb: Ambiente, chave: str, padrao: str) -> str:
    bruto = amb.email.get(chave)
    return str(bruto) if bruto else padrao


def _molde_do_corpo(amb: Ambiente, chave: str, padrao: str, pessoal: str) -> str:
    """
    Qual texto vale: o da pessoa, o do settings.yaml ou a constante.

    O molde pessoal (Configuração › E-mail) vence o global porque foi escrito
    depois e por quem vai assinar. Em branco não é escolha — é campo que
    ninguém preencheu —, então cai no global.
    """
    if (pessoal or "").strip():
        return pessoal
    return _molde(amb, chave, padrao)


def duplicaria_assinatura(molde: str, assinatura: str) -> bool:
    """
    Se este molde faria o nome de quem assina sair **duas vezes**.

    Existe porque o `settings.yaml` em uso nasceu assim: as três linhas da
    assinatura digitadas dentro do `email.corpo`, antes de haver tela para
    isto. Com função e setor ainda em branco no cadastro, a assinatura montada
    fica *parecida mas não igual* à digitada — a guarda de `montar_corpo` não
    reconhece, o bloco é acrescentado abaixo, e o fornecedor recebe o nome nas
    duas pontas. Só se vê no rascunho, que já é tarde.

    Não conserta nada sozinha: a tela avisa e quem escreveu o texto decide. Os
    três casos em que devolve `False` são os que já saem certos — molde com
    `{assinatura}`, molde que termina exatamente no bloco (aí `montar_corpo`
    não acrescenta) e molde sem assinatura nenhuma.

    O nome é procurado só nas últimas linhas: citado no meio, é assunto da
    mensagem, não assinatura.
    """
    bloco = (assinatura or "").strip()
    if not molde or not bloco or "{assinatura}" in molde:
        return False
    limpo = molde.rstrip()
    if limpo.endswith(bloco):
        return False
    nome = bloco.splitlines()[0].strip()
    return bool(nome) and nome in [l.strip() for l in limpo.splitlines()[-4:]]


def empresa_da_assinatura(amb: Ambiente) -> str:
    """
    Nome da empresa que fecha a assinatura, de `email.assinatura_empresa`.

    Global de propósito: a empresa é a mesma para todo mundo que usa o painel,
    e deixar cada um digitar o nome produziria três grafias diferentes saindo
    para o mesmo fornecedor.
    """
    return str(amb.email.get("assinatura_empresa") or "").strip()


# --------------------------------------------------------------------------- #
# Assinatura formatada (logo, ícones) — o bloco `email.assinatura`
# --------------------------------------------------------------------------- #

#: Ícones genéricos (telefone, site, endereço) desenhados em vermelho sobre
#: branco. Ficam em painel/static para a tela de E-mail mostrar a mesma prévia
#: que sai no Outlook.
DIR_ICONES_ASSINATURA = RAIZ_PROJETO / "painel" / "static" / "assinatura"
ICONES_ASSINATURA = ("telefone", "site", "endereco")
LOGO_ASSINATURA_PADRAO = "dados/assinatura/logo.png"
COR_DESTAQUE_ASSINATURA = "#c81e2d"

# PR_ATTACH_CONTENT_ID e PR_ATTACHMENT_HIDDEN: o primeiro liga o anexo ao
# `cid:` do HTML; o segundo tira a imagem da lista de anexos, senão o
# fornecedor vê "logo.png" ao lado da autorização e acha que é documento.
_PROP_CONTENT_ID = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"
_PROP_ANEXO_OCULTO = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"


class Assinatura(str):
    """
    O texto da assinatura, carregando junto os dados da versão formatada.

    É `str` de propósito: a assinatura já atravessa prévia, orquestrador e
    rascunho como texto, e trocar o tipo em todos esses pontos seria mexer no
    que funciona. Quem sabe usar (`criar_rascunho`) lê `.dados`; o resto vê
    o mesmo texto de sempre.
    """

    dados: dict

    def __new__(cls, texto: str, dados: dict | None = None) -> "Assinatura":
        obj = super().__new__(cls, texto)
        obj.dados = dict(dados or {})
        return obj


def globais_da_assinatura(amb: Ambiente | None = None) -> dict:
    """
    O que é igual para todo mundo: empresa, telefone geral, site, endereço e logo.

    Mora em `email.assinatura` no settings.yaml (o nome da empresa continua em
    `email.assinatura_empresa`, onde já estava). Só o administrador altera,
    pela tela de E-mail.
    """
    amb = amb or ambiente()
    bloco = amb.email.get("assinatura")
    bloco = bloco if isinstance(bloco, dict) else {}
    logo = str(bloco.get("logo") or LOGO_ASSINATURA_PADRAO).strip()
    caminho_logo = Path(logo) if Path(logo).is_absolute() else RAIZ_PROJETO / logo
    return {
        "empresa": empresa_da_assinatura(amb),
        "telefone_geral": str(bloco.get("telefone_geral") or "").strip(),
        "site": str(bloco.get("site") or "").strip(),
        "endereco": str(bloco.get("endereco") or "").strip(),
        "logo": logo,
        "logo_caminho": caminho_logo if caminho_logo.is_file() else None,
        # Ligado por padrão: foi pedido assim. `false` volta ao texto puro.
        "html": bloco.get("html", True) is not False,
    }


def assinatura_de(usuario: Any, amb: Ambiente | None = None) -> Assinatura:
    """
    A assinatura de quem está logado, em texto e com os dados da versão HTML.

    Junta o pessoal (nome, função, setor, telefone do setor) com o global
    (`globais_da_assinatura`). Sem usuário, devolve assinatura vazia — o
    corpo sai sem assinatura, como antes.
    """
    from automacao.acesso import usuarios as _usuarios  # evita ciclo na importação

    g = globais_da_assinatura(amb)
    texto = _usuarios.assinatura_de(
        usuario,
        g["empresa"],
        telefone_geral=g["telefone_geral"],
        site=g["site"],
        endereco=g["endereco"],
    )
    if not texto:
        return Assinatura("")
    dados = {
        **g,
        "nome": str(getattr(usuario, "rotulo", "") or "").strip(),
        "funcao": str(getattr(usuario, "funcao", "") or "").strip(),
        "setor": str(getattr(usuario, "setor", "") or "").strip(),
        "telefone": str(getattr(usuario, "telefone", "") or "").strip(),
    }
    return Assinatura(texto, dados)


def _href_do_site(site: str) -> str:
    return site if site.lower().startswith(("http://", "https://")) else f"https://{site}"


def html_da_assinatura(dados: dict, fonte: Any) -> str:
    """
    A assinatura em HTML de e-mail: logo numa caixa branca à esquerda, uma
    barra vermelha, e à direita nome, função, área e as linhas com ícone.

    A caixa branca atrás da logo é o ponto: a logo é PNG transparente com
    letras escuras, e no modo escuro do Outlook ela sumia no fundo preto.

    Tabela e estilo inline porque o Outlook clássico desenha HTML com o motor
    do Word: `div` com flex, CSS em `<style>` e `border-radius` são ignorados.

    Args:
        dados: `Assinatura.dados`.
        fonte: `fonte(nome) -> src` da imagem — `cid:...` no Outlook, URL na
            prévia do painel. `nome` é "logo" ou um de `ICONES_ASSINATURA`.
    """
    import html as _html

    def e(texto: str) -> str:
        return _html.escape(texto or "", quote=True)

    nome, funcao, setor, empresa = (dados.get(k, "") for k in ("nome", "funcao", "setor", "empresa"))
    telefones = " | ".join(p for p in (dados.get("telefone_geral", ""), dados.get("telefone", "")) if p)
    site, endereco = dados.get("site", ""), dados.get("endereco", "")
    area = " | ".join(p for p in (setor, empresa) if p)

    texto_base = "font-family:'Segoe UI',Calibri,Arial,sans-serif;font-size:10pt;color:#333333;"
    linhas = []
    if nome:
        linhas.append(f'<div style="{texto_base}font-size:12pt;font-weight:bold;color:#222222;">{e(nome)}</div>')
    if funcao:
        linhas.append(f'<div style="{texto_base}">{e(funcao)}</div>')
    if area:
        linhas.append(f'<div style="{texto_base}">{e(area)}</div>')

    contatos = []
    for icone, conteudo in (
        ("telefone", e(telefones)),
        ("site", f'<a href="{e(_href_do_site(site))}" style="color:#333333;text-decoration:none;">{e(site)}</a>' if site else ""),
        ("endereco", e(endereco)),
    ):
        if not conteudo:
            continue
        contatos.append(
            '<tr>'
            f'<td style="padding:2px 6px 2px 0;vertical-align:middle;">'
            f'<img src="{e(fonte(icone))}" width="14" height="14" alt="" style="display:block;border:0;"></td>'
            f'<td style="{texto_base}padding:2px 0;vertical-align:middle;">{conteudo}</td>'
            '</tr>'
        )
    if contatos:
        linhas.append(
            '<table cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;margin-top:6px;">'
            + "".join(contatos) + "</table>"
        )

    logo = ""
    if dados.get("logo_caminho") or dados.get("logo_src"):
        logo = (
            '<td style="padding:0 14px 0 0;vertical-align:middle;">'
            '<table cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;">'
            '<tr><td bgcolor="#ffffff" style="background:#ffffff;padding:8px 10px;border:1px solid #e6e6e6;">'
            f'<img src="{e(fonte("logo"))}" width="96" height="72" alt="" style="display:block;border:0;">'
            '</td></tr></table></td>'
        )

    return (
        '<table cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;">'
        f'<tr>{logo}'
        f'<td style="border-left:2px solid {COR_DESTAQUE_ASSINATURA};padding:0 0 0 14px;vertical-align:middle;">'
        + "".join(linhas)
        + "</td></tr></table>"
    )


def _imagens_da_assinatura(dados: dict) -> list[tuple[str, Path]]:
    """`[(nome, caminho)]` das imagens que o HTML vai referenciar por `cid:`."""
    imagens: list[tuple[str, Path]] = []
    if dados.get("logo_caminho"):
        imagens.append(("logo", Path(dados["logo_caminho"])))
    for icone in ICONES_ASSINATURA:
        caminho = DIR_ICONES_ASSINATURA / f"{icone}.png"
        if caminho.is_file():
            imagens.append((icone, caminho))
    return imagens


def _cid(nome: str) -> str:
    return f"assinatura-{nome}"


def corpo_em_html(corpo: str, assinatura: Any) -> tuple[str, list[tuple[str, Path]]] | None:
    """
    O corpo do e-mail em HTML, com a assinatura de texto trocada pela formatada.

    Devolve `None` quando a mensagem deve sair como texto puro, como sempre
    saiu: assinatura sem dados (usuário não logado), HTML desligado em
    `email.assinatura.html`, ou corpo editado sem a assinatura dentro — aí
    quem tirou a assinatura tirou de propósito, e não cabe recolocá-la.

    Procura a ÚLTIMA ocorrência do bloco: o molde pode trazer `{assinatura}`
    no meio do texto, com algo escrito depois, e isso tem que ficar onde está.
    """
    import html as _html

    dados = getattr(assinatura, "dados", None)
    bloco = str(assinatura or "").strip()
    if not dados or not dados.get("html") or not bloco:
        return None

    texto = (corpo or "").replace("\r\n", "\n")
    pos = texto.rfind(bloco)
    if pos < 0:
        return None

    antes, depois = texto[:pos], texto[pos + len(bloco):]

    def paragrafos(trecho: str) -> str:
        return _html.escape(trecho).replace("\n", "<br>\n")

    imagens = _imagens_da_assinatura(dados)
    estilo = 'font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#222222;'
    # Uma linha em branco entre o "Atenciosamente," e o bloco, como no texto.
    antes_html = f'<div style="{estilo}">{paragrafos(antes.rstrip())}<br><br></div>' if antes.strip() else ""
    depois_html = f'<div style="{estilo}"><br>{paragrafos(depois.strip())}</div>' if depois.strip() else ""
    html = (
        "<html><body>"
        + antes_html
        + html_da_assinatura(dados, lambda nome: f"cid:{_cid(nome)}")
        + depois_html
        + "</body></html>"
    )
    return html, [(_cid(nome), caminho) for nome, caminho in imagens]


def _trecho_cidade(conta: Conta, amb: Ambiente) -> str:
    """
    Complemento do assunto/corpo com a cidade atendida.

    Só existe para operadora (`conta.email.eh_operadora`), porque só nela a
    mesma empresa manda várias faturas e a cidade é o que diferencia uma da
    outra. Para as demais, string vazia — o molde tem que continuar legível.
    """
    if not conta.email.eh_operadora:
        return ""
    cidade = (conta.email.cidade or "").strip()
    if not cidade:
        log.warning(
            "conta %r está marcada como operadora mas não tem 'email.cidade' — "
            "o e-mail vai sair sem a unidade no texto",
            conta.id,
        )
        return ""
    return _preencher(_molde(amb, "trecho_cidade_operadora", TRECHO_CIDADE_PADRAO), cidade=cidade)


def deve_enviar(amb: Ambiente) -> bool:
    """
    Se esta mensagem sai agora ou fica em Rascunhos.

    Duas condições, e a simulação tem a última palavra: ninguém liga o modo de
    teste esperando que ele converse com o financeiro.
    """
    pedido = bool(amb.email.get("enviar_automaticamente"))
    if pedido and amb.simulando:
        log.warning(
            "envio automático está ligado, mas a simulação também — a mensagem "
            "vai ficar em Rascunhos. Desligue seguranca.simulacao para despachar."
        )
        return False
    return pedido


# --------------------------------------------------------------------------- #
# Prévia individual
# --------------------------------------------------------------------------- #


def previa(
    conta: Conta,
    competencia: Competencia,
    *,
    valor: float | None,
    vencimento: date | None,
    ambiente_: Ambiente | None = None,
    para: str | None = None,
    copia: str | None = None,
    assunto: str | None = None,
    corpo: str | None = None,
    assinatura: str = "",
    corpo_pessoal: str = "",
) -> dict:
    """
    Monta o texto do e-mail sem encostar no Outlook.

    O painel chama isto a cada carregamento de página da conta, então tem que
    ser barato e nunca falhar: é só leitura de configuração e formatação.

    Args:
        conta: conta cuja fatura será enviada.
        competencia: mês de referência.
        valor: valor da fatura; `None` vira "(a confirmar)" no texto.
        vencimento: data de vencimento; `None` vira "(a confirmar)".
        ambiente_: ambiente já carregado (útil em teste).
        para: destinatários digitados no painel, no formato
            `'Nome <a@b>; c@d'`. Substituem o bloco `email.para` só nesta
            mensagem — a configuração não é alterada.
        copia: idem, para o campo de cópia. String vazia tira todo mundo.
        assunto: assunto digitado, no lugar do molde.
        corpo: texto digitado, no lugar do molde. Sai exatamente como veio: já
            foi mostrado na prévia com a assinatura dentro, e acrescentá-la de
            novo passaria por cima de quem a tirou de propósito.
        assinatura: bloco de três linhas de quem está logado
            (`usuarios.assinatura_de`). Vazio = corpo sem assinatura.
        corpo_pessoal: molde do usuário (Configuração › E-mail). Vence o
            `email.corpo` do settings.yaml; vazio cai nele.

    Returns:
        `{para, copia, assunto, corpo}` prontos para exibição, mais
        `para_enderecos` / `copia_enderecos` (o que vai para o Outlook) e
        `editado` dizendo quais campos vieram do painel.
    """
    amb = ambiente_ or ambiente()

    # `None` = usa a configuração. String (mesmo vazia) = o que você digitou.
    destinatarios = _pessoas(amb.email.get("para")) if para is None else _pessoas_de_texto(para)
    copiados = _pessoas(amb.email.get("copia")) if copia is None else _pessoas_de_texto(copia)

    empresa = conta.nome_empresa
    valores = {
        "empresa": empresa,
        "competencia_extenso": competencia.extenso,
        "competencia": str(competencia),
        "vencimento": formatar_data(vencimento),
        "valor": formatar_valor(valor),
        "trecho_cidade": _trecho_cidade(conta, amb),
    }

    editado = [
        campo
        for campo, dado in (
            ("para", para), ("copia", copia), ("assunto", assunto), ("corpo", corpo),
        )
        if dado is not None
    ]

    return {
        "para": _para_humano(destinatarios),
        "copia": _para_humano(copiados),
        "assunto": assunto if assunto is not None
                   else _preencher(_molde(amb, "assunto", ASSUNTO_PADRAO), **valores),
        "corpo": corpo if corpo is not None
                 else montar_corpo(
                     _molde_do_corpo(amb, "corpo", CORPO_PADRAO, corpo_pessoal),
                     assinatura,
                     **valores,
                 ),
        "para_enderecos": _para_outlook(destinatarios),
        "copia_enderecos": _para_outlook(copiados),
        "enderecos_suspeitos": _suspeitos(destinatarios + copiados),
        "editado": editado,
        "assinatura": assinatura,
    }


def _pessoas_de_texto(bruto: str) -> list[tuple[str, str]]:
    """
    `'Fulana <fulana@x.br>; ti@x.br'` -> `[('Fulana','fulana@x.br'), ...]`

    Aceita `;` e `,` como separador, e o formato `Nome <endereço>` que o
    próprio painel exibe — assim dá para copiar, colar e editar.
    """
    pessoas: list[tuple[str, str]] = []
    for pedaco in re.split(r"[;,]", bruto or ""):
        pedaco = pedaco.strip()
        if not pedaco:
            continue
        achado = re.match(r"^(.*?)<([^>]+)>$", pedaco)
        if achado:
            nome, endereco = achado.group(1).strip(), achado.group(2).strip()
        else:
            nome, endereco = "", pedaco
        if endereco:
            pessoas.append((nome, endereco))
    return pessoas


def _suspeitos(pessoas: Sequence[tuple[str, str]]) -> list[str]:
    """Endereços que não parecem endereços — o painel avisa antes de rascunhar."""
    return [e for _n, e in pessoas if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", e)]


# --------------------------------------------------------------------------- #
# Prévia agrupada (o caso do fornecedor com quatro faturas)
# --------------------------------------------------------------------------- #


@dataclass
class _Fatura:
    """Uma linha do e-mail agrupado, já normalizada."""

    conta: Conta
    pdf: Path | None
    valor: float | None
    vencimento: date | None

    @property
    def rotulo(self) -> str:
        """Como a fatura é chamada no corpo: a unidade/serviço, quando existe."""
        return self.conta.subunidade or self.conta.nome_empresa


def _normalizar_grupo(contas_e_dados: Sequence[dict]) -> list[_Fatura]:
    """Valida a lista de dicionários e devolve `_Fatura` na mesma ordem."""
    faturas: list[_Fatura] = []
    for posicao, item in enumerate(contas_e_dados, start=1):
        if not isinstance(item, dict):
            raise ErroEmail(
                f"item {posicao} do grupo não é um dicionário "
                f"{{conta, pdf, valor, vencimento}}: {item!r}"
            )
        conta = item.get("conta")
        if not isinstance(conta, Conta):
            raise ErroEmail(f"item {posicao} do grupo está sem a chave 'conta'")
        pdf = item.get("pdf")
        faturas.append(
            _Fatura(
                conta=conta,
                pdf=Path(pdf) if pdf else None,
                valor=item.get("valor"),
                vencimento=item.get("vencimento"),
            )
        )
    if not faturas:
        raise ErroEmail("o grupo está vazio — nada a rascunhar")
    return faturas


def _empresa_do_grupo(faturas: Sequence[_Fatura]) -> str:
    """
    Nome do fornecedor comum, para o assunto ("Fatura <fornecedor>").

    Se o grupo misturar fornecedores — o que não deveria acontecer — juntamos
    os nomes em vez de escolher um, para o erro ficar visível no assunto.
    """
    nomes: list[str] = []
    for fatura in faturas:
        nome = fatura.conta.nome_empresa
        if nome not in nomes:
            nomes.append(nome)
    return " / ".join(nomes)


def _lista_faturas(faturas: Sequence[_Fatura]) -> str:
    """Uma linha por fatura: unidade/serviço, vencimento e valor."""
    return "\n".join(
        f"- {f.rotulo}: vencimento {formatar_data(f.vencimento)}, "
        f"valor {formatar_valor(f.valor)}"
        for f in faturas
    )


def _vencimentos_distintos(faturas: Sequence[_Fatura]) -> list[date]:
    """Vencimentos diferentes encontrados no grupo, em ordem."""
    distintos: list[date] = []
    for fatura in faturas:
        if fatura.vencimento and fatura.vencimento not in distintos:
            distintos.append(fatura.vencimento)
    return sorted(distintos)


def previa_agrupada(
    contas_e_dados: Sequence[dict],
    competencia: Competencia,
    *,
    ambiente_: Ambiente | None = None,
    assinatura: str = "",
    corpo_pessoal: str = "",
) -> dict:
    """
    Prévia do e-mail único que cobre várias faturas do mesmo fornecedor.

    Não encosta no Outlook — mesma promessa de `previa()`.

    Args:
        contas_e_dados: lista de `{conta, pdf, valor, vencimento}`, uma entrada
            por fatura. A ordem da lista é a ordem do corpo e dos anexos.
        competencia: mês de referência.
        ambiente_: ambiente já carregado (útil em teste).
        assinatura: bloco de três linhas de quem está logado.
        corpo_pessoal: molde agrupado do usuário; vazio cai no global.

    Returns:
        `{para, copia, assunto, corpo}` mais `valor_total`, `faturas`
        (rótulo/vencimento/valor/anexo de cada uma), `anexos` e `avisos`.
        Vencimentos diferentes entram em `avisos` — quem transforma isso em
        `Situacao.ATENCAO` é `criar_rascunho_agrupado()`.

    Raises:
        ErroEmail: lista vazia ou item sem a chave `conta`.
    """
    amb = ambiente_ or ambiente()
    faturas = _normalizar_grupo(contas_e_dados)
    destinatarios = _pessoas(amb.email.get("para"))
    copiados = _pessoas(amb.email.get("copia"))

    total = sum(float(f.valor) for f in faturas if f.valor is not None)
    sem_valor = [f.rotulo for f in faturas if f.valor is None]

    valores = {
        "empresa": _empresa_do_grupo(faturas),
        "competencia_extenso": competencia.extenso,
        "competencia": str(competencia),
        "lista_faturas": _lista_faturas(faturas),
        "valor_total": formatar_valor(total) if not sem_valor else f"{formatar_valor(total)} (parcial)",
    }

    avisos: list[str] = []
    distintos = _vencimentos_distintos(faturas)
    if len(distintos) > 1:
        avisos.append(
            "as faturas do grupo têm vencimentos diferentes ("
            + ", ".join(formatar_data(d) for d in distintos)
            + ") — cada um está listado no corpo, confira antes de mandar."
        )
    if sem_valor:
        avisos.append(
            "sem valor informado para: " + ", ".join(sem_valor)
            + " — o total do corpo está incompleto."
        )
    if len({f.conta.nome_empresa for f in faturas}) > 1:
        avisos.append(
            "o grupo mistura fornecedores diferentes — o e-mail agrupado foi "
            "pensado para faturas da mesma empresa."
        )

    return {
        "para": _para_humano(destinatarios),
        "copia": _para_humano(copiados),
        "assunto": _preencher(_molde(amb, "assunto", ASSUNTO_PADRAO), **valores),
        "corpo": montar_corpo(
            _molde_do_corpo(amb, "corpo_agrupado", CORPO_AGRUPADO_PADRAO, corpo_pessoal),
            assinatura,
            **valores,
        ),
        "assinatura": assinatura,
        "para_enderecos": _para_outlook(destinatarios),
        "copia_enderecos": _para_outlook(copiados),
        "valor_total": total,
        "faturas": [
            {
                "conta_id": f.conta.id,
                "rotulo": f.rotulo,
                "vencimento": f.vencimento.isoformat() if f.vencimento else None,
                "valor": f.valor,
                "anexo": f.pdf.name if f.pdf else None,
            }
            for f in faturas
        ],
        "anexos": [str(f.pdf) for f in faturas if f.pdf],
        "avisos": avisos,
    }


# --------------------------------------------------------------------------- #
# Anexos
# --------------------------------------------------------------------------- #


@dataclass
class _Anexos:
    """Resultado da conferência dos arquivos que vão junto na mensagem."""

    caminhos: list[Path] = field(default_factory=list)
    problemas: list[str] = field(default_factory=list)
    temporarios: list[Path] = field(default_factory=list)

    @property
    def bytes_totais(self) -> int:
        return sum(c.stat().st_size for c in self.caminhos if c.is_file())

    @property
    def mb_totais(self) -> float:
        return self.bytes_totais / (1024 * 1024)

    @property
    def excede_limite(self) -> bool:
        return self.bytes_totais > LIMITE_ANEXOS_BYTES


def _conferir_anexo(pdf: Path | None, rotulo: str, destino: _Anexos) -> None:
    """Valida um arquivo e o acrescenta à lista, ou registra o problema."""
    if pdf is None:
        destino.problemas.append(f"{rotulo}: nenhum PDF informado")
        return
    if not pdf.is_file():
        destino.problemas.append(f"{rotulo}: o PDF não existe ({pdf})")
        return
    if pdf.stat().st_size <= 0:
        destino.problemas.append(f"{rotulo}: o PDF está vazio (0 byte) — {pdf.name}")
        return
    destino.caminhos.append(pdf)


def _desambiguar(faturas: Sequence[_Fatura], anexos: _Anexos, amb: Ambiente,
                 competencia: Competencia) -> None:
    """
    Garante que cada anexo tenha nome próprio.

    O Outlook nomeia o anexo pelo arquivo de origem; dois PDFs chamados
    "fatura.pdf" chegariam indistinguíveis. Quando isso acontece, fazemos uma
    cópia renomeada — sempre dentro de `dados/`, nunca no OneDrive.
    """
    vistos: dict[str, int] = {}
    for indice, caminho in enumerate(list(anexos.caminhos)):
        chave = caminho.name.lower()
        vistos[chave] = vistos.get(chave, 0) + 1
        if vistos[chave] == 1:
            continue
        fatura = faturas[indice] if indice < len(faturas) else None
        prefixo = fatura.conta.id if fatura else f"anexo{indice + 1}"
        rascunhos = amb.caminhos.trabalho / str(competencia) / "_anexos_agrupados"
        rascunhos.mkdir(parents=True, exist_ok=True)
        copia = rascunhos / f"{prefixo} - {caminho.name}"
        try:
            shutil.copy2(caminho, copia)
        except OSError as exc:
            anexos.problemas.append(f"{caminho.name}: não consegui renomear a cópia ({exc})")
            continue
        anexos.caminhos[indice] = copia
        anexos.temporarios.append(copia)
        log.info("anexo renomeado para não colidir: %s", copia.name)


# --------------------------------------------------------------------------- #
# Conexão com o Outlook
# --------------------------------------------------------------------------- #


def _descrever_erro(exc: BaseException) -> str:
    texto = str(exc).strip()
    return f"{type(exc).__name__}: {texto}" if texto else type(exc).__name__


@contextmanager
def _com_inicializado() -> Iterator[None]:
    """Inicializa o COM nesta thread e devolve tudo no fim."""
    import pythoncom

    inicializamos = False
    try:
        pythoncom.CoInitialize()
        inicializamos = True
    except Exception as exc:  # já inicializado noutro modo de apartamento
        log.debug("CoInitialize dispensado nesta thread: %s", exc)
    try:
        yield
    finally:
        if inicializamos:
            try:
                pythoncom.CoUninitialize()
            except Exception as exc:  # pragma: no cover - defensivo
                log.debug("CoUninitialize falhou: %s", exc)


def _abrir_outlook() -> Any:
    """
    Objeto `Outlook.Application`, tentando as três estratégias na mesma ordem
    que `coleta.outlook` usa.

    `GetActiveObject` só funciona quando o Outlook já se registrou na ROT
    visível para este processo; na máquina de produção quem resolve é o
    `Dispatch`, e o `DispatchEx` fica de último recurso. Aqui só precisamos do
    objeto da aplicação — nada de namespace MAPI, que é o que costuma pendurar.

    Raises:
        ErroEmail: quando as três falham.
    """
    import win32com.client

    estrategias = (
        ("GetActiveObject", lambda: win32com.client.GetActiveObject("Outlook.Application")),
        ("Dispatch", lambda: win32com.client.Dispatch("Outlook.Application")),
        ("DispatchEx", lambda: win32com.client.DispatchEx("Outlook.Application")),
    )

    tentativas: list[str] = []
    for nome, abrir in estrategias:
        try:
            aplicacao = abrir()
            versao = str(aplicacao.Version)
        except Exception as exc:
            tentativas.append(f"{nome} → {_descrever_erro(exc)}")
            continue
        log.info("conectado ao Outlook %s via %s", versao, nome)
        return aplicacao

    raise ErroEmail(f"{MENSAGEM_SEM_OUTLOOK} Tentativas: {' | '.join(tentativas)}")


# --------------------------------------------------------------------------- #
# O Outlook clássico que o painel acorda
# --------------------------------------------------------------------------- #
# O COM só existe no Outlook clássico; o usuário trabalha no novo. A cada
# rascunho o painel acorda o clássico, sem janela, e o mantém de pé uns 90 s
# para o rascunho subir ao servidor. Nesse intervalo o clássico abria sozinho a
# caixinha "N Lembrete(s)" (com o ícone antigo do Outlook), cheia de reuniões
# atrasadas, e ela ficava na tela até alguém fechar.
#
# Duas medidas, só quando foi o painel que acordou o clássico (se o usuário o
# abriu por conta própria, a caixinha é dele e nada aqui mexe):
#   1. a caixinha é fechada assim que aparece — o mesmo que clicar no X: nenhum
#      lembrete é descartado nem adiado, eles seguem valendo no Outlook novo;
#   2. passado o tempo de sincronizar, o clássico é encerrado (`Quit`) em vez
#      de ficar à toa na barra de tarefas.

_TITULO_LEMBRETES = re.compile(r"^\s*\d+\s+(lembrete|reminder)", re.IGNORECASE)

_trava_classico = threading.Lock()
_classico = {"do_painel": False, "em_uso": 0}


def _pids_do_classico() -> list[int] | None:
    """PIDs do OUTLOOK.EXE em execução; `None` se não deu para saber."""
    try:
        import psutil
    except ImportError:
        return None
    pids: list[int] = []
    for processo in psutil.process_iter(["name"]):
        try:
            if (processo.info.get("name") or "").lower() == "outlook.exe":
                pids.append(processo.pid)
        except Exception:  # noqa: BLE001 — processo que sumiu no meio
            continue
    return pids


def _anotar_quem_acordou() -> None:
    """
    Chamado ANTES de conectar: se o clássico não está rodando, quem vai
    acordá-lo é o painel. Na dúvida (sem `psutil`) não anota nada — e aí
    nada é fechado nem encerrado, que é o comportamento antigo.
    """
    pids = _pids_do_classico()
    with _trava_classico:
        if pids == []:
            _classico["do_painel"] = True


def _fechar_caixa_de_lembretes() -> int:
    """
    Fecha a caixinha de lembretes do clássico acordado pelo painel.

    Manda WM_CLOSE (o X da janela) só para janelas visíveis do OUTLOOK.EXE com
    título "N Lembrete(s)". Não usa `Reminder.Dismiss()` de propósito: isso
    descartaria os lembretes na caixa do usuário, e eles valem também no
    Outlook novo.

    Returns:
        Quantas janelas foram fechadas.
    """
    if not _classico["do_painel"]:
        return 0
    pids = set(_pids_do_classico() or ())
    if not pids:
        return 0
    try:
        import win32con
        import win32gui
        import win32process
    except ImportError:
        return 0

    alvos: list[int] = []

    def avaliar(janela: int, _: Any) -> bool:
        try:
            if not win32gui.IsWindowVisible(janela):
                return True
            _, pid = win32process.GetWindowThreadProcessId(janela)
            if pid in pids and _TITULO_LEMBRETES.match(win32gui.GetWindowText(janela) or ""):
                alvos.append(janela)
        except Exception:  # noqa: BLE001 — janela que fechou no meio
            pass
        return True

    try:
        win32gui.EnumWindows(avaliar, None)
    except Exception as exc:  # noqa: BLE001 — fechar a caixinha é conforto
        log.debug("não consegui listar as janelas do Outlook: %s", _descrever_erro(exc))
        return 0
    for janela in alvos:
        try:
            win32gui.PostMessage(janela, win32con.WM_CLOSE, 0, 0)
        except Exception as exc:  # noqa: BLE001
            log.debug("não consegui fechar a caixinha de lembretes: %s", _descrever_erro(exc))
    if alvos:
        log.info("caixinha de lembretes do Outlook clássico fechada (nada descartado)")
    return len(alvos)


def _esvazia_itens_excluidos_ao_sair() -> bool:
    """
    Se o clássico está configurado para esvaziar Itens Excluídos ao sair.

    Com essa opção ligada, encerrar o clássico apagaria de vez o que está em
    Itens Excluídos — na caixa do servidor, que é a mesma do Outlook novo. Aí
    o painel não encerra; prefere deixar o clássico na barra de tarefas.
    Na dúvida, responde que sim.
    """
    try:
        import winreg
    except ImportError:
        return True
    chaves = (
        r"Software\Policies\Microsoft\Office\16.0\Outlook\Preferences",
        r"Software\Microsoft\Office\16.0\Outlook\Preferences",
    )
    for caminho in chaves:
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, caminho) as chave:
                valor, _ = winreg.QueryValueEx(chave, "EmptyTrash")
        except FileNotFoundError:
            continue
        except OSError:
            return True
        return bool(valor)
    return False  # sem a opção gravada vale o padrão do Outlook: desligada


def _encerrar_classico_do_painel(aplicacao: Any) -> bool:
    """
    Encerra o clássico se foi o painel que o acordou e ninguém mais o usa.

    Não encerra quando: outra espera de sincronização ainda está correndo
    (rascunhos em sequência), há janela do usuário aberta nele (Explorer ou
    Inspector), ou ele esvaziaria Itens Excluídos ao sair.
    """
    with _trava_classico:
        if not _classico["do_painel"] or _classico["em_uso"] > 0:
            return False
        try:
            em_uso = int(aplicacao.Explorers.Count) + int(aplicacao.Inspectors.Count)
        except Exception as exc:  # noqa: BLE001 — sem saber, não encerra
            log.debug("não consegui ver as janelas do Outlook: %s", _descrever_erro(exc))
            return False
        if em_uso:
            log.info("Outlook clássico com janela aberta pelo usuário — fica aberto")
            _classico["do_painel"] = False
            return False
        if _esvazia_itens_excluidos_ao_sair():
            log.warning(
                "o Outlook clássico está para esvaziar Itens Excluídos ao sair — "
                "o painel não vai encerrá-lo"
            )
            return False
        try:
            aplicacao.Quit()
        except Exception as exc:  # noqa: BLE001
            log.warning("não consegui encerrar o Outlook clássico: %s", _descrever_erro(exc))
            return False
        _classico["do_painel"] = False
        log.info("Outlook clássico encerrado (tinha sido aberto só para o rascunho)")
        return True


_OL_PARA = 1   # OlMailRecipientType.olTo
_OL_COPIA = 2  # OlMailRecipientType.olCC


def _incluir_destinatarios(mensagem: Any, enderecos: str, tipo: int) -> list[str]:
    """
    Põe cada endereço de `enderecos` ("a@x; b@x") na mensagem e pede ao Outlook
    que o confira no catálogo de endereços (`Resolve`).

    Conferido, o destinatário vira a entrada da empresa, com o nome que está
    lá (o e-mail de um grupo ganha o nome do grupo). Endereço de fora,
    que não está no catálogo, entra como endereço comum. Nada é descartado.

    Returns:
        Os endereços que o Outlook não conseguiu conferir.
    """
    nao_conferidos: list[str] = []
    for endereco in (e.strip() for e in (enderecos or "").split(";")):
        if not endereco:
            continue
        destinatario = mensagem.Recipients.Add(endereco)   # posicional
        destinatario.Type = tipo
        try:
            if not destinatario.Resolve():
                nao_conferidos.append(endereco)
        except Exception as exc:  # sem rede/catálogo: segue como texto, como antes
            log.debug("Resolve falhou para %s: %s", endereco, _descrever_erro(exc))
            nao_conferidos.append(endereco)
    return nao_conferidos


def _montar_mensagem(
    *,
    para: str,
    copia: str,
    assunto: str,
    corpo: str,
    anexos: Sequence[Path],
    abrir: bool,
    enviar: bool,
    segundos_sincronizar: int = 0,
    html: str | None = None,
    imagens: Sequence[tuple[str, Path]] = (),
) -> dict:
    """
    Monta a mensagem no Outlook e, conforme `enviar`, despacha ou guarda.

    Todas as chamadas COM são posicionais, de propósito: em *late binding* o
    pywin32 descarta argumento nomeado sem avisar.

    O `EntryID` é lido ANTES do `Send()`: depois de despachada a mensagem sai
    de Rascunhos e o objeto pode não responder mais.

    Com `html`, a mensagem sai formatada (assinatura com logo e ícones) e
    `imagens` são as figuras embutidas, `[(cid, caminho)]`. Sem `html`, texto
    puro como sempre.

    Returns:
        `{"entry_id": ..., "exibida": bool, "enviada": bool,
        "sincronizando": bool, "caixa_de_saida": int | None}`.
    """
    with _com_inicializado():
        if not enviar:
            _anotar_quem_acordou()  # antes de conectar: depois o clássico já está de pé
        with _trava_classico:
            _classico["em_uso"] += 1  # a espera de outro rascunho não encerra no meio
        try:
            aplicacao = _abrir_outlook()
            mensagem = aplicacao.CreateItem(ITEM_DE_EMAIL)      # posicional
            # Destinatário um a um e CONFERIDO no catálogo da empresa. Com
            # `mensagem.To = "a@x; b@x"` o rascunho ficava com o texto solto, sem
            # endereço de verdade por trás: o Outlook novo mostrava
            # `"a@x" <undefined>` e era preciso redigitar cada um para virar
            # `"Nome Sobrenome" <a@x>`.
            nao_conferidos = _incluir_destinatarios(mensagem, para, _OL_PARA)
            nao_conferidos += _incluir_destinatarios(mensagem, copia, _OL_COPIA)
            if nao_conferidos:
                log.warning(
                    "o Outlook não achou no catálogo de endereços: %s — confira no rascunho",
                    ", ".join(nao_conferidos),
                )
            mensagem.Subject = assunto
            if html:
                for cid, caminho in imagens:
                    # POSICIONAL: Source, Type (1 = olByValue), Position, DisplayName.
                    imagem = mensagem.Attachments.Add(str(caminho), 1, 0, Path(caminho).name)
                    imagem.PropertyAccessor.SetProperty(_PROP_CONTENT_ID, cid)
                    try:
                        imagem.PropertyAccessor.SetProperty(_PROP_ANEXO_OCULTO, True)
                    except Exception:  # sem isso a figura só aparece também como anexo
                        log.debug("não consegui ocultar a imagem %s da lista de anexos", cid)
                mensagem.HTMLBody = html
            else:
                mensagem.Body = corpo

            for caminho in anexos:
                # POSICIONAL. Jamais `Attachments.Add(Source=...)`.
                mensagem.Attachments.Add(str(caminho))
                log.info("anexo incluído na mensagem: %s", Path(caminho).name)

            mensagem.Save()

            try:
                entry_id = str(mensagem.EntryID)
            except Exception:
                entry_id = ""

            exibida = False
            if abrir and not enviar:
                # Abrir a janela de algo que já foi despachado não faz sentido.
                try:
                    mensagem.Display(False)                     # posicional, não-modal
                    exibida = True
                except Exception as exc:  # janela é conforto, não requisito
                    log.warning("não consegui abrir a janela do rascunho: %s", _descrever_erro(exc))

            if enviar:
                mensagem.Send()
                if _ainda_na_caixa_de_saida(aplicacao, assunto):
                    raise ErroEmail(
                        "o Outlook aceitou a mensagem mas ela ficou parada na Caixa "
                        "de Saída — não foi transmitida. Acontece quando só o "
                        "Outlook novo está aberto: o Send() do COM entrega ao perfil "
                        "clássico, que não fica rodando para esvaziar a fila. Abra a "
                        "Caixa de Saída do Outlook clássico e decida o que fazer com "
                        "ela, e volte email.enviar_automaticamente para false."
                    )
                log.info("mensagem despachada para %s — assunto %r", para, assunto)

            sincronizando = False
            na_fila: int | None = None
            if not enviar and segundos_sincronizar > 0:
                na_fila = _itens_na_caixa_de_saida(aplicacao)
                if na_fila:
                    # Manter o clássico de pé dá a ele a chance de transmitir a
                    # fila — e o que estava lá eram faturas já reenviadas pelo
                    # Outlook novo. Melhor um rascunho que não sobe que um e-mail
                    # em dobro para o financeiro.
                    log.warning(
                        "%d mensagem(ns) na Caixa de Saída do Outlook clássico — não "
                        "vou manter o Outlook aberto para o rascunho subir", na_fila,
                    )
                else:
                    sincronizando = _segurar_para_sincronizar(segundos_sincronizar)
        finally:
            with _trava_classico:
                _classico["em_uso"] -= 1

        if not enviar:
            _fechar_caixa_de_lembretes()
            if not sincronizando:
                # Sem espera, o clássico já pode sair — e sair é o que se quer
                # com Caixa de Saída cheia, para nada ser transmitido.
                _encerrar_classico_do_painel(aplicacao)

    return {
        "entry_id": entry_id,
        "exibida": exibida,
        "enviada": bool(enviar),
        "sincronizando": sincronizando,
        "caixa_de_saida": na_fila,
    }


def _segundos_para_sincronizar(amb: Ambiente) -> int:
    """`email.segundos_para_sincronizar`, com 0 desligando a espera."""
    bruto = amb.email.get("segundos_para_sincronizar", SEGUNDOS_PARA_SINCRONIZAR_PADRAO)
    try:
        return max(0, int(bruto))
    except (TypeError, ValueError):
        return SEGUNDOS_PARA_SINCRONIZAR_PADRAO


def _itens_na_caixa_de_saida(aplicacao: Any) -> int | None:
    """
    Quantos itens há na Caixa de Saída do clássico; `None` se não deu para ver.

    Logo depois do `Dispatch` o clássico recém-acordado ainda não expõe o
    `GetNamespace` (sai `AttributeError`), por isso insistimos alguns segundos.
    """
    for _ in range(10):
        try:
            fila = aplicacao.GetNamespace("MAPI").GetDefaultFolder(PASTA_CAIXA_DE_SAIDA)
            return int(fila.Items.Count)
        except AttributeError:
            time.sleep(0.5)
        except Exception as exc:  # noqa: BLE001 — conferência é best-effort
            log.warning("não consegui contar a Caixa de Saída: %s", _descrever_erro(exc))
            return None
    return None


def _segurar_para_sincronizar(segundos: int) -> bool:
    """
    Mantém o Outlook clássico aberto por `segundos`, numa thread, para o
    rascunho sair do cache local e chegar ao servidor — onde o Outlook novo
    o enxerga.

    O processo sem janela encerra quando a última referência COM é solta; a
    thread pega a sua ANTES de quem salvou soltar a dele (`pronto`), senão o
    Outlook começaria a fechar no meio. Objeto COM não atravessa thread, por
    isso ela abre a própria conexão — o Outlook é instância única, e o
    `Dispatch` encontra o mesmo processo.

    Não chama Enviar/Receber de propósito: isso também despacharia a Caixa de
    Saída. O cache sobe sozinho com o Outlook conectado.
    """
    pronto = threading.Event()
    conseguiu: list[bool] = []

    def segurar() -> None:
        with _com_inicializado():
            try:
                aplicacao = _abrir_outlook()
            except ErroEmail as exc:
                log.warning("não consegui segurar o Outlook para sincronizar: %s", exc)
                pronto.set()
                return
            with _trava_classico:
                _classico["em_uso"] += 1  # rascunho seguinte não encerra no meio
            conseguiu.append(True)
            pronto.set()
            try:
                # A caixinha de lembretes surge alguns segundos depois de o
                # clássico acordar, por isso a conferência se repete na espera.
                fim = time.monotonic() + segundos
                while time.monotonic() < fim:
                    _fechar_caixa_de_lembretes()
                    time.sleep(min(1.0, max(0.0, fim - time.monotonic())))
            finally:
                with _trava_classico:
                    _classico["em_uso"] -= 1
            log.info("Outlook liberado após %d s de sincronização do rascunho", segundos)
            _encerrar_classico_do_painel(aplicacao)
            del aplicacao  # solta a referência; o Outlook pode fechar

    threading.Thread(target=segurar, name="outlook-sincronizar", daemon=True).start()
    pronto.wait(30)
    return bool(conseguiu)


def _texto_sincronizacao(criado: dict) -> str:
    """O que dizer ao usuário sobre onde o rascunho vai aparecer."""
    if criado.get("sincronizando"):
        return (
            " Ele aparece nos Rascunhos do Outlook novo em até 2 minutos — "
            "envie por lá. Não feche o painel nesse intervalo."
        )
    if criado.get("caixa_de_saida"):
        return (
            f" ATENÇÃO: há {criado['caixa_de_saida']} mensagem(ns) parada(s) na "
            "Caixa de Saída do Outlook clássico, então o painel não o manteve "
            "aberto e o rascunho pode não chegar ao Outlook novo. Abra o "
            "clássico em modo offline e tire essas mensagens da Caixa de Saída."
        )
    return ""


def _ainda_na_caixa_de_saida(aplicacao: Any, assunto: str) -> bool:
    """
    Se a mensagem continua na Caixa de Saída depois do `Send()`.

    `Send()` só move o item para a fila; a transmissão é outra etapa, e nesta
    máquina ela não acontece (ver o topo do arquivo). Sem esta conferência a
    automação anunciava "e-mail enviado" para algo que nunca saiu — foi assim
    que cinco autorizações ficaram paradas sem ninguém notar.

    Na dúvida devolve `False`: acusar um envio que deu certo seria pior que
    não acusar. Quem confere de verdade é a Caixa de Saída, à vista.
    """
    try:
        fila = aplicacao.GetNamespace("MAPI").GetDefaultFolder(PASTA_CAIXA_DE_SAIDA)
        itens = fila.Items
        for i in range(1, min(int(itens.Count), 25) + 1):
            if str(getattr(itens.Item(i), "Subject", "")) == assunto:
                log.error("mensagem %r ficou na Caixa de Saída — não transmitida", assunto)
                return True
    except Exception as exc:  # noqa: BLE001 — conferência é best-effort
        log.warning("não consegui conferir a Caixa de Saída: %s", _descrever_erro(exc))
    return False


# --------------------------------------------------------------------------- #
# Rascunho individual
# --------------------------------------------------------------------------- #


def _formato_html(corpo: str, assinatura: Any) -> dict:
    """Os argumentos `html`/`imagens` de `_montar_mensagem`, ou nada (texto puro)."""
    try:
        formatado = corpo_em_html(corpo, assinatura)
    except Exception as exc:  # noqa: BLE001 - assinatura bonita não vale um rascunho a menos
        log.warning("assinatura formatada falhou, vai em texto: %s", exc)
        formatado = None
    if not formatado:
        return {}
    html, imagens = formatado
    return {"html": html, "imagens": imagens}


def criar_rascunho(
    conta: Conta,
    competencia: Competencia,
    *,
    pdf: Path,
    valor: float | None,
    vencimento: date | None,
    ambiente_: Ambiente | None = None,
    abrir: bool = False,
    para: str | None = None,
    copia: str | None = None,
    assunto: str | None = None,
    corpo: str | None = None,
    assinatura: str = "",
    corpo_pessoal: str = "",
) -> ResultadoEtapa:
    """
    Deixa o e-mail da conta pronto em *Rascunhos*, com o PDF final anexado.

    Não despacha nada: salva e deixa o Outlook clássico de pé o bastante para
    o rascunho subir ao servidor e aparecer no Outlook novo.

    Args:
        conta: conta cuja fatura será enviada.
        competencia: mês de referência.
        pdf: PDF único do mês (autorização + demonstrativo + boleto + nota).
        valor: valor da fatura.
        vencimento: data de vencimento.
        ambiente_: ambiente já carregado (útil em teste).
        abrir: abre a janela do rascunho no Outlook CLÁSSICO. Desligado: o
            Enviar daquela janela não transmite (ver o topo do arquivo).
        assinatura: bloco de três linhas de quem está logado.
        corpo_pessoal: molde do usuário; vazio cai no global.

    Returns:
        `ResultadoEtapa` de `Etapa.EMAIL`. `Situacao.ATENCAO` quando o anexo
        passa de 20 MB — o servidor recusa mensagens acima disso.
        Nunca levanta exceção: problema de Outlook vira `Situacao.ERRO`.
    """
    amb = ambiente_ or ambiente()
    etapa = Etapa.EMAIL
    enviar = deve_enviar(amb)

    texto = previa(
        conta,
        competencia,
        valor=valor,
        vencimento=vencimento,
        ambiente_=amb,
        para=para,
        copia=copia,
        assunto=assunto,
        corpo=corpo,
        assinatura=assinatura,
        corpo_pessoal=corpo_pessoal,
    )

    anexos = _Anexos()
    _conferir_anexo(Path(pdf) if pdf else None, conta.rotulo, anexos)
    if anexos.problemas:
        return ResultadoEtapa.erro(
            etapa,
            "não dá para rascunhar sem o anexo: " + "; ".join(anexos.problemas),
            detalhes={**texto, "problemas": anexos.problemas},
        )

    if not texto["para_enderecos"]:
        return ResultadoEtapa.erro(
            etapa,
            "o campo Para está vazio — informe pelo menos um destinatário."
            if para is not None
            else "não há destinatário em config/settings.yaml (bloco email.para).",
            detalhes=texto,
        )

    if texto["enderecos_suspeitos"]:
        return ResultadoEtapa.erro(
            etapa,
            "endereço com formato inválido: "
            + ", ".join(texto["enderecos_suspeitos"])
            + ". Corrija antes de rascunhar.",
            detalhes=texto,
        )

    detalhes = {
        **texto,
        "anexo": anexos.caminhos[0].name,
        "anexo_caminho": str(anexos.caminhos[0]),
        "anexos_mb": round(anexos.mb_totais, 2),
    }

    # O anexo grande é conferido ANTES de despachar: passar do teto do
    # servidor com um rascunho custa um clique; com um envio, custa uma
    # mensagem recusada que ninguém vê voltar.
    if enviar and anexos.excede_limite:
        return ResultadoEtapa.erro(
            etapa,
            f"o anexo tem {anexos.mb_totais:.1f} MB e o servidor recusa acima de "
            f"{LIMITE_ANEXOS_MB:.0f} MB — o e-mail NÃO foi enviado. Compacte o PDF "
            f"ou desligue email.enviar_automaticamente para mandar à mão.",
            detalhes=detalhes,
        )

    try:
        criado = _montar_mensagem(
            para=texto["para_enderecos"],
            copia=texto["copia_enderecos"],
            assunto=texto["assunto"],
            corpo=texto["corpo"],
            anexos=anexos.caminhos,
            abrir=abrir,
            enviar=enviar,
            segundos_sincronizar=_segundos_para_sincronizar(amb),
            **_formato_html(texto["corpo"], assinatura),
        )
    except ErroEmail as exc:
        return ResultadoEtapa.erro(etapa, str(exc), detalhes=detalhes)
    except Exception as exc:  # noqa: BLE001 - o painel não pode quebrar por causa do COM
        log.exception("falha ao %s o e-mail de %s",
                      "enviar" if enviar else "rascunhar", conta.id)
        return ResultadoEtapa.erro(
            etapa,
            f"{MENSAGEM_SEM_OUTLOOK} Detalhe técnico: {_descrever_erro(exc)}",
            detalhes=detalhes,
        )

    detalhes.update(criado)
    if criado["enviada"]:
        mensagem = (
            f"e-mail enviado para {texto['para']} — assunto {texto['assunto']!r}, "
            f"anexo {detalhes['anexo']} ({detalhes['anexos_mb']:.2f} MB). "
            f"Saiu do Outlook; está em Itens Enviados."
        )
    else:
        mensagem = (
            f"rascunho salvo em Rascunhos para {texto['para']} — "
            f"assunto {texto['assunto']!r}, anexo {detalhes['anexo']} "
            f"({detalhes['anexos_mb']:.2f} MB). Nada foi despachado: confira e clique você."
            + _texto_sincronizacao(criado)
        )

    if anexos.excede_limite:
        return ResultadoEtapa.atencao(
            etapa,
            f"{mensagem} ATENÇÃO: o anexo tem {anexos.mb_totais:.1f} MB e o servidor "
            f"costuma recusar acima de {LIMITE_ANEXOS_MB:.0f} MB — considere compactar "
            f"o PDF antes de mandar.",
            detalhes=detalhes,
            artefatos=list(anexos.caminhos),
        )
    return ResultadoEtapa.sucesso(
        etapa, mensagem, detalhes=detalhes, artefatos=list(anexos.caminhos)
    )


# --------------------------------------------------------------------------- #
# Rascunho agrupado (o caso do fornecedor com quatro faturas)
# --------------------------------------------------------------------------- #


def criar_rascunho_agrupado(
    contas_e_dados: Sequence[dict],
    competencia: Competencia,
    *,
    ambiente_: Ambiente | None = None,
    abrir: bool = False,
    assinatura: str = "",
    corpo_pessoal: str = "",
) -> ResultadoEtapa:
    """
    Um e-mail só para várias faturas do mesmo fornecedor, um anexo por fatura.

    É o formato escolhido pelo usuário para o fornecedor com quatro faturas
    por mês, uma por serviço contratado, em uma única mensagem, com os quatro
    PDFs anexados separadamente. Nada é mesclado
    e nada é despachado.

    Args:
        contas_e_dados: lista de `{conta, pdf, valor, vencimento}`, uma entrada
            por fatura. A ordem vira a ordem do corpo e dos anexos.
        competencia: mês de referência.
        ambiente_: ambiente já carregado (útil em teste).
        abrir: abre a janela do rascunho no Outlook CLÁSSICO. Desligado: o
            Enviar daquela janela não transmite (ver o topo do arquivo).

    Returns:
        `ResultadoEtapa` de `Etapa.EMAIL`. Devolve `Situacao.ATENCAO` quando os
        vencimentos do grupo divergem, quando falta valor em alguma fatura ou
        quando os anexos somados passam de 20 MB.
    """
    amb = ambiente_ or ambiente()
    etapa = Etapa.EMAIL
    enviar = deve_enviar(amb)

    try:
        faturas = _normalizar_grupo(contas_e_dados)
        texto = previa_agrupada(
            contas_e_dados,
            competencia,
            ambiente_=amb,
            assinatura=assinatura,
            corpo_pessoal=corpo_pessoal,
        )
    except ErroEmail as exc:
        return ResultadoEtapa.erro(etapa, str(exc))

    anexos = _Anexos()
    for fatura in faturas:
        _conferir_anexo(fatura.pdf, fatura.rotulo, anexos)
    if anexos.problemas:
        return ResultadoEtapa.erro(
            etapa,
            "não dá para rascunhar o e-mail agrupado: " + "; ".join(anexos.problemas),
            detalhes={**texto, "problemas": anexos.problemas},
        )
    _desambiguar(faturas, anexos, amb, competencia)

    if not texto["para_enderecos"]:
        return ResultadoEtapa.erro(
            etapa,
            "não há destinatário em config/settings.yaml (bloco email.para).",
            detalhes=texto,
        )

    detalhes = {
        **texto,
        "anexo": ", ".join(c.name for c in anexos.caminhos),
        "anexos_caminhos": [str(c) for c in anexos.caminhos],
        "anexos_mb": round(anexos.mb_totais, 2),
        "contas": [f.conta.id for f in faturas],
    }

    if enviar and anexos.excede_limite:
        return ResultadoEtapa.erro(
            etapa,
            f"os anexos somam {anexos.mb_totais:.1f} MB e o servidor recusa acima de "
            f"{LIMITE_ANEXOS_MB:.0f} MB — o e-mail NÃO foi enviado. Divida em duas "
            f"mensagens ou desligue email.enviar_automaticamente.",
            detalhes=detalhes,
        )

    try:
        criado = _montar_mensagem(
            para=texto["para_enderecos"],
            copia=texto["copia_enderecos"],
            assunto=texto["assunto"],
            corpo=texto["corpo"],
            anexos=anexos.caminhos,
            abrir=abrir,
            enviar=enviar,
            segundos_sincronizar=_segundos_para_sincronizar(amb),
            **_formato_html(texto["corpo"], assinatura),
        )
    except ErroEmail as exc:
        return ResultadoEtapa.erro(etapa, str(exc), detalhes=detalhes)
    except Exception as exc:  # noqa: BLE001
        log.exception("falha no e-mail agrupado de %s", detalhes["contas"])
        return ResultadoEtapa.erro(
            etapa,
            f"{MENSAGEM_SEM_OUTLOOK} Detalhe técnico: {_descrever_erro(exc)}",
            detalhes=detalhes,
        )

    detalhes.update(criado)
    if criado["enviada"]:
        mensagem = (
            f"e-mail único enviado com {len(anexos.caminhos)} anexo(s) "
            f"({anexos.mb_totais:.2f} MB) cobrindo {len(faturas)} fatura(s) — "
            f"assunto {texto['assunto']!r}. Está em Itens Enviados."
        )
    else:
        mensagem = (
            f"rascunho único salvo com {len(anexos.caminhos)} anexo(s) "
            f"({anexos.mb_totais:.2f} MB) cobrindo {len(faturas)} fatura(s) — "
            f"assunto {texto['assunto']!r}. Nada foi despachado."
            + _texto_sincronizacao(criado)
        )

    avisos = list(texto["avisos"])
    if anexos.excede_limite:
        avisos.append(
            f"os anexos somam {anexos.mb_totais:.1f} MB e o servidor costuma recusar "
            f"acima de {LIMITE_ANEXOS_MB:.0f} MB — considere dividir em duas mensagens."
        )

    if avisos:
        return ResultadoEtapa.atencao(
            etapa,
            f"{mensagem} Confira: " + " ".join(avisos),
            detalhes={**detalhes, "avisos": avisos},
            artefatos=list(anexos.caminhos),
        )
    return ResultadoEtapa.sucesso(
        etapa, mensagem, detalhes=detalhes, artefatos=list(anexos.caminhos)
    )


# --------------------------------------------------------------------------- #
# Teste manual
# --------------------------------------------------------------------------- #

if __name__ == "__main__":
    import sys
    from datetime import date as _date

    from automacao.nucleo.config import DIR_CONFIG, carregar_ambiente, carregar_contas

    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(name)s: %(message)s")

    # Este teste NUNCA cria rascunho: só imprime o texto, para conferir a redação.
    amb = carregar_ambiente()
    registro = DIR_CONFIG / "fornecedores.enriquecido.yaml"
    if not registro.is_file():
        registro = DIR_CONFIG / "fornecedores.yaml"
    todas = {c.id: c for c in carregar_contas(registro)}

    comp = Competencia.de_texto(sys.argv[1]) if len(sys.argv) > 1 else Competencia.atual()

    alvo = todas.get("claro-guarulhos")
    if alvo:
        print("=" * 70)
        print("PRÉVIA INDIVIDUAL — claro-guarulhos")
        print("=" * 70)
        p = previa(alvo, comp, valor=184.90, vencimento=comp.dia_vencimento(20), ambiente_=amb)
        for chave in ("para", "copia", "assunto"):
            print(f"{chave.upper():9}: {p[chave]}")
        print("-" * 70)
        print(p["corpo"])

    grupo = [
        {
            "conta": todas[cid],
            "pdf": None,
            "valor": vl,
            "vencimento": _date(comp.ano, comp.mes, 20),
        }
        for cid, vl in (
            ("algar-ddg-executivo", 2398.99),
            ("algar-internet-link", 1955.90),
            ("algar-internet-link-multimidia", 1521.04),
            ("algar-voz-total", 434.87),
        )
        if cid in todas
    ]
    if grupo:
        print("=" * 70)
        print("PRÉVIA AGRUPADA — as 4 contas do grupo")
        print("=" * 70)
        g = previa_agrupada(grupo, comp, ambiente_=amb)
        for chave in ("para", "copia", "assunto"):
            print(f"{chave.upper():9}: {g[chave]}")
        print("-" * 70)
        print(g["corpo"])
        if g["avisos"]:
            print("AVISOS:", g["avisos"])
