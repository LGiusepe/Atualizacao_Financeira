"""
Previsão orçamentária — o que a T.I. ainda vai gastar, e não só o que já chegou.

O resto do projeto acompanha a fatura que *chegou*. Este pacote olha para a
frente: soma as contas **recorrentes** (as do registro de fornecedores), os
lançamentos **não recorrentes** (compra avulsa, conserto, parcela de cartão) e
as **reservas** para compra planejada (renovação de parque, por exemplo).

`lancamentos` guarda os três cadastros — cartões, lançamentos e reservas — e as
regras de calendário: em que mês cai cada parcela, quanto vale cada aporte.
`previsao` monta a grade de meses a partir disso e do histórico das contas.

`processo` monta, para cada compra com autorização iniciada, a conta avulsa
(`nr-<n>`) que a leva pelas mesmas etapas de uma conta fixa.

O critério do que cabe aqui: planejamento. Gerar a autorização de um não
recorrente é `documentos/`; publicar e mandar e-mail é `entrega/` — `processo`
só diz a eles qual modelo, qual pasta e qual nome.

Tudo mora em `dados/estado.db`, fora do git — valor de compra não sobe para o
GitHub. Cancelar um lançamento não o apaga: ele continua na lista, riscado,
com quem cancelou e quando, e só deixa de entrar na soma.
"""
