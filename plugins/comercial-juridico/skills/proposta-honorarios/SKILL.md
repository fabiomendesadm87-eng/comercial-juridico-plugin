---
name: proposta-honorarios
description: Monta proposta de honorários advocatícios para causas trabalhistas e previdenciárias (êxito, fixo, misto ou partido mensal para empresas), em Word (.docx) ou texto para WhatsApp/e-mail. Use quando o usuário pedir "proposta de honorários", "orçamento para o cliente", "quanto cobrar", "proposta para empresa" ou "precificar o caso".
---

# Proposta de Honorários — Trabalhista e Previdenciário

## 1. Escolha o modelo de cobrança

| Perfil | Modelo usual | Observações |
|---|---|---|
| Reclamante trabalhista | **Êxito (ad exitum)**, em geral 20% a 30% do proveito econômico | Sucumbenciais (5% a 15%, art. 791-A CLT) pertencem ao advogado e não se confundem com os contratuais |
| Empresa — contencioso | Fixo por processo + êxito sobre economia obtida, ou pacote por volume | Base: valor da causa / risco provisionado |
| Empresa — consultivo | **Partido mensal** (fee recorrente) com escopo e horas definidas | Melhor receita previsível do escritório |
| Previdenciário judicial/administrativo | Êxito sobre atrasados + eventualmente parcelas do benefício | Defina teto/limite claro; atenção à razoabilidade e à hipossuficiência |
| Planejamento previdenciário | **Fixo**, pago antecipado ou em parcelas | Serviço consultivo, sem risco de êxito |
| BPC/LOAS | Êxito moderado | Público vulnerável: proporcionalidade é obrigatória |

Regras gerais:
- Respeitar o **mínimo da Tabela de Honorários da OAB da seccional** (pergunte o estado se não souber; não invente valores da tabela).
- Os honorários contratuais não podem ser superiores à vantagem do cliente (proporcionalidade — Código de Ética, art. 50, e Estatuto, Lei 8.906/94, arts. 22 a 26).
- Pergunte ou defina: quem paga custas/perícias, despesas (cópias, deslocamento), recursos (incluídos ou não), fase de execução incluída ou não.

## 2. Estrutura da proposta (.docx)

Use a skill **docx** para gerar o arquivo. Estrutura:
1. Cabeçalho do escritório (nome, OAB da sociedade, contato) — campos [PREENCHER] se não informados.
2. Destinatário e data.
3. **Entendimento do caso** (3 a 5 linhas, linguagem simples, sem promessa de resultado).
4. **Escopo dos serviços** — o que está incluído (fases, instâncias, audiências) e o que **não** está.
5. **Honorários** — modelo, percentual/valor, base de cálculo, forma e momento do pagamento.
6. Despesas e custas.
7. Validade da proposta (sugestão: 10 dias).
8. Próximos passos: assinatura do contrato (skill `contrato-honorarios`), procuração, documentos.
9. Frase obrigatória: "A advocacia é atividade de meio; não há garantia de resultado."

## 3. Versão curta para WhatsApp
Máximo 8 linhas: saudação, resumo do serviço, honorários, o que o cliente precisa enviar, validade, convite para assinatura. Tom acolhedor, sem jargão.

## 4. Simulação para o coordenador (uso interno)
Quando pedido "quanto vale esse caso", calcule em tabela: valor estimado da causa × probabilidade de êxito (informada pelo advogado) × percentual = **honorário esperado**, e prazo médio de recebimento. Deixe claro que é estimativa interna.
