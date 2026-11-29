---
name: funil-comercial
description: Cria, atualiza e analisa a planilha-mestre (Excel) do comercial do escritório trabalhista/previdenciário — leads, funil de fases, propostas, contratos, metas, recebíveis de honorários e painel com conversão, ticket médio e previsão. Use quando o usuário pedir "planilha do comercial", "funil", "pipeline", "controle de leads", "atualiza a planilha", "como está o funil" ou enviar um .xlsx/.csv de leads.
---

# Funil Comercial em Excel

## Criar do zero
Execute o gerador incluído (requer `openpyxl`):

```bash
python3 "${CLAUDE_PLUGIN_ROOT}/skills/funil-comercial/scripts/gerar_planilha.py" funil_comercial.xlsx
```
Se `CLAUDE_PLUGIN_ROOT` não existir, use o caminho desta skill. Depois ajuste com a skill **xlsx** (nomes dos responsáveis, metas, áreas).

A planilha tem as abas:
1. **Leads** — ID, data de entrada, nome, telefone, origem, área (Trabalhista/Previdenciário), tipo de causa, data-limite de prazo, fase, responsável, valor estimado da causa, % honorário, honorário estimado (fórmula), probabilidade (fórmula por fase), honorário ponderado (fórmula), próxima ação, data da próxima ação, motivo de perda.
2. **Painel** — leads por fase, conversão por área e por origem, ticket médio, previsão ponderada, leads com prazo vencendo em 90 dias, ações atrasadas — tudo por fórmula.
3. **Metas** — meta mensal de contratos e de honorários por responsável × realizado.
4. **Recebiveis** — honorários a receber: cliente, processo, tipo (fixo/êxito/mensal), valor, vencimento, status, dias em atraso (fórmula).
5. **Listas** — valores das listas suspensas (fases, origens, áreas, tipos de causa).

## Fases padrão e probabilidade
Novo lead 10% → Triagem feita 20% → Reunião agendada 35% → Reunião realizada 50% → Proposta enviada 65% → Negociação 80% → **Contrato assinado 100%** · Perdido 0%.

## Analisar uma planilha existente
1. Leia com a skill **xlsx**; nunca apague dados do usuário — trabalhe numa cópia.
2. Entregue: total por fase, conversão (assinados ÷ entradas) por área e por origem, ticket médio, previsão ponderada, **gargalo** (fase com maior acúmulo/tempo), leads parados há mais de 7 dias, prazos prescricionais a vencer.
3. Termine com **3 ações prioritárias da semana**, com responsável.
