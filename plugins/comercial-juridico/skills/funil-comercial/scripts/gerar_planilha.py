#!/usr/bin/env python3
"""Gera a planilha-mestre do comercial (trabalhista/previdenciário)."""
import sys
from datetime import date, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter

out = sys.argv[1] if len(sys.argv) > 1 else "funil_comercial.xlsx"
N = 500  # linhas preparadas

AZUL = PatternFill("solid", fgColor="1F3864")
CLARO = PatternFill("solid", fgColor="D9E1F2")
BRANCO_B = Font(bold=True, color="FFFFFF")
B = Font(bold=True)
fino = Side(style="thin", color="BFBFBF")
borda = Border(left=fino, right=fino, top=fino, bottom=fino)
BRL = 'R$ #,##0.00'

FASES = [("Novo lead", 0.10), ("Triagem feita", 0.20), ("Reunião agendada", 0.35),
         ("Reunião realizada", 0.50), ("Proposta enviada", 0.65), ("Negociação", 0.80),
         ("Contrato assinado", 1.0), ("Perdido", 0.0)]
ORIGENS = ["Indicação", "Site", "Google", "Instagram", "WhatsApp", "Cliente antigo", "Sindicato/Associação", "Evento/Palestra", "Outro"]
AREAS = ["Trabalhista - Reclamante", "Trabalhista - Empresa", "Previdenciário"]
TIPOS = ["Verbas rescisórias", "Horas extras", "Vínculo empregatício", "Insalubridade/Periculosidade",
         "Acidente/Doença ocupacional", "Assédio/Dano moral", "Rescisão indireta", "Defesa empresarial",
         "Consultivo/Partido mensal", "Aposentadoria por idade", "Aposentadoria por tempo", "Aposentadoria especial",
         "BPC/LOAS", "Benefício por incapacidade", "Pensão por morte", "Salário-maternidade",
         "Revisão de benefício", "Planejamento previdenciário", "Outro"]
MOTIVOS = ["Preço", "Prescrito", "Sem provas", "Fechou com outro escritório", "Desistiu", "Sem retorno", "Fora da área", "Outro"]
STATUS_REC = ["A vencer", "Pago", "Atrasado", "Em negociação"]
TIPOS_HON = ["Fixo", "Êxito", "Partido mensal", "Misto"]

wb = Workbook()

def cab(ws, cols, larguras):
    for i, (c, w) in enumerate(zip(cols, larguras), 1):
        cell = ws.cell(row=1, column=i, value=c)
        cell.fill, cell.font, cell.border = AZUL, BRANCO_B, borda
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "A2"

# ---- Listas
L = wb.active; L.title = "Listas"
listas = {"A": ("Fase", [f for f, _ in FASES]), "B": ("Probabilidade", [p for _, p in FASES]),
          "C": ("Origem", ORIGENS), "D": ("Área", AREAS), "E": ("Tipo de causa", TIPOS),
          "F": ("Motivo de perda", MOTIVOS), "G": ("Status recebível", STATUS_REC), "H": ("Tipo honorário", TIPOS_HON),
          "I": ("Responsável", ["Responsável 1", "Responsável 2", "Responsável 3"])}
for col, (t, vals) in listas.items():
    L[f"{col}1"] = t; L[f"{col}1"].font = B; L[f"{col}1"].fill = CLARO
    L.column_dimensions[col].width = 28
    for i, v in enumerate(vals, 2):
        L[f"{col}{i}"] = v
        if col == "B": L[f"{col}{i}"].number_format = "0%"

# ---- Leads
ws = wb.create_sheet("Leads", 0)
cols = ["ID", "Data entrada", "Nome", "Telefone", "Origem", "Área", "Tipo de causa", "Prazo-limite (prescrição)",
        "Fase", "Responsável", "Valor estimado causa", "% Honorário", "Honorário estimado", "Probabilidade",
        "Honorário ponderado", "Próxima ação", "Data próxima ação", "Motivo de perda", "Dias p/ prazo"]
cab(ws, cols, [7, 12, 26, 15, 16, 22, 26, 14, 18, 16, 16, 10, 16, 11, 16, 30, 13, 22, 10])
exemplos = [
    ("Maria S.", "(11) 90000-0001", "Indicação", "Trabalhista - Reclamante", "Horas extras", 400, "Proposta enviada", 60000, 0.30, "Ligar para fechar"),
    ("José P.", "(11) 90000-0002", "Google", "Previdenciário", "Aposentadoria especial", 650, "Reunião agendada", 90000, 0.30, "Pedir PPP e CNIS"),
    ("Metalúrgica X Ltda", "(11) 90000-0003", "Evento/Palestra", "Trabalhista - Empresa", "Consultivo/Partido mensal", None, "Negociação", 72000, 1.0, "Enviar contrato partido mensal"),
    ("Ana R.", "(11) 90000-0004", "Instagram", "Previdenciário", "BPC/LOAS", None, "Triagem feita", 25000, 0.25, "Agendar reunião"),
    ("Carlos M.", "(11) 90000-0005", "WhatsApp", "Trabalhista - Reclamante", "Verbas rescisórias", 45, "Novo lead", 15000, 0.30, "URGENTE: prazo perto"),
]
hoje = date.today()
for r in range(2, N + 2):
    ws[f"A{r}"] = f'=IF(C{r}="","",ROW()-1)'
    ws[f"M{r}"] = f'=IF(OR(K{r}="",L{r}=""),"",K{r}*L{r})'
    ws[f"N{r}"] = f'=IF(I{r}="","",IFERROR(VLOOKUP(I{r},Listas!$A$2:$B$9,2,FALSE),""))'
    ws[f"O{r}"] = f'=IF(OR(M{r}="",N{r}=""),"",M{r}*N{r})'
    ws[f"S{r}"] = f'=IF(H{r}="","",H{r}-TODAY())'
    for c in "BHQ": ws[f"{c}{r}"].number_format = "DD/MM/YYYY"
    for c in "KMO": ws[f"{c}{r}"].number_format = BRL
    ws[f"L{r}"].number_format = "0%"; ws[f"N{r}"].number_format = "0%"
for i, (nome, tel, orig, area, tipo, dprazo, fase, valor, pct, acao) in enumerate(exemplos, 2):
    ws[f"B{i}"] = hoje - timedelta(days=10 - i); ws[f"C{i}"] = nome; ws[f"D{i}"] = tel
    ws[f"E{i}"] = orig; ws[f"F{i}"] = area; ws[f"G{i}"] = tipo
    if dprazo: ws[f"H{i}"] = hoje + timedelta(days=dprazo)
    ws[f"I{i}"] = fase; ws[f"J{i}"] = "Responsável 1"; ws[f"K{i}"] = valor; ws[f"L{i}"] = pct
    ws[f"P{i}"] = acao; ws[f"Q{i}"] = hoje + timedelta(days=i - 3)

def dv(ws, ref, rng):
    v = DataValidation(type="list", formula1=ref, allow_blank=True); ws.add_data_validation(v); v.add(rng)
dv(ws, "=Listas!$C$2:$C$10", f"E2:E{N+1}"); dv(ws, "=Listas!$D$2:$D$4", f"F2:F{N+1}")
dv(ws, "=Listas!$E$2:$E$20", f"G2:G{N+1}"); dv(ws, "=Listas!$A$2:$A$9", f"I2:I{N+1}")
dv(ws, "=Listas!$I$2:$I$20", f"J2:J{N+1}"); dv(ws, "=Listas!$F$2:$F$9", f"R2:R{N+1}")
vermelho = PatternFill("solid", fgColor="F8CBAD"); amarelo = PatternFill("solid", fgColor="FFE699")
ws.conditional_formatting.add(f"S2:S{N+1}", FormulaRule(formula=[f'AND(S2<>"",S2<=90,I2<>"Contrato assinado",I2<>"Perdido")'], fill=vermelho))
ws.conditional_formatting.add(f"Q2:Q{N+1}", FormulaRule(formula=[f'AND(Q2<>"",Q2<TODAY(),I2<>"Contrato assinado",I2<>"Perdido")'], fill=amarelo))
ws.auto_filter.ref = f"A1:S{N+1}"

# ---- Painel
p = wb.create_sheet("Painel", 1)
p.column_dimensions["A"].width = 32
for c in "BCDE": p.column_dimensions[c].width = 18
p["A1"] = "PAINEL COMERCIAL — Trabalhista e Previdenciário"; p["A1"].font = Font(bold=True, size=14, color="1F3864")
LR = f"Leads!$I$2:$I${N+1}"
kpis = [
    ("Total de leads", f'=COUNTA(Leads!$C$2:$C${N+1})', None),
    ("Contratos assinados", f'=COUNTIF({LR},"Contrato assinado")', None),
    ("Leads perdidos", f'=COUNTIF({LR},"Perdido")', None),
    ("Taxa de conversão", '=IFERROR(B4/B3,0)', "0.0%"),
    ("Ticket médio (assinados)", f'=IFERROR(AVERAGEIF({LR},"Contrato assinado",Leads!$M$2:$M${N+1}),0)', BRL),
    ("Honorários assinados (estimado)", f'=SUMIF({LR},"Contrato assinado",Leads!$M$2:$M${N+1})', BRL),
    ("Previsão ponderada (em aberto)", f'=SUMPRODUCT(({LR}<>"Contrato assinado")*({LR}<>"Perdido")*N(+Leads!$O$2:$O${N+1}))', BRL),
    ("Leads com prazo ≤ 90 dias", f'=COUNTIFS(Leads!$S$2:$S${N+1},"<=90",Leads!$S$2:$S${N+1},">=0",{LR},"<>Contrato assinado",{LR},"<>Perdido")', None),
    ("Próximas ações atrasadas", f'=COUNTIFS(Leads!$Q$2:$Q${N+1},"<"&TODAY(),{LR},"<>Contrato assinado",{LR},"<>Perdido")', None),
]
for i, (t, f, fmt) in enumerate(kpis, 3):
    p[f"A{i}"] = t; p[f"B{i}"] = f; p[f"A{i}"].font = B; p[f"A{i}"].fill = CLARO
    p[f"A{i}"].border = p[f"B{i}"].border = borda
    if fmt: p[f"B{i}"].number_format = fmt
# substitui previsão por SUMIFS (mais robusto)
p["B9"] = f'=SUM(Leads!$O$2:$O${N+1})-SUMIF({LR},"Contrato assinado",Leads!$O$2:$O${N+1})'

r0 = 14
for j, h in enumerate(["Fase", "Qtde", "Honorário estimado", "Ponderado"]):
    c = p.cell(row=r0, column=1 + j, value=h); c.fill, c.font = AZUL, BRANCO_B
for k, (f, _) in enumerate(FASES, r0 + 1):
    p[f"A{k}"] = f
    p[f"B{k}"] = f'=COUNTIF({LR},A{k})'
    p[f"C{k}"] = f'=SUMIF({LR},A{k},Leads!$M$2:$M${N+1})'; p[f"C{k}"].number_format = BRL
    p[f"D{k}"] = f'=SUMIF({LR},A{k},Leads!$O$2:$O${N+1})'; p[f"D{k}"].number_format = BRL

r1 = r0 + len(FASES) + 3
for j, h in enumerate(["Área", "Leads", "Assinados", "Conversão"]):
    c = p.cell(row=r1, column=1 + j, value=h); c.fill, c.font = AZUL, BRANCO_B
for k, a in enumerate(AREAS, r1 + 1):
    p[f"A{k}"] = a
    p[f"B{k}"] = f'=COUNTIF(Leads!$F$2:$F${N+1},A{k})'
    p[f"C{k}"] = f'=COUNTIFS(Leads!$F$2:$F${N+1},A{k},{LR},"Contrato assinado")'
    p[f"D{k}"] = f'=IFERROR(C{k}/B{k},0)'; p[f"D{k}"].number_format = "0.0%"

r2 = r1 + len(AREAS) + 3
for j, h in enumerate(["Origem", "Leads", "Assinados", "Conversão"]):
    c = p.cell(row=r2, column=1 + j, value=h); c.fill, c.font = AZUL, BRANCO_B
for k, o in enumerate(ORIGENS, r2 + 1):
    p[f"A{k}"] = o
    p[f"B{k}"] = f'=COUNTIF(Leads!$E$2:$E${N+1},A{k})'
    p[f"C{k}"] = f'=COUNTIFS(Leads!$E$2:$E${N+1},A{k},{LR},"Contrato assinado")'
    p[f"D{k}"] = f'=IFERROR(C{k}/B{k},0)'; p[f"D{k}"].number_format = "0.0%"

# ---- Metas
m = wb.create_sheet("Metas", 2)
cab(m, ["Responsável", "Meta contratos/mês", "Contratos assinados", "% da meta", "Meta honorários/mês", "Honorários assinados", "% da meta"], [18, 14, 14, 11, 18, 18, 11])
for i in range(2, 5):
    m[f"A{i}"] = f"=Listas!I{i}"; m[f"B{i}"] = 5; m[f"E{i}"] = 30000
    m[f"C{i}"] = f'=COUNTIFS(Leads!$J$2:$J${N+1},A{i},{LR},"Contrato assinado")'
    m[f"D{i}"] = f'=IFERROR(C{i}/B{i},0)'; m[f"D{i}"].number_format = "0%"
    m[f"F{i}"] = f'=SUMIFS(Leads!$M$2:$M${N+1},Leads!$J$2:$J${N+1},A{i},{LR},"Contrato assinado")'
    m[f"G{i}"] = f'=IFERROR(F{i}/E{i},0)'; m[f"G{i}"].number_format = "0%"
    for c in "EF": m[f"{c}{i}"].number_format = BRL
m["A6"] = "Obs.: a contagem soma todo o histórico; filtre a aba Leads por mês de Data entrada para a apuração mensal."

# ---- Recebíveis
rc = wb.create_sheet("Recebiveis", 3)
cab(rc, ["Cliente", "Processo/Serviço", "Tipo honorário", "Valor", "Vencimento", "Status", "Data pagamento", "Dias em atraso"], [26, 26, 15, 15, 12, 15, 13, 12])
for r in range(2, N + 2):
    rc[f"H{r}"] = f'=IF(OR(E{r}="",F{r}="Pago"),"",MAX(0,TODAY()-E{r}))'
    rc[f"D{r}"].number_format = BRL
    for c in "EG": rc[f"{c}{r}"].number_format = "DD/MM/YYYY"
dv(rc, "=Listas!$H$2:$H$5", f"C2:C{N+1}"); dv(rc, "=Listas!$G$2:$G$5", f"F2:F{N+1}")
rc.conditional_formatting.add(f"H2:H{N+1}", FormulaRule(formula=['AND(H2<>"",H2>0)'], fill=vermelho))
rc["A2"] = "Metalúrgica X Ltda"; rc["B2"] = "Partido mensal - nov"; rc["C2"] = "Partido mensal"; rc["D2"] = 6000
rc["E2"] = hoje - timedelta(days=5); rc["F2"] = "Atrasado"
rc.auto_filter.ref = f"A1:H{N+1}"

wb.save(out)
print(f"Planilha gerada: {out}")
