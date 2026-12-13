"""Gera as planilhas do projeto:

  planilhas/modelo_controle_financeiro.xlsx  -> base vazia para um cliente novo (sobe no Google Planilhas)
  planilhas/dados_exemplo.xlsx               -> 6 meses de dados FICTÍCIOS para testar o painel
  docs/dados_exemplo.xlsx                    -> cópia usada pela demo no GitHub Pages

Uso:  python scripts/gerar_planilhas.py
Requer: openpyxl
"""
import datetime as dt
import pathlib
import random
import shutil

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

RAIZ = pathlib.Path(__file__).resolve().parent.parent
F = "Arial"
HDR_FILL = PatternFill("solid", fgColor="1F1F26")
HDR_FONT = Font(name=F, bold=True, color="FFD60A")
AZUL = Font(name=F, color="0000FF")
AMARELO = PatternFill("solid", fgColor="FFFF00")
LINHA = Border(bottom=Side(style="thin", color="D0D0D0"))
BRL = 'R$ #,##0.00;-R$ #,##0.00;"-"'
DATA = "dd/mm/yyyy"

CATEGORIAS = [
    ("Recebimento de obra", "Entrada"), ("Recebimento de nota fiscal", "Entrada"), ("Outras entradas", "Entrada"),
    ("Material de construção", "Saída"), ("Mão de obra avulsa", "Saída"), ("Transporte e combustível", "Saída"),
    ("Ferramentas e equipamentos", "Saída"), ("Aluguel de equipamento", "Saída"), ("Alimentação", "Saída"),
    ("Impostos e taxas", "Saída"), ("Administrativo", "Saída"), ("Outras despesas", "Saída"),
]
TABELAS = {
    "Lancamentos": (["ID", "Data", "Tipo", "Categoria", "Obra", "Descricao", "Valor", "Comprovante"],
                    [10, 12, 10, 28, 26, 40, 14, 18], {"G"}, {"B"}),
    "Diarias": (["ID", "Data", "Funcionario", "Obra", "Diaria", "Passagem", "Observacao"],
                [10, 12, 18, 26, 12, 12, 36], {"E", "F"}, {"B"}),
    "Obras": (["Obra", "Local", "Inicio", "Prazo", "Orcamento", "Valor_Contratado", "Funcionarios", "Status"],
              [28, 20, 12, 12, 14, 18, 14, 16], {"E", "F"}, {"C", "D"}),
    "Funcionarios": (["Funcionario", "Diaria_Padrao", "Passagem_Padrao", "Ativo"], [20, 15, 17, 10], {"B", "C"}, set()),
    "Categorias": (["Categoria", "Tipo"], [32, 10], set(), set()),
}


def montar(caminho, leia_me, lancamentos, diarias, obras, funcionarios, marcar_exemplo=False):
    wb = Workbook()
    wl = wb.active
    wl.title = "LEIA-ME"
    wl.column_dimensions["A"].width = 110
    for i, (texto, negrito) in enumerate(leia_me, 1):
        c = wl.cell(row=i, column=1, value=texto)
        c.font = Font(name=F, bold=negrito, size=13 if i == 1 else 11)
        c.alignment = Alignment(wrap_text=True)

    dados = {"Lancamentos": lancamentos, "Diarias": diarias, "Obras": obras,
             "Funcionarios": funcionarios, "Categorias": [list(c) for c in CATEGORIAS]}
    for nome, (cab, larg, dinheiro, datas) in TABELAS.items():
        ws = wb.create_sheet(nome)
        ws.append(cab)
        for j, (h, w) in enumerate(zip(cab, larg), 1):
            c = ws.cell(row=1, column=j)
            c.font, c.fill = HDR_FONT, HDR_FILL
            ws.column_dimensions[c.column_letter].width = w
        ws.freeze_panes = "A2"
        for linha in dados[nome]:
            ws.append(linha)
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.font, c.border = AZUL, LINHA
                if c.column_letter in dinheiro:
                    c.number_format = BRL
                if c.column_letter in datas:
                    c.number_format = DATA
        if marcar_exemplo and nome in ("Lancamentos", "Diarias", "Obras", "Funcionarios") and ws.max_row >= 2:
            for c in ws[2]:
                c.fill = AMARELO
            ws["A2"].comment = Comment("Linha de EXEMPLO mostrando o formato. Apague antes de começar a usar.", "Obra BI")

    # listas de escolha (ajudam quem digita direto na planilha; o app tem as próprias)
    wsl, wsd = wb["Lancamentos"], wb["Diarias"]
    for ws, faixa, formula in [
        (wsl, "C2:C5000", '"Entrada,Saída"'), (wsl, "D2:D5000", "=Categorias!$A$2:$A$200"),
        (wsl, "E2:E5000", "=Obras!$A$2:$A$300"), (wsd, "D2:D5000", "=Obras!$A$2:$A$300"),
        (wsd, "C2:C5000", "=Funcionarios!$A$2:$A$200"),
    ]:
        dv = DataValidation(type="list", formula1=formula, allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(faixa)

    # aba de resumo com fórmulas
    wr = wb.create_sheet("Resumo")
    wr.column_dimensions["A"].width = 34
    for col, w in zip("BCDEF", (18, 16, 20, 12, 16)):
        wr.column_dimensions[col].width = w
    wr["A1"] = "Resumo geral (calculado automaticamente - não digite aqui)"
    wr["A1"].font = Font(name=F, bold=True, size=13)
    linhas = [
        ("Entradas", '=SUMIFS(Lancamentos!G:G,Lancamentos!C:C,"Entrada")', BRL),
        ("Saídas (lançamentos)", '=SUMIFS(Lancamentos!G:G,Lancamentos!C:C,"Saída")', BRL),
        ("Mão de obra (diárias + passagens)", "=SUM(Diarias!E:E)+SUM(Diarias!F:F)", BRL),
        ("Total de saídas", "=B4+B5", BRL),
        ("Resultado", "=B3-B6", BRL),
        ("Margem", '=IF(B3=0,"-",B7/B3)', "0.0%"),
    ]
    for i, (k, f, fmt) in enumerate(linhas, 3):
        wr[f"A{i}"], wr[f"B{i}"] = k, f
        wr[f"B{i}"].number_format = fmt
    for j, h in enumerate(["Obra", "Orçamento", "Gasto total", "Saldo", "% usado", "Entradas"]):
        c = wr.cell(row=11, column=1 + j, value=h)
        c.font, c.fill = HDR_FONT, HDR_FILL
    for k in range(2, 32):
        r = 10 + k
        wr[f"A{r}"] = f'=IF(Obras!A{k}="","",Obras!A{k})'
        wr[f"B{r}"] = f'=IF(A{r}="","",N(Obras!E{k}))'
        wr[f"C{r}"] = (f'=IF(A{r}="","",SUMIFS(Lancamentos!G:G,Lancamentos!C:C,"Saída",Lancamentos!E:E,A{r})'
                       f'+SUMIFS(Diarias!E:E,Diarias!D:D,A{r})+SUMIFS(Diarias!F:F,Diarias!D:D,A{r}))')
        wr[f"D{r}"] = f'=IF(OR(A{r}="",B{r}=0),"",B{r}-C{r})'
        wr[f"E{r}"] = f'=IF(OR(A{r}="",B{r}=0),"",C{r}/B{r})'
        wr[f"F{r}"] = f'=IF(A{r}="","",SUMIFS(Lancamentos!G:G,Lancamentos!C:C,"Entrada",Lancamentos!E:E,A{r}))'
        for col in "BCDF":
            wr[f"{col}{r}"].number_format = BRL
        wr[f"E{r}"].number_format = "0.0%"
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.font.name != F:
                    c.font = Font(name=F, bold=c.font.bold, color=c.font.color, size=c.font.size)
    caminho.parent.mkdir(parents=True, exist_ok=True)
    wb.save(caminho)
    print("gerado:", caminho.relative_to(RAIZ))


def modelo():
    leia = [
        ("Controle financeiro de obras - como funciona", True), ("", False),
        ("Digite só nas abas Lancamentos, Diarias, Obras, Funcionarios e Categorias (no dia a dia, pelo app AppSheet).", False),
        ("  • Lancamentos: toda entrada e todo gasto que não seja diária. Valor sempre positivo; o Tipo diz se entra ou sai.", False),
        ("  • Diarias: cada dia trabalhado por funcionário (diária + passagem), ligado a uma obra.", False),
        ("  • Obras: cadastro de cada obra com orçamento e valor contratado.", False),
        ("Não altere os nomes das abas nem dos cabeçalhos (linha 1): o app e o painel dependem deles.", False),
        ("Linhas em amarelo são EXEMPLO: apague antes de começar.", False),
    ]
    hoje = dt.datetime(2026, 1, 5)
    montar(RAIZ / "planilhas" / "modelo_controle_financeiro.xlsx", leia,
           [["L0001", hoje, "Saída", "Material de construção", "Obra Exemplo", "Cimento e areia", 850.0, None]],
           [["D0001", hoje, "Funcionário Exemplo", "Obra Exemplo", 250, 30, None]],
           [["Obra Exemplo", "Cidade", hoje, dt.datetime(2026, 6, 30), 80000, 110000, 2, "Em andamento"]],
           [["Funcionário Exemplo", 250, 30, "Sim"]], marcar_exemplo=True)


def exemplo():
    random.seed(42)
    fim = dt.datetime(2026, 12, 9)
    obras = [("Residencial Aurora", "Curitiba", dt.datetime(2026, 7, 1), dt.datetime(2027, 3, 30), 120000, 170000, 3, "Em andamento"),
             ("Reforma Casa Batel", "Curitiba", dt.datetime(2026, 8, 10), dt.datetime(2026, 11, 30), 45000, 64000, 2, "Concluída"),
             ("Galpão São José", "São José dos Pinhais", dt.datetime(2026, 9, 1), dt.datetime(2027, 1, 31), 70000, 98000, 2, "Em andamento")]
    funcs = [("Carlos", 250, 30), ("João", 220, 25), ("Pedro", 280, 40)]
    ativa = lambda o, d: o[2] <= d <= min(o[3], fim)

    diarias, d, i = [], dt.datetime(2026, 7, 1), 1
    while d <= fim:
        if d.weekday() < 5:
            for nome, diaria, passagem in funcs:
                abertas = [o for o in obras if ativa(o, d)]
                if abertas and random.random() < 0.5:
                    o = random.choice(abertas)
                    diarias.append([f"D{i:04d}", d, nome, o[0], diaria, passagem + (20 if "São José" in o[0] else 0), None])
                    i += 1
        d += dt.timedelta(days=1)

    lanc = []
    add = lambda d, t, c, o, desc, v: lanc.append([None, d, t, c, o, desc, round(v, 2), None])
    materiais = ["Cimento e areia", "Blocos cerâmicos", "Ferragens", "Tubos e conexões", "Fiação elétrica",
                 "Tinta e massa", "Madeira para forma", "Piso e revestimento"]
    for o in obras:
        d = o[2]
        while d <= min(o[3], fim):
            r = lambda: d + dt.timedelta(days=random.randint(0, 6))
            for _ in range(random.randint(1, 2)):
                add(r(), "Saída", "Material de construção", o[0], random.choice(materiais), random.uniform(400, 2300))
            if random.random() < .7:
                add(r(), "Saída", "Transporte e combustível", o[0], "Combustível caminhonete", random.uniform(180, 420))
            if random.random() < .25:
                add(r(), "Saída", "Aluguel de equipamento", o[0], random.choice(["Betoneira", "Andaime", "Caçamba"]), random.uniform(350, 1400))
            if random.random() < .5:
                add(r(), "Saída", "Alimentação", o[0], "Marmitas da equipe", random.uniform(150, 380))
            d += dt.timedelta(days=14)
    add(dt.datetime(2026, 10, 20), "Saída", "Material de construção", "Galpão São José", "Estrutura metálica do telhado", 22000)
    add(dt.datetime(2026, 11, 18), "Saída", "Ferramentas e equipamentos", "Galpão São José", "Máquina de solda", 3200)
    medicoes = {"Residencial Aurora": [(dt.datetime(2026, m, dd), v) for m, dd, v in
                                       [(7, 25, 20000), (8, 28, 20000), (9, 26, 22000), (10, 28, 22000), (11, 27, 22000)]],
                "Reforma Casa Batel": [(dt.datetime(2026, 8, 15), 16500), (dt.datetime(2026, 10, 1), 16500), (dt.datetime(2026, 11, 30), 31000)],
                "Galpão São José": [(dt.datetime(2026, 9, 10), 26400), (dt.datetime(2026, 11, 10), 26400)]}
    for o, ps in medicoes.items():
        for k, (d, v) in enumerate(ps, 1):
            add(d, "Entrada", "Recebimento de obra", o, f"Medição {k}", v)
    for m in range(7, 13):
        add(dt.datetime(2026, m, 10), "Saída", "Administrativo", None, "Contador", 450)
        add(dt.datetime(2026, m, 20), "Saída", "Impostos e taxas", None, "DAS / Simples Nacional", random.uniform(1800, 3200))
    lanc = sorted([l for l in lanc if l[1] <= fim], key=lambda l: l[1])
    for j, l in enumerate(lanc, 1):
        l[0] = f"L{j:04d}"

    leia = [("DADOS FICTÍCIOS - construtora, obras, pessoas e valores são inventados", True),
            ("Servem para testar o painel com 6 meses de uso. Para um cliente real, use modelo_controle_financeiro.xlsx.", False)]
    destino = RAIZ / "planilhas" / "dados_exemplo.xlsx"
    montar(destino, leia, lanc, diarias, [list(o) for o in obras], [list(f) + ["Sim"] for f in funcs])
    shutil.copy(destino, RAIZ / "docs" / "dados_exemplo.xlsx")


if __name__ == "__main__":
    modelo()
    exemplo()
