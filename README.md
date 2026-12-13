# Obra BI — controle financeiro de obras com custo zero

BI de custos para **pequenas construtoras e empreiteiros** que hoje controlam tudo no papel e não pagam licença de software.
Os lançamentos são feitos num app no celular, os dados ficam numa planilha do Google, e um painel em HTML mostra
lucro, custo por obra, orçamento × gasto e mão de obra, com exportação em PDF/JPG e backup local.

> Projeto nascido de um caso real. **Todos os dados, nomes de obras e pessoas deste repositório são fictícios.**

**▶ [Ver a demo](https://SEU-USUARIO.github.io/obra-bi/)**: abra e clique em *Ver com dados de exemplo*.

![Painel com dados de exemplo](docs/img/painel.png)

## O problema

- Quem cuida das contas é uma pessoa idosa, que anota tudo no papel.
- A empresa não tem Excel e não quer pagar nenhuma licença.
- A planilha antiga não tinha datas, misturava gastos da casa com os da empresa e não ligava gastos a obras,
  então era impossível saber quais obras davam lucro.

## A solução

```mermaid
flowchart LR
    A[📱 App AppSheet<br/>lançamentos e diárias] -->|grava| B[(Google Planilhas<br/>conta da empresa)]
    B -->|download .xlsx| C[💻 Painel HTML<br/>offline, no navegador]
    C --> D[📄 PDF / 🖼️ JPG]
    C --> E[💾 Backup .xlsx local]
```

| Camada | Ferramenta | Por quê |
|---|---|---|
| Entrada de dados | **AppSheet** (plano gratuito) | Formulário no celular com botões grandes, listas fechadas e validação, para quem não usa planilha |
| Armazenamento | **Google Planilhas** | Gratuito, na nuvem, com histórico de versões |
| Modelagem | 5 tabelas: `Lancamentos`, `Diarias`, `Obras`, `Funcionarios`, `Categorias` | Fato + dimensões simples; aba `Resumo` com `SUMIFS` para conferência |
| BI | **HTML + JS em um único arquivo** (SheetJS, Chart.js, jsPDF, html2canvas embutidos) | Abre com dois cliques, funciona sem internet, nada é enviado a servidor |

### O que o painel mostra

- Entradas, saídas, resultado, margem e mão de obra, com filtros por **mês** e por **obra**
- Entradas × saídas por mês e saídas por categoria
- **Orçamento × gasto por obra**, com alerta a partir de 80% do orçamento e prazo restante
- Mão de obra por funcionário e resultado por obra
- **Pontos de atenção**: lançamentos sem data, sem obra ou acima do orçamento
- Lista de movimentos com busca
- **Relatório em PDF** (resumo visual + tabela de movimentos) e **JPG** (para WhatsApp)
- **Backup .xlsx** com lembrete quando passa de 7 dias sem backup

<p>
<img src="docs/img/relatorio_pdf.png" alt="Relatório em PDF" width="720">
</p>

## Decisões de projeto

- **Custo zero de licença** era requisito. Avaliei Looker Studio, LibreOffice, Excel Online, site HTML e AppSheet.
  A combinação AppSheet + HTML equilibra facilidade para quem lança e controle para quem analisa.
- **Privacidade:** o painel não publica dados. A atualização padrão é manual (baixar o .xlsx). Publicar a planilha
  na web automatiza, mas expõe os dados para quem tiver o link, então fica como opção consciente.
- **Usabilidade para pessoa idosa:** texto grande, tema escuro com alto contraste, botões *Entrada/Saída*,
  diária e passagem preenchidas pelo cadastro do funcionário, exclusão desligada no app.
- **Os dados são do cliente:** app e planilha ficam na conta Google da empresa, com o implantador só como coautor.

## Como usar

```bash
# 1. Gerar as planilhas (modelo em branco + exemplo fictício)
pip install openpyxl
python scripts/gerar_planilhas.py

# 2. Gerar o painel (baixa as bibliotecas do npm e embute tudo em um .html)
python scripts/build_painel.py      # -> docs/index.html
```

- Abra `docs/index.html` no navegador e carregue `planilhas/dados_exemplo.xlsx`.
- Para um cliente real, siga [appsheet/CONFIGURACAO.md](appsheet/CONFIGURACAO.md).

## Estrutura

```
painel/painel_template.html   código-fonte do painel (bibliotecas entram no build)
scripts/build_painel.py       gera docs/index.html (arquivo único, offline)
scripts/gerar_planilhas.py    gera o modelo em branco e os dados fictícios
planilhas/                    modelo_controle_financeiro.xlsx e dados_exemplo.xlsx
appsheet/CONFIGURACAO.md      passo a passo do app
docs/                         demo publicada no GitHub Pages
```

## Limitações e próximos passos

- O AppSheet gratuito serve para protótipo. Uso comercial em escala exige licença ou outra camada de entrada.
- A atualização do painel é manual. O próximo passo é um Apps Script que exporta um .xlsx por dia para uma pasta
  do Drive sincronizada com o PC (automático e privado).
- Para vários clientes: app-mestre clonável e, no futuro, uma aplicação web própria com banco de dados.

## Licença

[MIT](LICENSE)
