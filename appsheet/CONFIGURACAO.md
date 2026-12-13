# Configuração do app no AppSheet

Passo a passo para criar o app de lançamentos em cima da planilha `modelo_controle_financeiro.xlsx`.
Leva uns 30–40 minutos na primeira vez.

> **Plano gratuito:** o AppSheet é grátis no modo *protótipo* (até 10 usuários de teste).
> Não clique em **Deploy**. Uso comercial em escala exige licença paga.

## 1. Planilha no Google

1. Suba `planilhas/modelo_controle_financeiro.xlsx` no Google Drive **da conta da empresa**.
2. Abra e use **Arquivo → Salvar como Planilhas Google**.
3. Apague as linhas de exemplo (em amarelo) e cadastre obras e funcionários.

## 2. Criar o app

1. Na planilha: **Extensões → AppSheet → Criar um app**.
2. Em **Data → Add table**, adicione `Lancamentos`, `Diarias`, `Obras`, `Funcionarios` e `Categorias`.
   Remova a tabela `LEIA-ME`, se ela entrar automaticamente.
3. Em cada tabela, em **Table settings → Localization**, escolha **Portuguese (Brazil)**.
4. Em `Lancamentos`, `Diarias` e `Obras`, deixe **Updates + Adds** e desligue **Deletes**
   (evita exclusão acidental; correções grandes são feitas na planilha).

## 3. Colunas

| Tabela | Coluna | Configuração |
|---|---|---|
| Lancamentos | ID | Key · Text · Initial value `UNIQUEID()` · Show desligado |
| Lancamentos | Data | Date · Initial value `TODAY()` · Required |
| Lancamentos | Tipo | Enum `Entrada`, `Saída` · Input mode **Buttons** |
| Lancamentos | Categoria | Ref → Categorias · **Label** · Dropdown · Required · Valid If `SELECT(Categorias[Categoria], [Tipo] = [_THISROW].[Tipo])` |
| Lancamentos | Obra | Ref → Obras |
| Lancamentos | Descricao | Display name `"Descrição (opcional)"` · não obrigatória |
| Lancamentos | Valor | Price · moeda `R$` · Required · Valid If `[Valor] > 0` · Display name `"Valor (R$)"` |
| Lancamentos | Comprovante | Image · Display name `"Foto do recibo (opcional)"` |
| Diarias | ID | Key · `UNIQUEID()` · Show desligado |
| Diarias | Funcionario | Ref → Funcionarios · **Label** · Display name `"Funcionário"` |
| Diarias | Obra | Ref → Obras |
| Diarias | Diaria | Price `R$` · Initial value `[Funcionario].[Diaria_Padrao]` · Display name `"Diária (R$)"` |
| Diarias | Passagem | Price `R$` · Initial value `[Funcionario].[Passagem_Padrao]` · Display name `"Passagem (R$)"` |
| Obras | Funcionarios | **Number** (o AppSheet tende a adivinhar Ref pelo nome — corrija) |
| Obras | Orcamento / Valor_Contratado | Price `R$` |

## 4. Telas

- **Lançamentos** (deck, Data decrescente, ícone `$`), **Diárias** (deck, ícone de capacete), **Obras** (deck, ícone de prédio).
- No formulário `Lancamentos_Form`: Column order **Manual** → Data, Tipo, **Valor**, Categoria, Obra, Descrição, Comprovante; Display name `Novo lançamento`.
- Desligue **Show action bar** nas listas (menos botões pequenos na tela).

## 5. Visual e acessibilidade

- **Settings → Theme & Brand:** tema **dark**, cor principal amarela, **Text size 24**, *Show view name in header* ligado.
- **Settings → Views → Localization:** traduza os botões do sistema (Save → Salvar, Cancel → Cancelar,
  Yes/No → Sim/Não, Take a Photo → Tirar foto, This entry is required → Preencha este campo, etc.).

## 6. Entregar para o cliente

O app e a planilha devem ficar na **conta Google da empresa**, não na de quem implantou.
Se você criou na sua conta, compartilhe a planilha como editor → **Transferir propriedade**,
convide a conta da empresa no app com **Edit app** e, logada nela, use
**Manage → Collaborate & Publish → Transfer → Request transfer**; depois aprove na sua conta.
