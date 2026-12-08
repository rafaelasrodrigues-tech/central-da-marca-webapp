# Central da Marca · Web App Sincronizado com Google Sheets

Aplicação web mobile-first construída com **HTML, Tailwind CSS, JavaScript e Google Apps Script** para gerenciar prospecção, vendas, tabela de preços e calendário editorial em tempo real direto no celular, com sincronização bidirecional no Google Sheets.

## O que este projeto resolve

- Substitui a navegação pesada em planilhas no celular por uma interface leve e rápida.
- Lê e atualiza em tempo real as abas **Prospecção e Clientes**, **Vendas e Fechamentos**, **Tabela de Preços** e **Calendário Editorial**.
- Centraliza atalhos de gestão e rotina semanal em uma única tela.

## Arquivos do projeto

- `Codigo.gs`: backend em Google Apps Script (`doGet` e funções de leitura e atualização das abas no Sheets).
- `Index.html`: interface mobile-first conectada ao backend via `google.script.run`.

## Como implantar (passo a passo)

1. Crie uma planilha no Google Sheets com as abas `Prospecção e Clientes`, `Vendas e Fechamentos`, `Tabela de Preços` e `Calendário Editorial`.
2. Abra **Extensões > Apps Script** e cole o conteúdo de `Codigo.gs`.
3. Crie um arquivo HTML chamado exatamente `Index` e cole o conteúdo de `Index.html` (substituindo os links `EXEMPLO_ID_*` pelos links dos seus documentos).
4. Clique em **Implantar > Nova implantação > App da Web**, selecione **Executar como: Eu** e **Quem pode acessar: Somente eu** (uso pessoal).
5. Salve a URL `/exec` gerada na tela inicial do celular como atalho.

## Autora

Desenvolvido por **Rafaela Rodrigues** (`@rafaelarodrigues.tech`).
