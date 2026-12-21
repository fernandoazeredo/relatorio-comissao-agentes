# Relatório de Comissão de Agentes

Aplicativo estático para elaboração, importação e exportação de relatórios de comissões de agentes da Marques & Müller.

## Funcionalidades

- Cadastro de lançamentos com data, histórico, débito e crédito.
- Cálculo automático dos saldos por lançamento e do saldo final.
- Relação entre agente e conta contábil.
- Importação de planilhas Excel e relatórios PDF compatíveis.
- Leitura de todas as abas do Excel, com seletor de agente e um PDF por agente (em branco se não houver lançamentos).
- Pagamento lançado a partir da linha TOTAL (DATA REPASSE e VALOR CREDITADO).
- Agente e conta contábil encontrados por semelhança com o nome da planilha.
- Exportação do relatório para Excel e PDF.
- Ordenação dos lançamentos por data.
- Modo claro e escuro durante a sessão atual.
- Layout responsivo para computador, notebook, tablet e celular.

## Arquitetura

O projeto utiliza somente HTML, CSS e JavaScript. O Firebase é utilizado exclusivamente para Hosting. Não há Firestore, Realtime Database, Authentication ou Storage.

Os dados do relatório permanecem apenas na memória enquanto a página está aberta. O aplicativo não utiliza `localStorage` nem `sessionStorage`.

## Dependências públicas

- SheetJS/XLSX 0.17.0
- jsPDF 2.5.1
- jsPDF-AutoTable 3.5.28
- PDF.js 3.11.174

## Endereços oficiais

- GitHub: https://github.com/fernandoazeredo/relatorio-comissao-agentes
- Firebase Project ID: `relatorio-comissao-agentes`
- Hosting: https://relatorio-comissao-agentes.web.app
- Pasta local: `D:\APLICATIVOS - DEPLOY\relatorio-comissao-agentes`

## Publicação no Firebase

No PowerShell, dentro da pasta oficial:

```powershell
Unblock-File .\DEPLOY_FIREBASE.ps1
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force
.\DEPLOY_FIREBASE.ps1 -FirebaseProjectId "relatorio-comissao-agentes"
```
