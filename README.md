# Cartão Ponto

App (PWA) para registrar o ponto de prestação de serviço com localização GPS e exportar a planilha mensal/anual em Excel.

- `app.html`: fonte do app.
- `sh build.sh`: gera `index.html` (versão instalável, com manifest e service worker).
- Os dados ficam no navegador do celular (localStorage). Use Ajustes → Baixar backup para guardar uma cópia.

## Planilha Google para a empresa

O arquivo `google-sheets/Code.gs` recebe os registros do app numa planilha Google (aba "Resumo", uma aba por ano com os meses em blocos que abrem e fecham, e a aba "Registros (log)"). Cole-o em Extensões → Apps Script da planilha, troque a senha, implante como App da Web (executar como: você; acesso: qualquer pessoa) e cole o endereço e a senha em Ajustes no app.
