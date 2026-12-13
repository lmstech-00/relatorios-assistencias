# Relatório de reuniões

App web (PWA) para registrar a assistência das reuniões — presencial e Zoom — e gerar o relatório mensal, com sincronização em uma planilha do Google Sheets.

**Site:** https://lmstech-00.github.io/relatorios-assistencias/

## Funcionalidades
- Formulário com detecção automática do tipo pela data (sábado/domingo = fim de semana), tipo "Especial" com comentário
- Contador do presencial (+1, +5, +10) e cálculo do Zoom pela enquete ("quantas pessoas assistem na sua casa?")
- Mensagem pronta para o WhatsApp
- Relatório mensal: reuniões, assistência total e média por tipo (meio e fim de semana)
- Sincronização com Google Sheets via Apps Script (abas "Relatório" e "Reuniões"), com fila offline
- PWA instalável, funciona sem internet

## Estrutura
- `index.html` — o app (HTML, CSS e JS puros, sem dependências)
- `sw.js` — service worker (cache do app para uso offline)
- `manifest.webmanifest` e `icons/` — instalação como app
- `apps-script/Code.gs` — script que transforma a planilha no banco de dados

## Configurar a planilha
1. Na planilha: **Extensões → Apps Script**, cole `apps-script/Code.gs` e troque o `PIN`.
2. **Implantar → Nova implantação → App da Web** (Executar como: Eu · Acesso: Qualquer pessoa).
3. No site, abra "Conectar à planilha" e cole a URL do App da Web e o PIN.

Os dados das reuniões ficam apenas na sua planilha e no aparelho de quem usa — nunca neste repositório.
