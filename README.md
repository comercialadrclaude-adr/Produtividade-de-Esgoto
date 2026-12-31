# Produtividade de Esgoto

Painel estático (GitHub Pages) de produtividade da execução de esgoto: lê as planilhas de uma pasta do PC
(OS executadas, base de ligações, Till compartilhado / Til existente e faturamento) com Python (Pyodide) no navegador.

- `produtividade-esgoto.html` — o painel (abas Produtividade, Logradouros, Faturamento e Dados)
- `analisador.worker.js` — Web Worker que carrega o Pyodide e lê as planilhas
- `pacote/leitura.py` e `pacote/regras.json` — leitura e regras
- `.nojekyll` — necessário para o GitHub Pages servir a pasta `pacote`

As planilhas de clientes nunca vão para o repositório (veja `.gitignore`).

## Pasta conectada na Central de links

O painel não tem botão de conectar pasta. A pasta é conectada uma vez, na [Central de links](https://comercialadrclaude-adr.github.io/Central-Comercial/), e vale para todos os painéis do mesmo endereço (Chrome ou Edge).

- **Onde fica:** IndexedDB `aguas_central_pasta` (versão 1), loja `pasta`, chave `raiz`. Não mude esses nomes. A pasta que o painel guardava antes só é usada quando a Central não tem nenhuma.
- **Qual pasta é lida:** a subpasta com "Produtividade" e "Esgoto" no nome. A busca olha só o nome das pastas, até 3 níveis abaixo da conectada, e ignora as que começam com ponto. Sem achar, lê a pasta toda.
- **Permissão:** com "Permitir em todas as visitas" a pasta abre sozinha. Sem isso, aparece o botão "Carregar a pasta", e o primeiro clique em qualquer lugar também carrega.
- **Data embaixo do nome:** a data de modificação do arquivo mais recente entre os carregados.
- **Código:** `pasta-do-painel.js`, igual em todos os repositórios de painéis. Ao mudar, copie para os outros.

## Leitura rápida dos arquivos .xlsx

`pacote/excel_rapido.py` (o mesmo arquivo nos painéis de Prévia, Corte e Produtividade de Esgoto) lê o .xlsx pelo `python-calamine`, que vem no próprio Pyodide, e acha o cabeçalho lendo só as primeiras linhas. O resultado é o mesmo do openpyxl; quando o arquivo tem algo que os dois tratam diferente, é grande demais para a memória ou o calamine não carrega, a leitura segue pelo openpyxl.
