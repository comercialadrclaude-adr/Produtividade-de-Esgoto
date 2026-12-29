# Produtividade de Esgoto

Painel estático (GitHub Pages) de produtividade da execução de esgoto: lê as planilhas de uma pasta do PC
(OS executadas, base de ligações, Till compartilhado / Til existente e faturamento) com Python (Pyodide) no navegador.

- `produtividade-esgoto.html` — o painel (abas Produtividade, Logradouros, Faturamento e Dados)
- `analisador.worker.js` — Web Worker que carrega o Pyodide e lê as planilhas
- `pacote/leitura.py` e `pacote/regras.json` — leitura e regras
- `.nojekyll` — necessário para o GitHub Pages servir a pasta `pacote`

As planilhas de clientes nunca vão para o repositório (veja `.gitignore`).
