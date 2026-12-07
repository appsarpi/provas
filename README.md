# Pedringlish — Provas de inglês

Site onde o aluno digita o código da prova, responde e envia.

- `index.html` e `config.js` — página do aluno (GitHub Pages). O link de cada prova é `https://appsarpi.github.io/provas/?c=CODIGO`.
- `apps-script/Code.gs` — backend no Google Apps Script, ligado à planilha "Provas — Aulas de Inglês". Corrige no servidor, então o gabarito nunca vai para o navegador do aluno.
- A criação, edição e o envio das provas ficam na aba **Provas** do Cerebelo.

## Ligar o backend (uma vez)

1. Abra a planilha "Provas — Aulas de Inglês" > Extensões > Apps Script.
2. Apague o conteúdo e cole o `Code.gs`. Salve.
3. Implantar > Nova implantação > tipo **App da Web**. Executar como: **eu**. Quem pode acessar: **qualquer pessoa**. Autorize.
4. Copie o link que termina em `/exec` e cole em `config.js`.
