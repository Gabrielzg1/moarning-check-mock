# Mock - Morning Check no Teams

Demo simples para apresentar a ideia de um **morning check** dentro de um app/aba do Microsoft Teams.

## O que este mock faz

- Inicializa o contexto com `microsoftTeams.app.initialize()`
- Tenta ler contexto com `microsoftTeams.app.getContext()`
- Tenta obter token com `microsoftTeams.authentication.getAuthToken()`
- Exibe **dados fictícios** de morning check em interface com **Tailwind CSS**
- Se estiver fora do Teams, usa fallback local (contexto e token fictícios) para facilitar a demo

## Como rodar localmente

1. Abra a pasta do projeto.
2. Suba um servidor local estático.

Exemplo com Node:

```bash
npx serve .
```

Depois, abra a URL local mostrada no terminal (ex.: `http://localhost:3000`).

## Arquivos principais

- `index.html` -> estrutura da página e Tailwind via CDN
- `app.js` -> inicialização do Teams SDK, leitura de contexto, token e render dos dados fictícios
