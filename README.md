# Pesquisa Reputacional

Aplicação Python que pesquisa marcas parceiras e termos relacionados à reputação exclusivamente via feed RSS do Bing News. Para cada produto, avalia a relevância inicial dos resultados, gera um relatório Excel e pode enviá-lo por e-mail ao responsável.

## Estrutura

```text
.
├── rotina-principal.ipynb  # Ponto de entrada do job na plataforma
├── main.py
├── env/
│   └── config.env.example
├── parceiros/
│   ├── marcas.xlsx
│   └── responsaveis.xlsx
├── logs/            # Um arquivo por execução
├── Resultados/      # Usada apenas com EMAIL_ENABLED=false
├── src/pesquisa_reputacional/
│   ├── app.py       # Leitura, consultas, coleta, avaliação e envio
│   ├── config.py    # Configurações e validação do env/config.env
│   ├── email.py     # Envio SMTP
│   ├── evaluator.py # Etapa modular de avaliação (Strategy)
│   ├── language.py  # Descarte de notícias em outros idiomas
│   ├── model.py     # Modelo dos registros
│   ├── reports.py   # Relatórios Excel por produto (openpyxl)
│   └── engines/
│       └── bing.py  # Requisição e parsing do feed RSS do Bing News
├── tests/
├── .github/workflows/ci.yml
├── pyproject.toml
└── README.md
```

## Requisitos e instalação

- Python 3.11 ou superior (`>=3.11`)
- [uv](https://docs.astral.sh/uv/) (opcional)
- Acesso ao Bing News e ao servidor SMTP configurado (quando o envio de e-mail estiver ativo)

Na raiz do projeto, instale com `uv sync` ou com `python3 -m pip install --user .`.

## Execução

Na plataforma, agende o notebook `rotina-principal.ipynb`. Ele instala as dependências que faltarem, confere os arquivos e executa a rotina sempre que é chamado; a frequência é definida no agendamento (dia primeiro de cada mês). A pesquisa cobre sempre os 30 dias anteriores à execução.

Para executar fora do notebook:

- Com uv: `uv run pesquisa-reputacional`
- Com Python instalado: `python3 main.py`

A coleta é sequencial via RSS (`format=rss`), reutilizando uma sessão HTTP persistente com retries, timeout e atraso entre requisições (sorteado entre 0,5 e 1,5 segundo por padrão).

## Configuração

Copie `env/config.env.example` para `env/config.env` e ajuste os valores. Se esse arquivo não existir, a aplicação procura um `.env` na raiz do projeto ou na pasta pai. As variáveis são:

| Variável | Obrigatória | Descrição |
|---|---|---|
| `EMAIL_ENABLED` | Não (padrão `true`) | `true` envia os e-mails; `false` apenas salva as planilhas em `Resultados/` |
| `SMTP_HOST` | Com envio ativo | Servidor SMTP |
| `SMTP_PORT` | Com envio ativo | Porta SMTP |
| `EMAIL_SENDER` | Com envio ativo | Endereço remetente |
| `EMAIL_CC` | Não | Cópia dos e-mails de **todos** os produtos; separe os endereços por vírgula |
| `EMAIL_SIGNATURE` | Não | Assinatura ao final do e-mail |
| `NEWS_PROXY` | Não | Proxy para acessar o Bing; vazio significa conexão direta |

Em produção, a plataforma acrescenta o prefixo `VDP_` ao nome das variáveis (ex.: `VDP_EMAIL_SENDER`). Todas as variáveis da tabela são aceitas com e sem o prefixo, tanto no ambiente quanto no arquivo. A ordem de prioridade é:

1. Ambiente antes do arquivo.
2. No mesmo lugar, o nome com `VDP_` antes do nome sem prefixo.

Com as variáveis cadastradas no ambiente, o `env/config.env` é dispensável.

O envio SMTP não usa autenticação nem TLS.

As demais configurações ficam em `src/pesquisa_reputacional/config.py`, incluindo caminhos, limite de resultados, período, timeout, retries e atraso.

Para executar sem enviar e-mail em um uso programático, passe `Config(email_enabled=False)` ao chamar `main`.

## Arquivos de entrada

As duas planilhas de `parceiros/` são as únicas versionadas no Git; as geradas pela rotina continuam ignoradas.

Os cabeçalhos são comparados sem diferenciar maiúsculas, acentos e pontuação.

`parceiros/marcas.xlsx` deve conter `Produto` e `Marca/Loja` (ou `MARCA`). É possível informar vários produtos na mesma célula, separados por vírgula ou ponto e vírgula.

Cada marca é combinada com estes termos fixos:

- `acusada`
- `corrupção`
- `denuncia`
- `investigada`
- `condenada`
- `assédio`
- `fraude`
- `Recuperação Judicial`

`parceiros/responsaveis.xlsx` deve conter `Produto`, `Nome do responsável` (ou `RESPONSAVEL`) e `E-mail`. Se um produto tiver mais de uma linha, todos os contatos recebem o mesmo e-mail. Um produto sem responsável é registrado como erro e não é processado; os demais seguem normalmente e a execução termina com falha.

## Avaliação modular (Strategy)

Antes da geração das planilhas, os registros passam por uma etapa de avaliação definida pelo protocolo `RecordEvaluator` em `src/pesquisa_reputacional/evaluator.py`. A estratégia padrão (`BrandMentionEvaluator`) verifica se a marca aparece no título ou no resumo sem descartar nenhum registro:

- `relevância = "alta"` quando a marca é encontrada no título ou resumo, escrita como nome próprio (com maiúscula ou número). Trechos só em minúsculas não contam, para não confundir a marca "Americanas" com "eleições americanas";
- `relevância = "revisar"` quando não é encontrada (ex.: resultados tangenciais), mantendo o registro na aba `Revisar` da planilha.

Essa arquitetura permite plugar futuramente um avaliador baseado em IA passando uma implementação customizada para `main(evaluator=...)` sem alterar o restante do fluxo.

## Saída

É gerada uma planilha por produto, com nomes como `pesquisa_bing_AFILIADOS_20261019_120000.xlsx`, contendo somente notícias encontradas. Marcas sem notícias não aparecem. As notícias ficam em duas abas:

- `Notícias`: citam a marca no título ou no resumo (`relevância = "alta"`);
- `Revisar`: as demais, que podem não ter relação com a marca (`relevância = "revisar"`).

Há uma linha por notícia de cada marca. Quando vários termos encontram a mesma notícia, eles aparecem juntos em `sufixo` (ex.: `fraude, investigada`).

O destino das planilhas depende da configuração:

- Com `EMAIL_ENABLED=true`, as planilhas são criadas em uma pasta temporária, anexadas aos e-mails e eliminadas ao final, mesmo em caso de erro.
- Com `EMAIL_ENABLED=false`, elas permanecem em `Resultados/` para conferência.

Situações por produto:

| Situação | Comportamento |
|---|---|
| Há notícias | E-mail com a planilha anexa |
| Nenhuma notícia | E-mail avisando, sem anexo |
| Parte das consultas falhou | E-mail informa que a pesquisa foi parcial |
| Todas as consultas falharam | Nada é enviado e a execução termina com falha |
| Falha no envio | Os demais produtos seguem e a execução termina com falha |

Cada execução grava `logs/pesquisa_AAAAMMDD_HHMMSS.log` com início, término, consultas com falha e resultado dos envios.

A planilha tem as colunas `fonte`, `marca`, `produto`, `sufixo`, `consulta`, `título`, `resumo`, `origem`, `data_publicação`, `data_texto`, `link`, `data_coleta`, `status_http`, `status`, `erro`, `relevância` e `observação`. Notícias sem data válida são desconsideradas, pois não há como comprovar que são dos últimos 30 dias.

Notícias em outros idiomas também são desconsideradas, porque o Bing trata a preferência por português apenas como sugestão. A identificação usa as palavras mais comuns de cada idioma no título e no resumo e, na dúvida, mantém a notícia. O log informa quantas foram descartadas.

O título do e-mail é `Pesquisa Reputacional Marcas SBB | Dezembro/2026`, com o mês que concentra os 30 dias pesquisados: a execução de 1º de janeiro sai com o mês de dezembro. O produto aparece no texto e no nome do anexo.

Todas as referências de data e hora geradas pela aplicação são padronizadas no fuso horário de Brasília (`America/Sao_Paulo`, com `tzdata` instalado automaticamente no Windows).

## Testes e CI

Os testes unitários e integrados não acessam o Bing nem o SMTP real. Execute a suíte com:

```bash
uv run pytest -v
```

O repositório inclui o workflow `.github/workflows/ci.yml` para executar automaticamente a suíte em `push` e `pull_request` nas versões Python 3.11 e 3.12.

## Observações

O feed RSS do Bing News não é uma API pública comercial garantida e traz aviso de uso pessoal/não comercial em seu cabeçalho XML. Alterações de layout, CAPTCHA, limitação de requisições e políticas de rede podem afetar os resultados; respostas HTML ou de desafio retornadas com HTTP 200 são tratadas como falha e registradas no log como `blocked`.
