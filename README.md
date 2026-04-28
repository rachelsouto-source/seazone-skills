# seazone-skills

Skills internas da Seazone para uso com Claude Code.

## Instalação

```bash
claude plugin install seazone-tech/seazone-skills
```

Ou via `--plugin-dir` para testar localmente:

```bash
claude --plugin-dir ./seazone-skills
```

## Skills disponíveis

### `/seazone-skills:deploy-coolify`

Faz deploy de um projeto no Coolify em um único comando.

**O que a skill faz automaticamente:**
1. Lê a config de `.coolify.json`
2. Copia o arquivo-fonte para a pasta de deploy
3. Faz commit e push no GitHub
4. Aciona o redeploy via API do Coolify
5. Monitora até o deploy completar
6. Valida que a URL está respondendo

**Setup por projeto:**

1. Crie `.coolify.json` na raiz do projeto:

```json
{
  "api_url": "https://deploy.seazone.dev",
  "api_token_env": "COOLIFY_TOKEN",
  "app_uuid": "SEU_APP_UUID",
  "fqdn": "https://seu-app.seazone.dev",
  "source_file": "index.html",
  "deploy_dir": "deploy",
  "deploy_file": "index.html"
}
```

2. Defina o token como variável de ambiente:

```bash
export COOLIFY_TOKEN="seu_token_aqui"
```

Ou crie o arquivo `.coolify.token` (adicione ao `.gitignore`):

```
seu_token_aqui
```

**Uso:**

```
/deploy-coolify
/deploy-coolify fix: corrige cálculo de CA
```
