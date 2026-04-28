---
name: deploy-coolify
description: Faz deploy do projeto no Coolify. Lê a configuração de .coolify.json, copia os arquivos-fonte para a pasta de deploy, faz commit e push no GitHub, dispara o redeploy via API do Coolify e valida que a URL está respondendo.
argument-hint: "[mensagem de commit]"
arguments: [message]
allowed-tools: Bash Read Write
---

Você é responsável por fazer o deploy deste projeto no Coolify. Siga os passos abaixo com precisão.

## 1. Ler configuração

Leia o arquivo `.coolify.json` na raiz do projeto. Ele tem este formato:

```json
{
  "api_url": "https://deploy.seazone.dev",
  "api_token_env": "COOLIFY_TOKEN",
  "app_uuid": "...",
  "fqdn": "https://...",
  "source_file": "calculadora-pmf.html",
  "deploy_dir": "deploy",
  "deploy_file": "index.html"
}
```

O token da API deve ser lido da variável de ambiente indicada em `api_token_env`. Se a variável não estiver definida, procure o token no arquivo `.coolify.token` (na raiz do projeto). Se nenhum dos dois existir, informe o usuário e pare.

## 2. Copiar arquivo-fonte

Copie `<source_file>` para `<deploy_dir>/<deploy_file>`. Exemplo:
```bash
cp calculadora-pmf.html deploy/index.html
```

## 3. Commit e push

Dentro da pasta `<deploy_dir>`:
```bash
git add .
git commit -m "<message ou 'deploy: update'>"
git push
```

Se o git retornar "nothing to commit", informe o usuário que não há mudanças e pule para a validação.

## 4. Acionar redeploy no Coolify

```bash
curl -s -X POST \
  -H "Authorization: Bearer <token>" \
  "<api_url>/api/v1/applications/<app_uuid>/redeploy"
```

Aguarde o deploy completar verificando o status a cada 5 segundos:
```bash
until [ "$(curl -s -H "Authorization: Bearer <token>" \
  "<api_url>/api/v1/applications/<app_uuid>" | python3 -c \
  "import sys,json; s=json.load(sys.stdin).get('status',''); print('ok' if 'running' in s else 'wait')")" = "ok" ]; do
  echo "Aguardando deploy..."; sleep 5
done
```

Timeout: 3 minutos. Se passar do tempo, informe o usuário e mostre o link do Coolify para verificar manualmente.

## 5. Validar acesso

```bash
curl -s -o /dev/null -w "%{http_code}" "<fqdn>"
```

- `200` → sucesso, informe o usuário com o link `<fqdn>`
- `301` ou `302` → redirecionamento, provavelmente SSL, tudo certo
- Outro → alerta, mas pode ser propagação de DNS ainda

## Saída final

Exiba uma mensagem clara:
```
✅ Deploy concluído!
🔗 <fqdn>
📦 Commit: <hash do commit>
⏱️  Tempo: ~Xs
```

Se algo der errado em qualquer etapa, explique o erro com clareza e sugira o próximo passo.
