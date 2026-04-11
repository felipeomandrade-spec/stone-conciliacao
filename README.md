# Stone → Conta Azul | Conciliação Automática

Aplicação web que importa o relatório de vendas da Stone (.xlsx),
calcula taxas e datas de recebimento automaticamente e envia os
lançamentos direto para o Conta Azul via API.

---

## O que a aplicação faz

- Lê o Excel exportado do portal Stone
- Calcula o valor líquido real de cada transação:
  - **Cartão (crédito/débito):** usa a coluna `DESCONTO UNIFICADO`
  - **PIX:** usa a coluna `DESCONTO DE MDR`
- Calcula a data de recebimento correta:
  - **PIX:** mesmo dia da venda
  - **Cartão:** próximo dia útil (D+1), pulando fins de semana e feriados nacionais
- Envia os lançamentos ao Conta Azul como **Contas a Receber** com valor líquido, taxa e datas corretas

---

## Pré-requisitos

1. Conta no **Railway** (railway.app) — plano gratuito ou Starter ~US$5/mês
2. Conta de desenvolvedor no **Conta Azul** com um App criado no portal:
   https://developers.contaazul.com

---

## Passo 1 — Criar o App no Conta Azul

1. Acesse https://developers.contaazul.com
2. Clique em **"Criar aplicativo"**
3. Preencha:
   - Nome: `Stone Conciliação`
   - URL de callback/redirect: `https://SEU-DOMINIO.up.railway.app/callback`
     *(você vai preencher o domínio real após o deploy no Railway)*
4. Salve e anote:
   - **Client ID**
   - **Client Secret**

---

## Passo 2 — Deploy no Railway

1. Acesse https://railway.app e crie uma conta gratuita
2. Clique em **"New Project" → "Deploy from GitHub"**
   - Ou clique em **"New Project" → "Deploy from template"** e use "Python"
3. Faça upload do código desta pasta (via GitHub ou drag & drop)
4. Vá em **"Variables"** e adicione as seguintes variáveis de ambiente:

```
SECRET_KEY        = qualquer-string-aleatoria-longa-ex-abc123xyz789
APP_PASSWORD      = sua-senha-de-acesso-ao-painel
CA_CLIENT_ID      = (Client ID do App que você criou no Conta Azul)
CA_CLIENT_SECRET  = (Client Secret do App que você criou no Conta Azul)
CA_REDIRECT_URI   = https://SEU-DOMINIO.up.railway.app/callback
```

5. O Railway vai fazer o deploy automaticamente
6. Copie o domínio gerado (ex: `stone-conciliacao.up.railway.app`)
7. **Volte ao Conta Azul** e atualize a URL de callback com o domínio real

---

## Passo 3 — Usar a aplicação

1. Acesse `https://SEU-DOMINIO.up.railway.app`
2. Faça login com a senha definida em `APP_PASSWORD`
3. Clique em **"Conectar Conta Azul"** e autorize o acesso
4. Exporte o relatório `.xlsx` do portal Stone
5. Arraste o arquivo na aplicação
6. Confira as vendas, selecione conta financeira e categoria
7. Clique em **"Enviar lançamentos"** — pronto!

---

## Variáveis de ambiente — resumo

| Variável         | Descrição                                      | Exemplo                        |
|-----------------|------------------------------------------------|-------------------------------|
| `SECRET_KEY`    | Chave secreta Flask (qualquer string longa)    | `minha-chave-super-secreta`   |
| `APP_PASSWORD`  | Senha de login do painel                       | `minhasenha2025`              |
| `CA_CLIENT_ID`  | Client ID do App no Conta Azul                 | `abc123...`                   |
| `CA_CLIENT_SECRET` | Client Secret do App no Conta Azul          | `xyz789...`                   |
| `CA_REDIRECT_URI`  | URL de callback (seu domínio + /callback)   | `https://app.railway.app/callback` |

---

## Alternativa — Render.com

O processo é idêntico ao Railway:
1. Crie uma conta em https://render.com
2. Crie um **Web Service** apontando para este repositório
3. Build command: `pip install -r requirements.txt`
4. Start command: `gunicorn app:app --bind 0.0.0.0:$PORT`
5. Adicione as mesmas variáveis de ambiente

---

## Dúvidas frequentes

**A aplicação perde as vendas quando eu fecho o navegador?**
Sim — as vendas ficam na sessão do navegador. Importe e envie no mesmo acesso.
Para persistência entre sessões, entre em contato para adicionar um banco de dados simples.

**Posso importar arquivos de períodos diferentes?**
Sim. Cada novo upload soma as vendas às existentes. Use "Limpar" para recomeçar.

**E se a sexta-feira for véspera de feriado na segunda?**
O sistema verifica feriados automaticamente e pula para o próximo dia útil disponível.

**Como renovar o acesso ao Conta Azul?**
O token é renovado automaticamente. Se expirar (após ~60 dias sem uso), basta clicar
em "Conectar Conta Azul" novamente.
