# IA na Escola — Funil de captação B2G

Funil de 5 páginas + backend serverless para captar leads de gestores públicos (secretários, prefeitos, diretores) interessados em implementar o programa IA na Escola em redes municipais.

## Estrutura

```
IAnaEscola/
├── index.html          # Landing institucional (SEO / tráfego orgânico)
├── advertorial.html    # Publi-reportagem estilo portal (tráfego pago)
├── diagnostico.html    # Quiz de 5 perguntas que qualifica o lead
├── contato.html        # Formulário de captação
├── obrigado.html       # Confirmação com protocolo
├── api/
│   └── lead.js         # Serverless Vercel — recebe POST e distribui o lead
├── package.json
├── .env.example        # Template das variáveis de ambiente
└── README.md           # Este arquivo
```

## Fluxo

```
[tráfego pago]  ──►  advertorial.html  ──┐
                                         ├──►  diagnostico.html  ──►  contato.html  ──►  [POST /api/lead]  ──►  obrigado.html
[tráfego org.]  ──►  index.html       ──┘                                                      │
                                                                                               ├── E-mail (Resend)
                                                                                               ├── Google Sheet (opcional)
                                                                                               └── Pushcut (opcional)
```

## Deploy no Vercel (5 minutos)

1. Faça push da pasta `IAnaEscola/` para um repositório GitHub.
2. Em [vercel.com](https://vercel.com) → **New Project** → importe o repo.
3. Em **Environment Variables**, cole as vars do `.env.example` preenchidas.
4. Deploy. Seu endpoint fica em `https://seu-projeto.vercel.app/api/lead`.

Como é tudo HTML estático + 1 função serverless em Node 18, não precisa de build. A pasta `api/` é reconhecida automaticamente pelo Vercel.

## Como receber os leads

O endpoint `api/lead.js` dispara três destinos em paralelo. **Todos são opcionais** — se nenhum for configurado, o lead ainda é aceito e fica logado no Vercel (Logs do projeto). Mas pra operar de verdade, configure pelo menos o Resend.

### 1. E-mail via Resend (recomendado — 2 min)

1. Cadastro grátis em <https://resend.com> (100 e-mails/dia no free).
2. Gere uma **API key** em *Dashboard → API Keys*.
3. Verifique seu domínio em *Domains* (ex: `iaescola.com.br`). Sem domínio verificado, você pode testar usando o remetente padrão `onboarding@resend.dev`.
4. Configure no Vercel:
   - `RESEND_API_KEY` = a chave gerada
   - `RESEND_FROM` = `IA na Escola <leads@iaescola.com.br>` (usa seu domínio)
   - `LEAD_NOTIFY_EMAIL` = seu e-mail pessoal ou do comercial

Cada lead chega com: dados do form, respostas do diagnóstico, IP/referer pra auditoria, e número de protocolo. O *Reply-To* é o e-mail do próprio lead — basta responder.

### 2. Google Sheet (opcional — 5 min)

Se você quer uma planilha com um lead por linha:

1. Crie uma planilha no Google Drive com colunas: `timestamp, protocolo, nome, cargo, orgao, municipio, uf, email, telefone, mensagem, diag_cargo, diag_alunos, diag_bncc, diag_infra, diag_prioridade, origem, ip, referer`.
2. *Extensões → Apps Script*, cole:
   ```js
   function doPost(e) {
     const data = JSON.parse(e.postData.contents);
     const sheet = SpreadsheetApp.getActiveSheet();
     const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
     const row = headers.map(h => data[h] || '');
     sheet.appendRow(row);
     return ContentService.createTextOutput(JSON.stringify({ok:true})).setMimeType(ContentService.MimeType.JSON);
   }
   ```
3. *Implantar → Nova implantação → Tipo: Web app* → *Acesso: Qualquer pessoa* → copie a URL.
4. Configure no Vercel: `GOOGLE_SHEET_WEBHOOK` = URL copiada.

### 3. Pushcut — iPhone ping em tempo real (opcional — 3 min)

Igual ao funil do Bumbum. Cada lead novo vira uma notificação no seu iPhone.

1. App Pushcut → criar notificação "Novo lead IA na Escola".
2. Copiar a *Webhook URL*.
3. Configure no Vercel: `PUSHCUT_WEBHOOK_URL` = URL.

## Testando localmente

```bash
npx vercel dev
# abre em http://localhost:3000
```

Preencha o form de `contato.html` e veja nos logs do terminal o lead chegando.

## Campos capturados

**Formulário:**
- `nome`, `cargo`, `orgao`, `municipio`, `uf`, `email`, `telefone`, `mensagem`

**Do diagnóstico (quiz):**
- `diag_cargo`, `diag_alunos`, `diag_bncc`, `diag_infra`, `diag_prioridade`

**Meta:**
- `origem`, `timestamp`, `ip`, `user_agent`, `referer`, `protocolo`

## Proteções já embutidas

- **Rate limit** in-memory (3 requisições por IP em 10s).
- **Honeypot**: campo `website` invisível. Bots que preenchem recebem 200 OK mas o lead é descartado.
- **Validação** de campos obrigatórios e formato de e-mail.
- **Sanitização** de strings (limite de tamanho, trim).
- **CORS** preparado (desbloqueia em `ALLOWED_ORIGINS` dentro do `api/lead.js` quando publicar).

## Próximos passos sugeridos

- [ ] Plugar um CRM (HubSpot, Pipedrive) se o time comercial crescer.
- [ ] Adicionar Pixel do Meta e tag do Google Analytics 4 para medir conversão.
- [ ] Subir RedTrack/tracking igual fizemos no Bumbum, se rodar tráfego pago.
- [ ] Validar domínio próprio no Resend (`leads@iaescola.com.br`).
- [ ] Conectar Supabase ou Airtable se quiser histórico completo consultável via API.
