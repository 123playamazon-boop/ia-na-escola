// IA na Escola — Lead capture endpoint
// Deployed at /api/lead on Vercel
// Triggered by POST from contato.html
//
// Env vars suportadas (todas opcionais — liga o que quiser):
//   LEAD_NOTIFY_EMAIL       → e-mail que recebe notificação de novo lead
//   RESEND_API_KEY          → chave da Resend (https://resend.com) para envio
//   RESEND_FROM             → remetente verificado na Resend (ex: "IA na Escola <leads@iaescola.com.br>")
//   GOOGLE_SHEET_WEBHOOK    → URL do Apps Script que grava na planilha
//   PUSHCUT_WEBHOOK_URL     → Pushcut pra notificar iPhone (igual ao funil Bumbum)
//
// Se nenhuma env var estiver configurada, o lead ainda é aceito (status 200)
// e logado no Vercel — você nunca perde o lead.

export const config = {
  api: { bodyParser: true },
};

const ALLOWED_ORIGINS = [
  // adicione aqui seus domínios de produção quando publicar
  // 'https://iaescola.com.br',
  // 'https://www.iaescola.com.br',
];

function applyCors(req, res) {
  const origin = req.headers.origin || '';
  if (!ALLOWED_ORIGINS.length || ALLOWED_ORIGINS.includes(origin)) {
    res.setHeader('Access-Control-Allow-Origin', origin || '*');
  }
  res.setHeader('Access-Control-Allow-Methods', 'POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
}

function isValidEmail(s) {
  return typeof s === 'string' && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(s.trim());
}

function sanitize(v, max = 500) {
  if (v == null) return '';
  return String(v).trim().slice(0, max);
}

// Simple in-memory rate limit (per cold start) — defense against obvious abuse.
// For real rate limiting use Upstash/Vercel KV.
const recentHits = new Map();
function rateLimited(ip) {
  const now = Date.now();
  const windowMs = 10_000; // 10s
  const maxHits = 3;
  const arr = (recentHits.get(ip) || []).filter((t) => now - t < windowMs);
  arr.push(now);
  recentHits.set(ip, arr);
  return arr.length > maxHits;
}

export default async function handler(req, res) {
  applyCors(req, res);
  if (req.method === 'OPTIONS') return res.status(204).end();
  if (req.method !== 'POST') {
    return res.status(405).json({ error: 'Method Not Allowed' });
  }

  // Rate limit
  const ip =
    (req.headers['x-forwarded-for'] || '').split(',')[0].trim() ||
    req.socket?.remoteAddress ||
    'unknown';
  if (rateLimited(ip)) {
    return res.status(429).json({ error: 'Too many requests' });
  }

  const body = req.body || {};

  // Honeypot (opcional — se quiser, adiciono um campo oculto no form)
  if (body.website) {
    console.log('[lead] honeypot triggered from', ip);
    return res.status(200).json({ ok: true }); // finge sucesso pra bots
  }

  // Validação dos campos obrigatórios
  const lead = {
    nome: sanitize(body.nome, 120),
    cargo: sanitize(body.cargo, 120),
    orgao: sanitize(body.orgao, 160),
    municipio: sanitize(body.municipio, 120),
    uf: sanitize(body.uf, 2),
    email: sanitize(body.email, 160).toLowerCase(),
    telefone: sanitize(body.telefone, 40),
    mensagem: sanitize(body.mensagem, 2000),
    // Dados do diagnóstico (quiz)
    diag_cargo: sanitize(body.diag_cargo, 200),
    diag_alunos: sanitize(body.diag_alunos, 200),
    diag_bncc: sanitize(body.diag_bncc, 200),
    diag_infra: sanitize(body.diag_infra, 200),
    diag_prioridade: sanitize(body.diag_prioridade, 200),
    // Meta
    origem: sanitize(body.origem, 80) || 'funil-iaescola',
    timestamp: new Date().toISOString(),
    ip,
    user_agent: sanitize(req.headers['user-agent'], 300),
    referer: sanitize(req.headers['referer'] || req.headers['referrer'], 300),
  };

  if (!lead.nome || !lead.cargo || !lead.municipio || !lead.uf) {
    return res.status(400).json({ error: 'Campos obrigatórios ausentes' });
  }
  if (!isValidEmail(lead.email)) {
    return res.status(400).json({ error: 'E-mail inválido' });
  }
  if (!lead.telefone) {
    return res.status(400).json({ error: 'Telefone obrigatório' });
  }

  // Gera número de protocolo
  const protocolo =
    'IAE-' +
    new Date().getFullYear() +
    '-' +
    Math.floor(100000 + Math.random() * 900000);
  lead.protocolo = protocolo;

  console.log('[lead] novo lead recebido', {
    protocolo,
    nome: lead.nome,
    email: lead.email,
    municipio: `${lead.municipio}/${lead.uf}`,
    cargo: lead.cargo,
    origem: lead.origem,
  });

  // Dispara os destinos em paralelo — nenhum bloqueia os outros
  const results = await Promise.allSettled([
    sendEmail(lead),
    saveToSheet(lead),
    pushToIphone(lead),
  ]);

  results.forEach((r, i) => {
    const name = ['email', 'sheet', 'pushcut'][i];
    if (r.status === 'rejected') {
      console.error(`[lead] ${name} failed:`, r.reason?.message || r.reason);
    } else if (r.value === 'skipped') {
      console.log(`[lead] ${name} skipped (env var não configurada)`);
    } else {
      console.log(`[lead] ${name} ok`);
    }
  });

  return res.status(200).json({ ok: true, protocolo });
}

// --- Destino 1: E-mail via Resend -------------------------------------------
async function sendEmail(lead) {
  const apiKey = process.env.RESEND_API_KEY;
  const to = process.env.LEAD_NOTIFY_EMAIL;
  const from = process.env.RESEND_FROM || 'IA na Escola <onboarding@resend.dev>';
  if (!apiKey || !to) return 'skipped';

  const html = `
    <div style="font-family:system-ui,Arial,sans-serif;max-width:640px;margin:auto;color:#111">
      <div style="background:#0B3D91;color:#fff;padding:20px 24px;border-radius:10px 10px 0 0">
        <h2 style="margin:0;font-size:20px">🎓 Novo lead — IA na Escola</h2>
        <div style="font-size:13px;opacity:.85;margin-top:4px">Protocolo ${lead.protocolo} · ${lead.timestamp}</div>
      </div>
      <div style="border:1px solid #E5E7EB;border-top:0;padding:24px;border-radius:0 0 10px 10px">
        <h3 style="margin:0 0 12px;font-size:16px;color:#0B3D91">Contato</h3>
        <table style="width:100%;border-collapse:collapse;font-size:14px">
          ${row('Nome', lead.nome)}
          ${row('Cargo', lead.cargo)}
          ${row('Órgão', lead.orgao)}
          ${row('Município / UF', `${lead.municipio} / ${lead.uf}`)}
          ${row('E-mail', `<a href="mailto:${lead.email}">${lead.email}</a>`)}
          ${row('WhatsApp', `<a href="https://wa.me/55${lead.telefone.replace(/\D/g,'')}">${lead.telefone}</a>`)}
        </table>

        ${lead.mensagem ? `
          <h3 style="margin:20px 0 8px;font-size:16px;color:#0B3D91">Mensagem do lead</h3>
          <div style="background:#F9FAFB;padding:14px;border-radius:6px;border-left:4px solid #0B3D91;font-size:14px;white-space:pre-wrap">${escapeHtml(lead.mensagem)}</div>
        ` : ''}

        <h3 style="margin:24px 0 8px;font-size:16px;color:#0B3D91">Diagnóstico preenchido</h3>
        <table style="width:100%;border-collapse:collapse;font-size:14px">
          ${row('Cargo (quiz)', lead.diag_cargo || '—')}
          ${row('Tamanho da rede', lead.diag_alunos || '—')}
          ${row('Situação BNCC', lead.diag_bncc || '—')}
          ${row('Infraestrutura', lead.diag_infra || '—')}
          ${row('Prioridade', lead.diag_prioridade || '—')}
        </table>

        <h3 style="margin:24px 0 8px;font-size:16px;color:#0B3D91">Metadados</h3>
        <table style="width:100%;border-collapse:collapse;font-size:13px;color:#6B7280">
          ${row('Origem', lead.origem)}
          ${row('IP', lead.ip)}
          ${row('Referer', lead.referer || '—')}
          ${row('User-Agent', lead.user_agent || '—')}
        </table>

        <div style="margin-top:24px;padding-top:16px;border-top:1px solid #E5E7EB;font-size:12px;color:#6B7280">
          Responda em até 24h úteis. Este lead foi capturado pelo funil IA na Escola.
        </div>
      </div>
    </div>
  `;

  const text =
    `Novo lead — IA na Escola (Protocolo ${lead.protocolo})\n\n` +
    `Nome: ${lead.nome}\nCargo: ${lead.cargo}\nÓrgão: ${lead.orgao}\n` +
    `Município: ${lead.municipio}/${lead.uf}\nE-mail: ${lead.email}\nWhatsApp: ${lead.telefone}\n` +
    (lead.mensagem ? `\nMensagem:\n${lead.mensagem}\n` : '') +
    `\nDiagnóstico:\n - Cargo: ${lead.diag_cargo || '—'}\n - Rede: ${lead.diag_alunos || '—'}\n - BNCC: ${lead.diag_bncc || '—'}\n - Infra: ${lead.diag_infra || '—'}\n - Prioridade: ${lead.diag_prioridade || '—'}\n`;

  const r = await fetch('https://api.resend.com/emails', {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${apiKey}`,
      'Content-Type': 'application/json',
    },
    body: JSON.stringify({
      from,
      to: [to],
      reply_to: lead.email,
      subject: `[IA na Escola] Novo lead: ${lead.nome} — ${lead.municipio}/${lead.uf}`,
      html,
      text,
    }),
  });
  if (!r.ok) {
    const body = await r.text();
    throw new Error(`Resend ${r.status}: ${body}`);
  }
  return 'ok';
}

function row(k, v) {
  return `<tr>
    <td style="padding:6px 0;color:#6B7280;width:140px;vertical-align:top">${k}</td>
    <td style="padding:6px 0;color:#111;font-weight:600">${v}</td>
  </tr>`;
}
function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, (c) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;',
  }[c]));
}

// --- Destino 2: Google Sheet via Apps Script Webhook ------------------------
async function saveToSheet(lead) {
  const url = process.env.GOOGLE_SHEET_WEBHOOK;
  if (!url) return 'skipped';

  const r = await fetch(url, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(lead),
  });
  if (!r.ok) {
    throw new Error(`Google Sheet webhook ${r.status}`);
  }
  return 'ok';
}

// --- Destino 3: Pushcut (notificação no iPhone) -----------------------------
async function pushToIphone(lead) {
  const url = process.env.PUSHCUT_WEBHOOK_URL;
  if (!url) return 'skipped';

  const r = await fetch(url, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      title: `🎓 Novo lead IA na Escola`,
      text: `${lead.nome} · ${lead.cargo} · ${lead.municipio}/${lead.uf}`,
      input: lead.email,
    }),
  });
  if (!r.ok) throw new Error(`Pushcut ${r.status}`);
  return 'ok';
}
