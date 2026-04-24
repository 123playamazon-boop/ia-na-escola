#!/usr/bin/env bash
# ================================================================
# IA na Escola — Deploy automático (GitHub + Vercel)
# ================================================================
# Rode UMA VEZ:  bash deploy.sh
# Depois disso, pra atualizar: git push (rebuild no Vercel é automático)
# ================================================================

set -e

REPO_NAME="ia-na-escola"
REPO_VISIBILITY="public"   # troque para "private" se quiser
COMMIT_MSG="Initial commit: IA na Escola funnel"

# cores terminal
B=$'\033[1m'; R=$'\033[0m'; G=$'\033[32m'; Y=$'\033[33m'; X=$'\033[31m'

echo "${B}==> IA na Escola — deploy para GitHub + Vercel${R}"

# ---------------- checagens ----------------
need() {
  command -v "$1" >/dev/null 2>&1 || {
    echo "${X}✗ '$1' não está instalado.${R}"
    echo "  Instale com: $2"
    exit 1
  }
}
need git    "já vem no macOS (ou brew install git)"
need gh     "brew install gh"
need vercel "npm i -g vercel"

echo "${G}✓${R} git, gh e vercel encontrados"

# auth gh
if ! gh auth status >/dev/null 2>&1; then
  echo "${Y}→ Você precisa autenticar no GitHub primeiro.${R}"
  gh auth login
fi
GH_USER=$(gh api user -q .login)
echo "${G}✓${R} GitHub autenticado como ${B}${GH_USER}${R}"

# auth vercel
if ! vercel whoami >/dev/null 2>&1; then
  echo "${Y}→ Você precisa autenticar no Vercel primeiro.${R}"
  vercel login
fi
VC_USER=$(vercel whoami 2>/dev/null)
echo "${G}✓${R} Vercel autenticado como ${B}${VC_USER}${R}"

# ---------------- cd na pasta do script ----------------
cd "$(dirname "$0")"
echo "${G}✓${R} trabalhando em $(pwd)"

# ---------------- git ----------------
if [ ! -d .git ]; then
  echo "${B}→ git init${R}"
  git init -b main >/dev/null
fi

# garante identidade git (usa a do gh se não houver)
if [ -z "$(git config user.name)" ]; then
  git config user.name  "$GH_USER"
fi
if [ -z "$(git config user.email)" ]; then
  GH_EMAIL=$(gh api user/emails -q '.[] | select(.primary==true).email' 2>/dev/null || echo "$GH_USER@users.noreply.github.com")
  git config user.email "$GH_EMAIL"
fi

echo "${B}→ git add + commit${R}"
git add -A
if git diff --cached --quiet; then
  echo "${Y}(nada novo para commitar)${R}"
else
  git commit -m "$COMMIT_MSG" >/dev/null
  echo "${G}✓${R} commit criado"
fi

# ---------------- criar repo no GitHub ----------------
if gh repo view "$GH_USER/$REPO_NAME" >/dev/null 2>&1; then
  echo "${Y}→ Repo $GH_USER/$REPO_NAME já existe no GitHub${R}"
  # garante o remote
  if ! git remote get-url origin >/dev/null 2>&1; then
    git remote add origin "https://github.com/$GH_USER/$REPO_NAME.git"
  fi
  echo "${B}→ git push${R}"
  git push -u origin main
else
  echo "${B}→ criando repo ${GH_USER}/${REPO_NAME} (${REPO_VISIBILITY}) no GitHub${R}"
  gh repo create "$REPO_NAME" \
    --"$REPO_VISIBILITY" \
    --source=. \
    --remote=origin \
    --description "Funil B2G para municípios brasileiros — IA na Escola (BNCC Computação 2026)" \
    --push
fi

REPO_URL="https://github.com/$GH_USER/$REPO_NAME"
echo "${G}✓${R} GitHub: ${REPO_URL}"

# ---------------- deploy Vercel ----------------
echo ""
echo "${B}==> Deploy no Vercel${R}"
if [ ! -d .vercel ]; then
  echo "${Y}→ Primeiro deploy. O Vercel vai pedir confirmação.${R}"
  echo "   Responda:"
  echo "     Set up and deploy? [Y]"
  echo "     Which scope? [sua conta]"
  echo "     Link to existing project? [N]"
  echo "     Project name? [${REPO_NAME}]"
  echo "     Code directory? [./]"
  vercel --prod
else
  vercel --prod
fi

# ---------------- fim ----------------
echo ""
echo "${G}════════════════════════════════════════════${R}"
echo "${G}✓ Deploy concluído${R}"
echo ""
echo "📦 GitHub: ${B}${REPO_URL}${R}"
echo "🚀 Vercel: veja a URL acima (ou rode 'vercel ls')"
echo ""
echo "${Y}⚠ Não esqueça de configurar as variáveis de ambiente no Vercel:${R}"
echo "   (Settings → Environment Variables)"
echo "   - RESEND_API_KEY"
echo "   - RESEND_FROM"
echo "   - LEAD_NOTIFY_EMAIL"
echo "   - PUSHCUT_WEBHOOK_URL (opcional)"
echo "   - GOOGLE_SHEET_WEBHOOK (opcional)"
echo ""
echo "Veja detalhes em: ${B}README.md${R}"
