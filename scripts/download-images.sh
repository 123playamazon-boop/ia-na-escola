#!/usr/bin/env bash
# Baixa as imagens (Unsplash) usadas no funil pra self-hospedar em ./img/
# Rode uma vez na sua máquina (com internet pro images.unsplash.com).
# Depois troque as URLs "https://images.unsplash.com/..." por "./img/..."
# nos arquivos advertorial.html e diagnostico.html, se quiser sair do hotlink.
#
# Uso:
#   cd IAnaEscola
#   bash scripts/download-images.sh

set -euo pipefail
cd "$(dirname "$0")/.."
mkdir -p img

# photoID → nome local amigável
declare -a pairs=(
  "1599666527768-e8cf85741436|hero-crianca-tablet.jpg"
  "1580582932707-520aed937b7b|sala-aula-publica.jpg"
  "1551836022-d5d88e9218df|reuniao-gestao.jpg"
  "1525829528215-ffae12a76ac8|crianca-tablet.jpg"
  "1764720572656-e605ed35c28d|alunos-classe.jpg"
  "1771765764892-91f2ed4ddbf4|crianca-vr.jpg"
  "1573496546471-398eacdbd679|planejamento-quadro.jpg"
  "1758270704534-fd9715bffc0e|estudantes-tela.jpg"
  "1723987135977-ae935608939e|estudante-monitor.jpg"
)

echo "Baixando ${#pairs[@]} imagens para ./img/"
for pair in "${pairs[@]}"; do
  id="${pair%|*}"
  name="${pair#*|}"
  if [ -f "img/$name" ]; then
    echo "  já existe: $name — pulando"
    continue
  fi
  url="https://images.unsplash.com/photo-${id}?w=1600&auto=format&fit=crop&q=80"
  echo "  → $name"
  curl -sSL -o "img/$name" "$url"
done

echo ""
echo "Pronto. Arquivos em ./img/"
echo ""
echo "Para trocar as URLs dos HTMLs do hotlink pro local (macOS):"
echo "  sed -E -i '' \\"
echo "    -e 's|https://images.unsplash.com/photo-1599666527768-e8cf85741436[^\"]*|./img/hero-crianca-tablet.jpg|g' \\"
echo "    -e 's|https://images.unsplash.com/photo-1580582932707-520aed937b7b[^\"]*|./img/sala-aula-publica.jpg|g' \\"
echo "    -e 's|https://images.unsplash.com/photo-1551836022-d5d88e9218df[^\"]*|./img/reuniao-gestao.jpg|g' \\"
echo "    -e 's|https://images.unsplash.com/photo-1525829528215-ffae12a76ac8[^\"]*|./img/crianca-tablet.jpg|g' \\"
echo "    -e 's|https://images.unsplash.com/photo-1764720572656-e605ed35c28d[^\"]*|./img/alunos-classe.jpg|g' \\"
echo "    -e 's|https://images.unsplash.com/photo-1771765764892-91f2ed4ddbf4[^\"]*|./img/crianca-vr.jpg|g' \\"
echo "    -e 's|https://images.unsplash.com/photo-1573496546471-398eacdbd679[^\"]*|./img/planejamento-quadro.jpg|g' \\"
echo "    -e 's|https://images.unsplash.com/photo-1758270704534-fd9715bffc0e[^\"]*|./img/estudantes-tela.jpg|g' \\"
echo "    -e 's|https://images.unsplash.com/photo-1723987135977-ae935608939e[^\"]*|./img/estudante-monitor.jpg|g' \\"
echo "    advertorial.html diagnostico.html"
