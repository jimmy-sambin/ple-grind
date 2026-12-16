#!/bin/bash
# Bootstrap VM GCP pour le grind PLE - s'execute au premier demarrage (root).
# Installe Docker + uv + Harbor, clone les repos, ecrit local.env depuis les
# metadonnees, puis lance le dev set COMPLET en arriere-plan (~20 h).
set -euo pipefail
exec > /var/log/bootstrap.log 2>&1

METADATA=http://metadata.google.internal/computeMetadata/v1/instance/attributes
MF="Metadata-Flavor: Google"
HF_TOKEN=$(curl -s -H "$MF" $METADATA/hf-token)
OLLAMA_API_KEY=$(curl -s -H "$MF" $METADATA/ollama-key)

echo "=== bootstrap $(date) ==="
apt-get update
apt-get install -y docker.io git curl
systemctl enable --now docker

# uv + Harbor (root)
curl -LsSf https://astral.sh/uv/install.sh | sh
export PATH="/root/.local/bin:$PATH"
uv --version
uv tool install harbor==0.20.0 --with websockets
harbor --version

# repos (le bootstrap lui-meme vient du repo public ple-grind)
git clone --depth 1 https://github.com/jimmy-sambin/ple-grind.git /opt/ple-grind
git clone --depth 1 https://github.com/google-research/ple.git /opt/ple-grind/ple-bench

# local.env depuis les metadonnees (les secrets ne passent jamais par le repo)
cat > /opt/ple-grind/ple-bench/local.env <<EOF
HF_TOKEN=$HF_TOKEN
MODEL_API_KEY=$OLLAMA_API_KEY
JUDGE_BASE_URL=https://ollama.com/v1
JUDGE_API_KEY=$OLLAMA_API_KEY
JUDGE_MODEL=deepseek-v4.1-flash
EOF
chmod 600 /opt/ple-grind/ple-bench/local.env

echo "=== lancement du dev set COMPLET (28 taches, ~20 h) ==="
cd /opt/ple-grind/ple-bench
nohup env PATH="/root/.local/bin:$PATH" \
  ~/.local/bin/uv run python eval/run.py ../my-harness \
  --env-file local.env \
  --trials 1 \
  > /var/log/grind.log 2>&1 &

echo "grind lance - PID $!"
touch /opt/ple-grind/PRET
echo "=== bootstrap termine $(date) ==="
