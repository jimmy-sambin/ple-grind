#!/bin/bash
# Runner du grind cloud: installe les deps, telecharge le dataset gated,
# lance eval/run.py sur le batch assigne, avec le modele deepseek via ollama.com.
set -euo pipefail

BATCH="$1"
BATCH_TASKS=$(tr -d '\r' < "batches/batch-$BATCH.txt" | paste -sd, -)

echo "=== batch $BATCH: $BATCH_TASKS ==="

# --- dependances ---
curl -LsSf https://astral.sh/uv/install.sh | sh
export PATH="$HOME/.local/bin:$PATH"
uv --version
uv tool install harbor==0.20.0 --with websockets
export PATH="$HOME/.local/bin:$PATH"
harbor --version

# --- ple-bench (kit officiel) ---
git clone --depth 1 https://github.com/google-research/ple.git ple-bench
cd ple-bench

# --- local.env depuis les secrets du depot ---
cat > local.env <<EOF
HF_TOKEN=$HF_TOKEN
MODEL_API_KEY=$OLLAMA_API_KEY
JUDGE_BASE_URL=https://ollama.com/v1
JUDGE_API_KEY=$OLLAMA_API_KEY
JUDGE_MODEL=deepseek-v4.1-flash
EOF

# --- evaluation du batch (construit les images + lance les trials) ---
~/.local/bin/uv run python eval/run.py ../my-harness \
  --env-file local.env \
  --tasks "$BATCH_TASKS" \
  --trials 1

echo "=== batch $BATCH termine ==="
