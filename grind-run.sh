#!/bin/bash
# Runner du grind: installe les deps, telecharge le dataset gated,
# lance eval/run.py sur un NUMERO DE BATCH ou un ID DE TACHE direct.
set -euo pipefail

BATCH="$1"
if [ -f "batches/batch-$BATCH.txt" ]; then
  BATCH_TASKS=$(tr -d '\r' < "batches/batch-$BATCH.txt" | paste -sd, -)
else
  BATCH_TASKS="$BATCH"
fi

echo "=== taches: $BATCH_TASKS ==="

curl -LsSf https://astral.sh/uv/install.sh | sh
export PATH="$HOME/.local/bin:$PATH"
uv --version
uv tool install harbor==0.20.0 --with websockets
export PATH="$HOME/.local/bin:$PATH"
harbor --version

git clone --depth 1 https://github.com/google-research/ple.git ple-bench
cd ple-bench

cat > local.env <<EOF
HF_TOKEN=$HF_TOKEN
MODEL_API_KEY=$OLLAMA_API_KEY
JUDGE_BASE_URL=https://ollama.com/v1
JUDGE_API_KEY=$OLLAMA_API_KEY
JUDGE_MODEL=deepseek-v4.1-flash
EOF

~/.local/bin/uv run python eval/run.py ../my-harness \
  --env-file local.env \
  --model-base-url https://ollama.com/v1 \
  --tasks "$BATCH_TASKS" \
  --trials 1

echo "=== termine ==="
