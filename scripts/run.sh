#!/usr/bin/env bash
# Called by the GitHub workflow. ACTION = fetch | mark, BATCHES = "82,83" or empty. Checks the inputs, then runs the CLI.
set -euo pipefail
ACTION="${ACTION:-}"
BATCHES="${BATCHES:-}"
NODE_CMD="${NODE_CMD:-node}"   # tests replace this

case "$ACTION" in
  fetch|mark) ;;
  *) echo "Unknown action: '$ACTION' (use fetch or mark)" >&2; exit 1 ;;
esac
if [[ -n "$BATCHES" && ! "$BATCHES" =~ ^[0-9]+([,\ ]+[0-9]+)*$ ]]; then
  echo "Bad batch list: '$BATCHES' (use BatchIDs like 82,83)" >&2; exit 1
fi

args=()
for b in ${BATCHES//,/ }; do args+=(--batch "$b"); done
if [ "$ACTION" = "mark" ]; then args+=(--apply); fi

echo "Running: pwtopics.js $ACTION ${args[*]:-}"
exec $NODE_CMD pwtopics.js "$ACTION" ${args[@]+"${args[@]}"}
