#!/usr/bin/env bash
set -euo pipefail

if [ "$#" -lt 3 ]; then
  echo 'Usage: bash scripts/dispatch-publishers.sh <workflow-file> <watch-minutes> <label, with %s for the binding> [binding ...]' >&2
  exit 2
fi

workflow=$1
minutes=$2
label_format=$3
shift 3

status=0
runs=()
attempted=0
for binding in "$@"; do
  attempted=$((attempted + 1))
  # shellcheck disable=SC2059 # the label format is the caller's
  label=$(printf "$label_format" "$binding")
  if ! bash "$CHECK_PUBLISHER_FILES"; then
    echo "::error::Dispatching the publish of $label failed."
    status=1
    break
  fi
  inputs=(-F "inputs[dry_run]=false")
  if [ -n "${CANARY_VERSIONS:-}" ]; then
    if ! version=$(jq -er --arg binding "$binding" '.[$binding] | select(type == "string" and test("^[0-9]+\\.[0-9]+\\.[0-9]+-canary\\.[0-9]{14}$"))' <<< "$CANARY_VERSIONS"); then
      echo "::error::Missing or invalid canary version for $label."
      status=1
      break
    fi
    if [ "${DRY_RUN:-}" != true ] && [ "${DRY_RUN:-}" != false ]; then
      echo "::error::DRY_RUN must be true or false for a canary."
      status=1
      break
    fi
    inputs=(-F "inputs[dry_run]=$DRY_RUN" -f "inputs[canary_version]=$version"
      -f "inputs[canary_parent]=$GITHUB_RUN_ID/$GITHUB_RUN_ATTEMPT")
  fi
  if run=$(gh api --method POST -H "X-GitHub-Api-Version: 2026-03-10" \
    "repos/$GH_REPO/actions/workflows/$workflow/dispatches" \
    -f ref=main -f "inputs[binding]=$binding" -f "inputs[sha]=$SHA" \
    "${inputs[@]}" --jq '.workflow_run_id') && [ -n "$run" ]; then
    runs+=("$run:$label")
  else
    echo "::error::Dispatching the publish of $label failed."
    status=1
  fi
done

if [ -n "${CANARY_VERSIONS:-}" ]; then
  cancel_canaries() {
    local entry run label state
    for entry in "${runs[@]}"; do
      run=${entry%%:*}
      label=${entry#*:}
      state=$(timeout 30s gh run view "$run" --json status --jq '.status') || state=
      if [ "$state" != completed ]; then
        timeout 30s gh run cancel "$run" || echo "::warning::Could not cancel $label (run $run)."
      fi
    done
  }

  for binding in "${@:$((attempted + 1))}"; do
    # shellcheck disable=SC2059 # the label format is the caller's
    label=$(printf "$label_format" "$binding")
    echo "::error::$label was not dispatched because another dispatch failed."
  done
  if [ "$status" -ne 0 ]; then
    cancel_canaries
  fi

  while IFS=: read -r run result label <&3; do
    url="$GITHUB_SERVER_URL/$GH_REPO/actions/runs/$run"
    if [ "$result" -ne 0 ] && [ "$status" -eq 0 ]; then
      status=1
      cancel_canaries
    fi
    case "$result" in
      0) echo "$label succeeded: $url" ;;
      124) echo "::error::$label timed out after $minutes minutes: $url" ;;
      *)
        conclusion=$(timeout 30s gh run view "$run" --json conclusion --jq '.conclusion') || conclusion=
        echo "::error::$label watch failed (exit $result, conclusion ${conclusion:-unknown}): $url"
        ;;
    esac
  done 3< <(
    for entry in "${runs[@]}"; do
      run=${entry%%:*}
      label=${entry#*:}
      (
        result=0
        timeout "${minutes}m" gh run watch "$run" --exit-status >&2 || result=$?
        printf '%s:%s:%s\n' "$run" "$result" "$label"
      ) &
    done
    wait
  )
  exit "$status"
fi

if [ -z "${runs[0]:-}" ]; then
  exit "$status"
fi

watchers=()
for entry in "${runs[@]}"; do
  run=${entry%%:*}
  label=${entry#*:}
  (
    timeout "${minutes}m" gh run watch "$run" --exit-status || {
      if [ "$?" -eq 124 ]; then
        gh run cancel "$run" || true
      fi
      echo "::error::$label did not publish: $GITHUB_SERVER_URL/$GH_REPO/actions/runs/$run"
      exit 1
    }
  ) &
  watchers+=("$!")
done
for watcher in "${watchers[@]}"; do
  wait "$watcher" || status=1
done
exit "$status"
