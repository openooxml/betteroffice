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
unconfirmed_label=
for binding in "$@"; do
  attempted=$((attempted + 1))
  # shellcheck disable=SC2059 # the label format is the caller's
  label=$(printf "$label_format" "$binding")
  if ! bash "$CHECK_PUBLISHER_FILES"; then
    echo "::error::Dispatching the publish of $label failed."
    status=1
    break
  fi
  dispatch=(gh)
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
    dispatch=(timeout -k 5s 30s gh)
  fi
  if run=$("${dispatch[@]}" api --method POST -H "X-GitHub-Api-Version: 2026-03-10" \
    "repos/$GH_REPO/actions/workflows/$workflow/dispatches" \
    -f ref=main -f "inputs[binding]=$binding" -f "inputs[sha]=$SHA" \
    "${inputs[@]}" --jq '.workflow_run_id') && [ -n "$run" ] &&
    { [ -z "${CANARY_VERSIONS:-}" ] || [[ "$run" =~ ^[0-9]+$ ]]; }; then
    runs+=("$run:$label")
  else
    echo "::error::Dispatching the publish of $label failed."
    status=1
    if [ -n "${CANARY_VERSIONS:-}" ]; then
      unconfirmed_label=$label
      break
    fi
  fi
done

if [ -n "${CANARY_VERSIONS:-}" ]; then
  cancel_canaries() {
    local entry run label conclusion attempt cancelled
    for entry in "$@"; do
      run=${entry%%:*}
      label=${entry#*:}
      conclusion=$(timeout -k 5s 10s gh run view "$run" --json status,conclusion \
        --jq 'if .status == "completed" then .conclusion else "" end') || conclusion=
      if [ -n "$conclusion" ]; then
        echo "$label already completed ($conclusion, run $run)."
        continue
      fi
      cancelled=false
      for attempt in 1 2 3; do
        if timeout -k 5s 10s gh run cancel "$run"; then
          echo "Cancellation requested for $label (run $run)."
          cancelled=true
          break
        fi
        if [ "$attempt" -lt 3 ]; then sleep 1; fi
      done
      if [ "$cancelled" = false ]; then
        echo "::warning::Could not cancel $label (run $run)."
      fi
    done
  }

  recover_canaries() {
    local known_runs=' ' entry attempt found run label recovered
    for entry in "$@"; do
      known_runs+="${entry%%:*} "
    done
    for attempt in 1 2 3; do
      if found=$(timeout -k 5s 15s gh api --paginate \
        "repos/$GH_REPO/actions/workflows/$workflow/runs?event=workflow_dispatch&branch=main&per_page=100" |
        jq -r --arg parent "$GITHUB_RUN_ID/$GITHUB_RUN_ATTEMPT" --arg sha "$SHA" '
          .workflow_runs[]
          | select(.actor.login == "github-actions[bot]")
          | select((.display_title // "") | startswith("Publish native canary @betteroffice/")
            and contains(" @ " + $sha + " (release " + $parent + ", "))
          | [.id, (.display_title | split(" ")[3])] | @tsv'); then
        recovered=false
        while IFS=$'\t' read -r run label; do
          if [ -z "$run" ]; then continue; fi
          if [[ "$known_runs" != *" $run "* ]]; then
            known_runs+="$run "
            cancel_canaries "$run:$label"
          fi
          if [ "$label" = "$unconfirmed_label" ]; then recovered=true; fi
        done <<< "$found"
        if [ "$recovered" = true ]; then return; fi
      fi
      if [ "$attempt" -lt 3 ]; then sleep 1; fi
    done
    echo "::warning::Could not confirm a workflow run for $unconfirmed_label."
  }

  abort_canaries() {
    cancel_canaries ${runs[@]+"${runs[@]}"}
    if [ -n "$unconfirmed_label" ]; then
      recover_canaries ${runs[@]+"${runs[@]}"}
    fi
    # Ending this step makes the upload gate refuse any sibling still running.
    exit 1
  }

  if [ "$status" -ne 0 ]; then
    for binding in "${@:$((attempted + 1))}"; do
      # shellcheck disable=SC2059 # the label format is the caller's
      label=$(printf "$label_format" "$binding")
      echo "::error::$label was not dispatched because another dispatch failed."
    done
    abort_canaries
  fi

  if [ -z "${runs[0]:-}" ]; then exit 0; fi
  stop_canary_watches() {
    local watcher
    for watcher in ${watchers[@]+"${watchers[@]}"}; do
      kill "$watcher" 2>/dev/null || true
    done
    watchers=()
  }

  watch_dir=$(mktemp -d) || abort_canaries
  watchers=()
  trap 'stop_canary_watches; rm -rf "$watch_dir"' EXIT
  mkfifo "$watch_dir/results" || abort_canaries
  : > "$watch_dir/results" &
  exec 3< "$watch_dir/results"
  exec 4> "$watch_dir/results"
  for entry in "${runs[@]}"; do
    run=${entry%%:*}
    label=${entry#*:}
    (
      previous_pid=${!:-}
      trap 'if [ "${!:-}" != "$previous_pid" ]; then kill "$!" 2>/dev/null || true; fi; exit 0' TERM
      timeout -k 5s "${minutes}m" gh run watch "$run" --exit-status >&2 3>&- 4>&- &
      result=0
      wait "$!" || result=$?
      printf '%s:%s:%s\n' "$run" "$result" "$label" >&4
    ) &
    watchers+=("$!")
  done
  exec 4>&-

  remaining=${#runs[@]}
  while IFS=: read -r run result label <&3; do
    url="$GITHUB_SERVER_URL/$GH_REPO/actions/runs/$run"
    case "$result" in
      0) echo "$label succeeded: $url" ;;
      124) echo "::error::$label timed out after $minutes minutes: $url" ;;
      *) echo "::error::$label watch failed (exit $result): $url" ;;
    esac
    if [ "$result" -ne 0 ]; then
      stop_canary_watches
      abort_canaries
    fi
    remaining=$((remaining - 1))
  done
  if [ "$remaining" -ne 0 ]; then
    echo "::error::A native canary watch ended without reporting a result."
    abort_canaries
  fi
  exit 0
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
