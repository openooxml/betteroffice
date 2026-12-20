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

visible_seconds=${DISPATCH_VISIBLE_SECONDS:-120}
visible_interval=${DISPATCH_VISIBLE_INTERVAL_SECONDS:-3}
watch_retry_seconds=${DISPATCH_WATCH_RETRY_SECONDS:-180}
watch_interval=${DISPATCH_WATCH_INTERVAL_SECONDS:-60}
http_not_found='^gh: .* \(HTTP 404\)$'
http_client_error='^gh: .* \(HTTP 4[0-9][0-9]\)$'
http_server_error='^gh: .* \(HTTP 5[0-9][0-9]\)$'

watch_dir=$(mktemp -d)
trap 'rm -rf "$watch_dir"' EXIT

pause_for_visibility() {
  local remaining=$(($1 - SECONDS))
  if [ "$remaining" -le 0 ]; then return 1; fi
  sleep "$((remaining < visible_interval ? remaining : visible_interval))" &
  wait "$!"
}

wait_for_run() {
  local run=$1 label=$2 deadline=$((SECONDS + visible_seconds)) output remaining response error
  if ! [[ "$run" =~ ^[0-9]+$ ]]; then
    echo "::error::Could not read $label (run $run): Expected a numeric run ID."
    return 1
  fi
  output="$watch_dir/visibility-$run"
  while (( (remaining = deadline - SECONDS) > 0 )); do
    timeout -k 5s "${remaining}s" gh api "repos/$GH_REPO/actions/runs/$run" --jq '.id // empty' > "$output" 2> "$output.err" &
    if wait "$!"; then
      response=$(<"$output")
      if [ "$response" = "$run" ]; then return 0; fi
    else
      error=$(<"$output.err")
      if ! [[ "${error##*$'\n'}" =~ $http_not_found ]]; then
        echo "::error::Could not read $label (run $run): ${error:-gh api failed without an error message.}"
        return 1
      fi
    fi
    pause_for_visibility "$deadline" || break
  done
  echo "::error::$label (run $run) did not become visible within $visible_seconds seconds."
  return 1
}

rate_limit_delay() {
  awk -F ':[[:space:]]*' -v now="$(date +%s)" -v interval="$watch_interval" '
    { $0 = tolower($0); sub(/[[:space:]]+$/, "") }
    /^http(\/[^ ]+)? (403|429)( |$)|\(http (403|429)\)$/ { denied = 1 }
    /api rate limit exceeded/ { limited = 1 }
    /secondary rate limit/ { secondary = 1 }
    /^x-ratelimit-remaining:[[:space:]]*0$/ { exhausted = 1 }
    /^retry-after:[[:space:]]*[0-9]+$/ { retry = $2 }
    /^x-ratelimit-reset:[[:space:]]*[0-9]+$/ { reset = $2 }
    END {
      if (!denied) retry = ""
      if (!limited && !(denied && (secondary || exhausted || retry != ""))) exit 1
      if ((exhausted || limited) && reset != "") {
        if (retry == "") retry = 0
        if (reset - now > retry) retry = reset - now
      }
      if (retry != "") printf "%.0f\n", retry + 3
      else print (secondary && interval < 60 ? 60 : interval)
    }
  ' "$@"
}

pause_for_watch() {
  local remaining=$(($1 - SECONDS)) delay=$2
  if (( remaining > 0 )); then
    sleep "$((remaining < delay ? remaining : delay))" &
    wait "$!" || true
  fi
}

watch_run() {
  local run=$1 label=$2 failure_message='did not publish'
  local deadline=$((SECONDS + minutes * 60))
  local read_deadline=$deadline last_read=$SECONDS final=0
  local url="$GITHUB_SERVER_URL/$GH_REPO/actions/runs/$run" output="$watch_dir/state-$run"
  local state_pattern=$'^([a-z_]+)\t([a-z_]*)\t([1-9][0-9]*)$' state conclusion='' attempt now remaining delay
  local rerun="$watch_dir/rerun-$run" error rerun_requested=0 awaiting_rerun=0
  if [ -n "${CANARY_VERSIONS:-}" ]; then
    failure_message='watch failed'
  fi

  while (( !final )); do
    now=$SECONDS
    remaining=$((read_deadline - now))
    if (( now >= deadline && !awaiting_rerun )); then
      if (( now - last_read <= 3 )); then return 124; fi
      final=1
      remaining=10
    elif (( remaining <= 0 )); then
      break
    fi
    state=
    timeout -k 5s "$((remaining < 10 ? remaining : 10))s" gh api "repos/$GH_REPO/actions/runs/$run" \
      --jq '[.status, .conclusion, .run_attempt] | @tsv' --include > "$output" 2> "$output.err" &
    if wait "$!"; then
      state=$(<"$output")
      state=${state##*$'\n'}
      state=${state%$'\r'}
    elif (( !final )) && delay=$(rate_limit_delay "$output" "$output.err"); then
      pause_for_watch "$deadline" "$delay"
      read_deadline=$((read_deadline + SECONDS - now))
      if (( read_deadline > deadline )); then read_deadline=$deadline; fi
      continue
    fi

    if [[ "$state" =~ $state_pattern ]]; then
      attempt=${BASH_REMATCH[3]}
      if (( rerun_requested && attempt == 1 )); then
        pause_for_watch "$read_deadline" "$watch_interval"
        continue
      fi
      case "${BASH_REMATCH[1]}" in
        completed)
          conclusion=${BASH_REMATCH[2]:-null}
          if (( rerun_requested )); then rm -f "$rerun"; fi
          if [ "$conclusion" = success ]; then return 0; fi
          if [[ "$workflow" = publish-native.yml && "$conclusion" = failure ]] &&
            (( attempt == 1 && !rerun_requested && (remaining = deadline - SECONDS) > 0 )); then
            : > "$rerun" || break
            timeout -k 5s "$((remaining < 10 ? remaining : 10))s" gh api --method POST \
              "repos/$GH_REPO/actions/runs/$run/rerun-failed-jobs" --silent 2> "$rerun" &
            if ! wait "$!"; then
              error=$(<"$rerun")
              if [ -n "$error" ]; then echo "$error" >&2; fi
              if [[ "${error##*$'\n'}" =~ $http_client_error ]]; then
                rm -f "$rerun"
                break
              fi
            fi
            echo "$label (run $run) attempt 1 failed. Requested a re-run of failed jobs."
            rerun_requested=1
            awaiting_rerun=1
            read_deadline=$((SECONDS + watch_retry_seconds))
            if (( read_deadline > deadline )); then read_deadline=$deadline; fi
            continue
          fi
          break
          ;;
        queued|in_progress|waiting|requested|pending)
          awaiting_rerun=0
          conclusion=
          last_read=$SECONDS
          read_deadline=$deadline
          pause_for_watch "$deadline" "$watch_interval"
          continue
          ;;
      esac
    fi

    if (( SECONDS + watch_retry_seconds < read_deadline )); then
      read_deadline=$((SECONDS + watch_retry_seconds))
    fi
    pause_for_watch "$read_deadline" "$((watch_interval < 10 ? watch_interval : 10))"
  done
  if [ -n "$conclusion" ]; then
    echo "::error::$label $failure_message ($conclusion, run $run): $url"
    return 1
  fi
  if (( SECONDS >= deadline )); then return 124; fi
  echo "::error::$label (run $run) could not be read for $watch_retry_seconds seconds; its outcome is unknown: $url"
  return 2
}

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
      if [ ! -f "$watch_dir/rerun-$run" ]; then
        conclusion=$(timeout -k 5s 10s gh run view "$run" --json status,conclusion \
          --jq 'if .status == "completed" then .conclusion else "" end') || conclusion=
        if [ -n "$conclusion" ]; then
          echo "$label already completed ($conclusion, run $run)."
          continue
        fi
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
    local known_runs=' ' entry found run label recovered response result error remaining deadline=$((SECONDS + visible_seconds))
    for entry in "$@"; do
      known_runs+="${entry%%:*} "
    done
    while (( (remaining = deadline - SECONDS) > 0 )); do
      if response=$(timeout -k 5s "$((remaining < 15 ? remaining : 15))s" gh api --paginate \
        "repos/$GH_REPO/actions/workflows/$workflow/runs?event=workflow_dispatch&branch=main&per_page=100" 2> "$watch_dir/recovery.err"); then
        found=$(jq -r --arg parent "$GITHUB_RUN_ID/$GITHUB_RUN_ATTEMPT" --arg sha "$SHA" '
          .workflow_runs[]
          | select(.actor.login == "github-actions[bot]")
          | select((.display_title // "") | startswith("Publish native canary @betteroffice/")
            and contains(" @ " + $sha + " (release " + $parent + ", "))
          | [.id, (.display_title | split(" ")[3])] | @tsv' <<< "$response") || break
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
      else
        result=$?
        error=$(<"$watch_dir/recovery.err")
        if [ "$result" -ne 124 ] && ! [[ "${error##*$'\n'}" =~ $http_server_error ]]; then
          echo "::warning::Could not recover a workflow run for $unconfirmed_label: ${error:-gh api failed without an error message.}"
          return
        fi
      fi
      pause_for_visibility "$deadline" || break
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
    for watcher in ${watchers[@]+"${watchers[@]}"}; do
      wait "$watcher" || true
    done
    watchers=()
  }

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
      if wait_for_run "$run" "$label" 3>&- 4>&-; then
        result=0
        watch_run "$run" "$label" 3>&- 4>&- || result=$?
      else
        result=unavailable
      fi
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
    esac
    if [ "$result" != 0 ]; then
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
    wait_for_run "$run" "$label" || exit 1
    if watch_run "$run" "$label"; then
      exit 0
    elif [ "$?" -eq 124 ]; then
      gh run cancel "$run" || true
      echo "::error::$label did not publish: $GITHUB_SERVER_URL/$GH_REPO/actions/runs/$run"
    elif [ -f "$watch_dir/rerun-$run" ]; then
      gh run cancel "$run" || true
    fi
    exit 1
  ) &
  watchers+=("$!")
done
for watcher in "${watchers[@]}"; do
  wait "$watcher" || status=1
done
exit "$status"
