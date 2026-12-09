#!/usr/bin/env bash
set -euo pipefail
: "${CMP_RUN:?}"
HERE=$(cd "$(dirname "$0")" && pwd)
ROOT=$(cd "$HERE/../../.." && pwd)
OUT="$HERE/out/$CMP_RUN"
DIST="$HERE/dist"
mkdir -p "$OUT"
cd "$ROOT"

declare -A refs=() built=()
names=()
if [[ -n ${CMP_BO_REFS:-} ]]; then
  IFS=, read -ra entries <<< "$CMP_BO_REFS"
  for entry in "${entries[@]}"; do
    name=${entry%%=*}
    if [[ $entry != *=* || ! $name =~ ^[a-zA-Z0-9][a-zA-Z0-9_-]*$ || $name == univer-sheets || ${refs[$name]+set} ]]; then
      echo "Invalid BetterOffice arm: $entry" >&2
      exit 1
    fi
    refs[$name]=${entry#*=}
    names+=("$name")
  done
  if [[ ! ${CMP_ARMS+x} ]]; then
    CMP_ARMS=$(IFS=,; echo "${names[*]}")
  fi
fi
export CMP_ARMS=${CMP_ARMS:-bo-xlsx,univer-sheets}
IFS=, read -ra arms <<< "$CMP_ARMS"
for arm in "${arms[@]}"; do
  if [[ ! $arm =~ ^[a-zA-Z0-9][a-zA-Z0-9_-]*$ ]]; then
    echo "Invalid arm: $arm" >&2
    exit 1
  fi
  if [[ $arm == main2 && ! ${refs[main2]+set} && ${refs[main]+set} ]]; then
    refs[main2]=${refs[main]}
  fi
  if [[ $arm != bo-xlsx && $arm != univer-sheets && ! ${refs[$arm]+set} ]]; then
    echo "No build ref for arm: $arm" >&2
    exit 1
  fi
done

if [[ ,${CMP_WBS-w100k}, == *,wmedia,* && ,$CMP_ARMS, == *,univer-sheets,* ]]; then
  echo 'wmedia is XLSX-only and requires CMP_ARMS without univer-sheets' >&2
  exit 1
fi

( cd "$HERE" && bun -e '
  const { CMP_INJECT_MS, CMP_INJECT_ARMS, CMP_ARMS } = process.env;
  const ms = Number(CMP_INJECT_MS ?? 0);
  const selected = (CMP_INJECT_ARMS ?? "").split(",").filter(Boolean);
  if (!Number.isFinite(ms) || ms < 0) throw new Error("CMP_INJECT_MS must be a nonnegative number");
  const arms = CMP_ARMS.split(",");
  if (ms > 0 && !selected.length) throw new Error("CMP_INJECT_ARMS is required for positive CMP_INJECT_MS");
  if (selected.some((arm) => !arms.includes(arm))) throw new Error("CMP_INJECT_ARMS must select arms from CMP_ARMS");
' )

( while sleep 30; do echo .; done ) & HB=$!
worktree=
remove_worktree() {
  git -C "$ROOT" worktree remove --force "$worktree" || rmdir -- "$worktree" || return 1
  worktree=
}
cleanup() {
  kill "$HB" 2>/dev/null || true
  if [[ -n $worktree ]]; then
    remove_worktree || true
  fi
}
trap cleanup EXIT
trap 'exit 130' INT
trap 'exit 143' TERM
echo "host $(hostname) nproc $(nproc) load $(cut -d' ' -f1-3 /proc/loadavg) start $(date -u +%FT%TZ)" | tee "$OUT/machine.txt"
rm -rf "$DIST"
mkdir -p "$DIST/assets"

build_bo() {
  local checkout=$1 suffix=$2
  shift 2
  ( cd "$checkout" && bun run build:xlsx ) > "$OUT/build$suffix.log" 2>&1 ||
    { echo BUILD-FAILED; tail -30 "$OUT/build$suffix.log"; return 1; }
  ( cd "$checkout" && bun node_modules/vite/bin/vite.js build --config scripts/compare/sheets/bo/vite.config.mjs "$@" ) > "$OUT/site-bo$suffix.log" 2>&1 ||
    { echo BO-SITE-FAILED; tail -30 "$OUT/site-bo$suffix.log"; return 1; }
}

if [[ ,$CMP_ARMS, == *,bo-xlsx,* && ! ${refs[bo-xlsx]+set} ]]; then
  build_bo "$ROOT" ""
fi
bo_shas=()
for name in "${arms[@]}"; do
  [[ ${refs[$name]+set} ]] || continue
  sha=$(git rev-parse --verify --end-of-options "${refs[$name]}^{commit}")
  if [[ ${built[$sha]+set} ]]; then
    cp "$DIST/${built[$sha]}.html" "$DIST/$name.html"
  else
    worktree=$(mktemp -d "$OUT/worktree.XXXXXX")
    git worktree add --detach "$worktree" "$sha"
    harness="$worktree/scripts/compare/sheets"
    mkdir -p "$harness/bo" "$harness/common"
    cp "$HERE/bo/"{bo-xlsx.html,bo-xlsx.tsx,vite.config.mjs} "$harness/bo/"
    cp "$HERE/common/probe.ts" "$harness/common/"
    ( cd "$worktree" && bun install --frozen-lockfile && bun run build:fonts ) > "$OUT/setup-$name.log" 2>&1 ||
      { echo BO-SETUP-FAILED; tail -30 "$OUT/setup-$name.log"; exit 1; }
    build_bo "$worktree" "-$name" --assetsDir "assets/$name"
    mv "$harness/dist/bo-xlsx.html" "$DIST/$name.html"
    mv "$harness/dist/assets/$name" "$DIST/assets/"
    remove_worktree
    built[$sha]=$name
  fi
  bo_shas+=("$name=$sha")
done
export CMP_BO_SHAS=$(IFS=,; echo "${bo_shas[*]}")

if [[ ,$CMP_ARMS, == *,univer-sheets,* ]]; then
  cd "$HERE/site"
  npm "${CMP_INSTALL:-ci}" --no-audit --no-fund > "$OUT/npm.log" 2>&1 || { echo NPM-FAILED; tail -30 "$OUT/npm.log"; exit 1; }
  cp package-lock.json "$OUT/package-lock.json"
  if [[ ${CMP_DTS:-0} == 1 ]]; then
    grep -rhoE "(scrollToCell|getActiveRange|setValue|getValue|activate|getCellRect|IEditorBridgeService|DOCS_NORMAL_EDITOR_UNIT_ID_KEY|initialFormulaComputing|CalculationMode)[^;{]{0,80}" \
      node_modules/@univerjs/*/lib/types/facade/*.d.ts node_modules/@univerjs/presets/lib/types/*.d.ts node_modules/@univerjs/preset-sheets-core/lib/types/*.d.ts 2>/dev/null | sort -u | head -60 > "$OUT/univer-dts.txt" || true
    ls node_modules/@univerjs/preset-sheets-core/lib node_modules/@univerjs/preset-sheets-core/lib/locales 2>/dev/null | head -30 >> "$OUT/univer-dts.txt" || true
  fi
  node node_modules/vite/bin/vite.js build > "$OUT/site-univer.log" 2>&1 || { echo UNIVER-SITE-FAILED; tail -40 "$OUT/site-univer.log"; exit 1; }
fi
ls "$DIST" | tee "$OUT/dist.txt"
cd "$HERE"
if [[ -n ${CMP_WBS-w100k} ]]; then
  bun gen.mjs gen "${CMP_WBS-w100k}" | tee "$OUT/gen.log" || { echo GEN-FAILED; exit 1; }
fi
echo "build done $(date -u +%FT%TZ) load $(cut -d' ' -f1-3 /proc/loadavg)" | tee -a "$OUT/machine.txt"
[ "${CMP_BUILD_ONLY:-0}" = 1 ] && exit 0
rc=0
CMP_OUT="out/$CMP_RUN" bun bench.mjs 2>&1 | grep --line-buffered -v '^\.$' | tee "$OUT/bench.log" || rc=${PIPESTATUS[0]}
echo "end $(date -u +%FT%TZ) load $(cut -d' ' -f1-3 /proc/loadavg)" | tee -a "$OUT/machine.txt"
exit "$rc"
