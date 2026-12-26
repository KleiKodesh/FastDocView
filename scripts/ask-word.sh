#!/bin/bash
# Asks the Word that is open on a GitHub runner (word-open.yml, scripts/word-open.ps1): runs a script there, prints its log, ends with its exit code.
#   scripts/ask-word.sh <script.ps1> [-Name value ...] [--file <file or folder> ...] [--limit <minutes>] [--at <branch>[@<commit>]] [--harness '<mode>'] [--out <folder>]
# -Name value   the script's own parameters.
# --file        a document it reads: at its place in the repository, one from elsewhere at the top of the script's folder. The script, and what it dot-sources from
#               its own folder, go as they are here, committed or not.
# --limit       minutes until it is stopped (5; up to 60).
# --at          the script finds the files of that pushed branch (its last commit) around it, in place of those of the commit the run was opened on.
# --harness     a harness mode run before the script, on that commit (built once), e.g. '--paragraph-format'; its files are in TestOutput.
# --out         where the files the script wrote go: probe-out/<ask> here. The script stands at the top of a repository of its own and writes there, in probe-out or beside it.
# Exit: the script's own; 124 stopped at its limit; 125 the ask could not be run; 69 no run is open (it says how to open one).
# The repository is public, and so is all that is asked and answered.
set -uo pipefail
remote=${WORD_QUEUE_REMOTE:-https://github.com/KleiKodesh/FastDocView}; branch=wip/word-queue; every=${WORD_QUEUE_EVERY:-3}
say() { echo "[ask-word] $*" >&2; }
usage() { sed -n '3,14s/^# \{0,1\}//p' "$0" >&2; exit 2; }
script=${1:-}; [[ "$script" == *.ps1 ]] || usage; shift
[ -f "$script" ] || { say "no file $script"; exit 2; }
files=(); words=(); limit=5; at=; harness=; out=
while [ $# -gt 0 ]; do
  case "$1" in
    --file|--limit|--at|--harness|--out) [ $# -gt 1 ] || usage;;&
    --file) files+=("$2"); shift 2;;
    --limit) limit=$2; shift 2;;
    --at) at=$2; shift 2;;
    --harness) harness=$2; shift 2;;
    --out) out=$2; shift 2;;
    --*) say "unknown: $1"; usage;;
    *) words+=("$1"); shift;;
  esac
done

work=$(mktemp -d); id=; kept=
q() { git -C "$work/queue" "$@"; }
# the branch as it is now; fails when there is none, or no network
read_queue() { q fetch -q --no-tags --depth 1 "$remote" "refs/heads/$branch" 2>"$work/said" && q checkout -q -f --detach FETCH_HEAD && q clean -fdxq; }
# publish <message> <command>: the command writes in the queue as it is now; made again when another push came before
publish() {
  for try in $(seq 1 30); do
    if read_queue; then
      "$2" || return 1
      q add -A; q diff --cached --quiet && return 0
      q commit -q -m "$1" || return 1
      q push -q "$remote" "HEAD:refs/heads/$branch" 2>"$work/said" && return 0
    fi
    sleep "$((RANDOM % (try + 1))).$((RANDOM % 9 + 1))"
  done
  say "not pushed: $(tail -3 "$work/said")"; return 1
}
state() { python3 -c 'import json,sys; print(json.load(open(sys.argv[1])).get(sys.argv[2],""))' "$work/queue/state.json" "$1" 2>/dev/null; }
is_open() {      # a run that ended without a word is not open: its longest time is over, or GitHub says so
  local now; now=$(state state)
  [ "$now" = open ] || [ "$now" = opening ] || return 1
  [[ "$(date -u +%Y-%m-%dT%H:%M:%SZ)" < "$(state until)" ]] || return 1
  local run; run=$(state runId)
  if [ -n "$run" ] && [ -z "${WORD_QUEUE_REMOTE:-}" ] && command -v gh >/dev/null; then [ "$(gh api "repos/${remote#https://github.com/}/actions/runs/$run" --jq .status 2>/dev/null)" != completed ] || return 1; fi
}
none_open() {
  say "No run with Word is open${1:+ ($1)}. Open one, then ask at once (asks are taken in while it opens, about 3 minutes):"
  say "  gh api -X POST repos/${remote#https://github.com/}/actions/workflows/word-open.yml/dispatches -f ref=master"
  exit 69
}
withdraw() { rm -rf "$work/queue/asks/$id"; }
leave() { local code=$?; trap - EXIT INT TERM; [ -n "$id" ] && [ -z "$kept" ] && publish "withdrawn $id" withdraw && say "$id withdrawn"; rm -rf "$work"; exit $code; }
trap leave EXIT; trap 'exit 130' INT; trap 'exit 143' TERM

git init -q "$work/queue"; q config user.name 'Word queue'; q config user.email 'word-queue@users.noreply.github.com'; q config commit.gpgsign false; q config core.autocrlf false
if ! read_queue; then grep -q "couldn't find remote ref" "$work/said" && none_open 'none was ever'; say "$(cat "$work/said")"; exit 1; fi
is_open || none_open "$(state state) since $(state at): $(state why)"

named=; commit=
if [ -n "$at" ]; then
  named=${at%%@*}; commit=$(git ls-remote "$remote" "refs/heads/$named" | cut -f1); [ -n "$commit" ] || { say "no branch $named on $remote"; exit 2; }
  if [ "$at" != "$named" ]; then commit=$(git rev-parse --verify -q "${at#*@}^{commit}" || echo "${at#*@}"); fi
fi
# the ask, made whole before it is laid in the queue
asked=$(python3 - "$work/ask" "$script" "$limit" "$named" "$commit" "$harness" "${#files[@]}" "${files[@]}" "${words[@]}" <<'PY'
import json, os, re, shutil, subprocess, sys
ask, script, limit, branch, commit, harness, count, *rest = sys.argv[1:]
files, words = rest[:int(count)], rest[int(count):]
def die(why): print(f'[ask-word] {why}', file=sys.stderr); sys.exit(2)
try: limit = float(limit); assert 0 < limit <= 60
except Exception: die(f'--limit is up to 60 minutes, not {limit}')
def top(path):      # the checked out FastDocView the file is in
    said = subprocess.run(['git', '-C', os.path.dirname(os.path.abspath(path)) or '.', 'rev-parse', '--show-toplevel'], capture_output=True, text=True).stdout.strip()
    return said if said and os.path.exists(os.path.join(said, 'scripts/word-probe-cases.ps1')) else None
taken = {}
def take(path, elsewhere=''):
    root = top(path); real = os.path.realpath(path)
    name = os.path.relpath(real, os.path.realpath(root)) if root else os.path.join(elsewhere, os.path.basename(real))
    if name in taken and taken[name] != real: die(f'two files for {name}')
    taken[name] = real
    return name
name = take(script, 'scripts')
look = [os.path.realpath(script)]
while look:
    one = look.pop()
    for helper in re.findall(r'^\s*\.\s+"\$PSScriptRoot[/\\]([^"]+\.ps1)"', open(one, encoding='utf-8-sig').read(), re.M):
        path = os.path.realpath(os.path.join(os.path.dirname(one), helper))
        if os.path.exists(path) and path not in taken.values(): take(path, 'scripts'); look.append(path)
for path in files:
    if os.path.isdir(path):
        inside = [os.path.join(at, file) for at, _, all in os.walk(path) for file in all]
        base = os.path.dirname(os.path.realpath(path))
        for file in inside: take(file, os.path.dirname(os.path.relpath(os.path.realpath(file), base)))
    elif os.path.isfile(path): take(path)
    else: die(f'no file {path}')
size = sum(os.path.getsize(path) for path in taken.values())
if size > 20e6: die(f'{size / 1e6:.0f} MB of files: up to 20 MB go in an ask (push them to a branch and say --at)')
for to, path in taken.items():
    to = os.path.join(ask, 'files', to); os.makedirs(os.path.dirname(to), exist_ok=True); shutil.copyfile(path, to)
json.dump({'script': name.replace(os.sep, '/'), 'args': words, 'limit': limit, 'branch': branch, 'commit': commit, 'harness': harness}, open(os.path.join(ask, 'ask.json'), 'w'), ensure_ascii=False, indent=1)
print(f'{name}, {len(taken)} files, {size} bytes')
PY
) || exit 2
new=$(date -u +%Y%m%d-%H%M%S)-$(basename "$script" .ps1 | tr -c 'A-Za-z0-9\n' - | cut -c1-40)-$RANDOM
lay() { is_open || return 1; mkdir -p "$work/queue/asks" && cp -r "$work/ask" "$work/queue/asks/$new"; }
started=$SECONDS; id=$new
publish "ask $id" lay || { read_queue; is_open || { id=; none_open "$(state state): $(state why)"; }; id=; exit 1; }
say "$id: $asked; $(state state), $(state run)"

looked=$SECONDS
while [ ! -f "$work/queue/answers/$id/answer.json" ]; do
  sleep "$every"; read_queue || continue
  if [ "$(state state)" = closed ] || [ $((SECONDS - looked)) -gt 60 ]; then
    looked=$SECONDS
    if [ ! -f "$work/queue/answers/$id/answer.json" ] && ! is_open; then none_open "it ended before this ask: $(state why)"; fi
  fi
done
kept=1; answer="$work/queue/answers/$id"
cat "$answer/log.txt"
if [ -d "$answer/files" ]; then out=${out:-probe-out/$id}; mkdir -p "$out"; cp -r "$answer/files/." "$out/"; say "files in $out"; fi
python3 - "$answer/answer.json" $((SECONDS - started)) <<'PY' >&2
import json, sys
a = json.load(open(sys.argv[1])); harness = f", harness {a['harnessSeconds']} s" if a.get('harnessSeconds') else ''
print(f"[ask-word] exit {a['exit']}{': ' + a['problem'] if a['problem'] else ''}; {a['seconds']} s there (script {a.get('scriptSeconds', '-')} s{harness}), {sys.argv[2]} s in all")
for one in a.get('leftOut') or []: print(f"[ask-word] not sent, {a.get('leftOutWhy')}: {one}")
if a.get('wordsEnded'): print(f"[ask-word] a Word it left running was ended ({a['wordsEnded']})")
PY
exit "$(python3 -c 'import json,sys; print(json.load(open(sys.argv[1]))["exit"] & 255)' "$answer/answer.json")"
