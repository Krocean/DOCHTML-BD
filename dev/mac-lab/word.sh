#!/bin/bash
# Real Word for Mac on a GitHub-hosted macOS runner, without a Microsoft 365 sign-in (the recipe of the Mac labs
# of PPHTML-BD and XLHTML-BD): install it, walk through the first-run sheets into read-only mode, open the
# documents, run the macros a person would run, double-click the picture of the page and look at what
# happened. A screenshot after every step.
#
#   bash dev/mac-lab/word.sh out-folder
set -u
out="$1"; mkdir -p "$out"
out="$(cd "$out" && pwd)"
here="$(cd "$(dirname "$0")" && pwd)"
root="$(cd "$here/../.." && pwd)"
wd='Microsoft Word'
app="/Applications/$wd.app"
log() { echo "[$(date +%T)] $*" | tee -a "$out/steps.log"; }
shot() { if screencapture -x "$out/$1.png" 2>>"$out/steps.log"; then log "shot $1"; else log "screencapture failed for $1"; fi; }
ui() { log "ui.js $*"; osascript -l JavaScript "$here/ui.js" "$wd" "$@" >>"$out/steps.log" 2>&1; log "  -> exit $?"; }
front() { osascript -e 'tell application "System Events" to get name of first process whose frontmost is true' 2>&1; }
# first-run, sales and privacy sheets, and the macro question ($1 = enable | disable)
sheets() {
  for i in 1 2 3 4 5 6 7 8 9 10 11 12 13 14; do
    state="$(osascript -l JavaScript "$here/ui.js" "$wd" state 2>&1)"
    log "state: $state"
    case "$state" in dialog*) ;; *) break ;; esac
    log "macro sheet: $(osascript -l JavaScript "$here/ui.js" "$wd" macros "$1" 2>&1 | tr '\n' ' ' | cut -c1-500)"
    ui dismiss
    sleep 6
  done
}
# AppleScript to Word with a time limit: $1 = what to tell Word, $2 = file of the answer, $3 = seconds
ask() {
  ( osascript -e "tell application \"$wd\" to $1" >"$out/$2" 2>&1 & pid=$!; sleep "${3:-20}"; kill $pid 2>/dev/null )
  log "AppleScript [$1]: $(tr '\n\r' '  ' <"$out/$2" | cut -c1-1500)"
}
# the text of the page as Safari has it (not a picture of it): $1 = file of the text
page_text() {
  ( osascript -e 'tell application "Safari" to get text of front document' >"$out/$1" 2>&1 & pid=$!; sleep 15; kill $pid 2>/dev/null )
  log "page text in Safari: $(tr '\n\r' '||' <"$out/$1" | cut -c1-700)"
}
browsers() {
  log "Safari: $(osascript -e 'tell application "System Events" to get name of every window of process "Safari"' 2>&1 | cut -c1-300)"
  log "Chrome: $(osascript -e 'tell application "System Events" to get name of every window of process "Google Chrome"' 2>&1 | cut -c1-300)"
}
places() { echo "$HOME/Library/Containers/com.microsoft.Word" "$HOME/Library/Group Containers/UBF8T346G9.Office" /private/var/folders "$out"; }
# where the files of the page went: $1 = the name the copy of word-snapshot.js gets
where_files() {
  for base in "$HOME/Library/Containers/com.microsoft.Word" "$HOME/Library/Group Containers/UBF8T346G9.Office" /private/var/folders "$out"; do
    find "$base" -name 'word-snapshot.js' 2>/dev/null | while read -r f; do
      log "snapshot: $f"
      ls -la "$(dirname "$f")" | tee -a "$out/steps.log"
      cp "$f" "$out/$1" 2>/dev/null
    done
  done
}
where_check() {
  for base in "$HOME/Library/Containers/com.microsoft.Word" "$HOME/Library/Group Containers/UBF8T346G9.Office" /private/var/folders "$out"; do
    find "$base" -name 'dochtml-check.txt' 2>/dev/null | while read -r f; do
      log "check file: $f"
      cp "$f" "$out/$1" 2>/dev/null
      log "  $(tr '\n\r' '||' <"$f" | cut -c1-1200)"
    done
  done
}
forget() {
  for base in "$HOME/Library/Containers/com.microsoft.Word" "$HOME/Library/Group Containers/UBF8T346G9.Office" /private/var/folders; do
    find "$base" \( -name 'word-snapshot.js' -o -name 'dochtml-check.txt' \) -delete 2>/dev/null
  done
}
allow_events() {
  for target in com.apple.Safari com.microsoft.Word; do
    for db in "$HOME/Library/Application Support/com.apple.TCC/TCC.db" "/Library/Application Support/com.apple.TCC/TCC.db"; do
      log "TCC $target $db: $(sudo sqlite3 "$db" "CREATE TEMP TABLE t AS SELECT * FROM access WHERE service='kTCCServiceAppleEvents' AND indirect_object_identifier='com.apple.systemevents'; UPDATE t SET indirect_object_identifier='$target'; INSERT OR REPLACE INTO access SELECT * FROM t; SELECT count(*) FROM t;" 2>&1 | tr '\n' ' ' | cut -c1-200)"
    done
  done
}

log "macOS $(sw_vers -productVersion), $(uname -m)"
log "screen: $(osascript -e 'tell application "Finder" to get bounds of window of desktop' 2>&1)"
log 'installing Word (Homebrew cask)'
if ! brew install --cask microsoft-word >"$out/brew.log" 2>&1; then
  log 'install failed'; tail -30 "$out/brew.log"; exit 1
fi
log "Word $(defaults read "$app/Contents/Info.plist" CFBundleShortVersionString 2>/dev/null)"
defaults write com.microsoft.Word kSubUIAppCompletedFirstRunSetup1507 -bool true
defaults write com.microsoft.autoupdate2 HowToCheck -string Manual
brew install cliclick >/dev/null 2>&1 && log 'cliclick ready' || log 'cliclick missing'
allow_events
# (a throwaway machine: the macro question is answered for good, so that no sheet waits under a screenshot)
defaults write com.microsoft.Word VisualBasicMacroExecutionState -string EnabledAll

# ---- A. the builder on this Mac
log 'A. building on this Mac with scripts/html2word.py'
log "python3: $(python3 --version 2>&1), Chrome: $(ls -d '/Applications/Google Chrome.app' 2>&1)"
python3 "$root/scripts/html2word.py" "$root/examples/quarterly-report/chart" --doc "$root/examples/quarterly-report/report.docx" \
  --at 'replace:{{chart}}' --caption 'Revenue by quarter' -o "$out/mac-built.docm" --no-author --lang en 2>&1 | tee -a "$out/steps.log"
unzip -l "$out/mac-built.docm" 2>&1 | tail -20 | tee -a "$out/steps.log"
cp "$root/examples/quarterly-report.docm" "$out/win-built.docm"

# $1 = the document, $2 = the letter of the screenshots, $3 = full | short
try_doc() {
  doc="$1"; p="$2"
  killall "$wd" >/dev/null 2>&1; sleep 6
  killall Safari 'Google Chrome' >/dev/null 2>&1
  forget
  open -a "$app" "$doc"
  sleep 45
  shot "${p}01-opened"
  sheets enable
  sleep 5
  shot "${p}02-ready"
  ui dump

  # 1. do the macros compile and run on this Mac, can the files of a page be written? (a message box + a file)
  ( osascript -e "tell application \"$wd\" to run VB macro macro name \"DocHtml_Check\"" >"$out/${p}-as-check.txt" 2>&1 & pid=$!
    sleep 12; screencapture -x "$out/${p}03-check.png"
    osascript -l JavaScript "$here/ui.js" "$wd" texts >"$out/${p}03-check-texts.txt" 2>&1 & tp=$!
    sleep 15; kill $tp 2>/dev/null
    osascript -l JavaScript "$here/ui.js" "$wd" press '^ok$' >>"$out/steps.log" 2>&1
    sleep 2; cliclick kp:return >/dev/null 2>&1; sleep 3; kill $pid 2>/dev/null )
  log "AppleScript DocHtml_Check: $(tr '\n\r' '  ' <"$out/${p}-as-check.txt" | cut -c1-600)"
  log "texts of the check: $(tr '\n\r' '  ' <"$out/${p}03-check-texts.txt" | cut -c1-2000)"
  where_check "${p}-check.txt"
  shot "${p}04-after-check"
  ui dump

  # 2. the macro a person runs: the page opens in the browser with the values of the document
  ask 'run VB macro macro name "DocHtml_Open"' "${p}-as-open.txt" 25
  sleep 8
  shot "${p}05-open"
  log "frontmost: $(front)"
  browsers
  where_files "${p}-snapshot-1.js"
  page_text "${p}-page-first.txt"
  [ "${3:-full}" = short ] && return

  # 3. the document changes: does the page in the browser follow?
  open -a "$app"; sleep 3
  ask 'set content of text object of (cell 3 of row 2 of table 1 of active document) to "2400"' "${p}-as-cell.txt"
  ask 'select (text object of paragraph 3 of active document)' "${p}-as-select.txt"
  sleep 8
  shot "${p}06-after-change"
  where_files "${p}-snapshot-2.js"
  if [ -f "$out/${p}-snapshot-1.js" ] && [ -f "$out/${p}-snapshot-2.js" ]; then
    if cmp -s "$out/${p}-snapshot-1.js" "$out/${p}-snapshot-2.js"; then log 'snapshot unchanged after the change'; else log 'snapshot CHANGED after the change'; fi
  fi
  osascript -e 'tell application "System Events" to set frontmost of (first process whose name is "Safari") to true' >>"$out/steps.log" 2>&1
  sleep 6
  shot "${p}07-browser-again"
  page_text "${p}-page-after-change.txt"

  # 4. the way of a person: a double click on the picture of the page
  killall Safari >/dev/null 2>&1; sleep 2
  forget
  open -a "$app"; sleep 4
  # the chart is further down the page: a smaller view first, then a page down at a time until its orange bar is seen
  ask 'set percentage of zoom options of view of active window to 50' "${p}-as-zoom.txt" 10
  sleep 3
  spot=''
  for try in 1 2 3 4; do
    shot "${p}08-before-double-click-$try"
    spot="$(python3 "$here/find_color.py" "$out/${p}08-before-double-click-$try.png" 2>>"$out/steps.log")"
    log "orange bar of the still picture, try $try (x y of its middle, size of the screenshot): ${spot:-not found}"
    [ -n "$spot" ] && break
    cliclick kp:page-down >>"$out/steps.log" 2>&1
    sleep 3
  done
  if [ -n "$spot" ]; then
    read -r sx sy pw ph <<<"$spot"
    sw="$(osascript -e 'tell application "Finder" to get bounds of window of desktop' | awk -F', ' '{print $3}')"
    pt="$(awk -v x="$sx" -v y="$sy" -v pw="$pw" -v sw="$sw" 'BEGIN { s = sw / pw; printf "%d,%d", x * s, y * s }')"
    log "double click at $pt"
    cliclick "c:$pt" >>"$out/steps.log" 2>&1; sleep 1
    cliclick "dc:$pt" >>"$out/steps.log" 2>&1
    sleep 12
    shot "${p}09-after-double-click"
    log "frontmost: $(front)"
    browsers
    where_files "${p}-snapshot-3.js"
    [ -f "$out/${p}-snapshot-3.js" ] && log 'the double click wrote the files of the page' || log 'no files after the double click'
    page_text "${p}-page-double-click.txt"
  fi
  open -a "$app"; sleep 3
  ask 'run VB macro macro name "DocHtml_Check"' "${p}-as-check2.txt" 10
  cliclick kp:return >/dev/null 2>&1
  where_check "${p}-check-2.txt"
}

log 'B. the document built on Windows (examples/quarterly-report.docm)'
try_doc "$out/win-built.docm" b full
if [ -f "$out/mac-built.docm" ]; then
  log 'C. the document built on this Mac'
  try_doc "$out/mac-built.docm" c short
else
  log 'C. the builder wrote no file'
fi

log 'sandbox messages of the last minutes'
/usr/bin/log show --last 8m --style compact --predicate '(eventMessage CONTAINS[c] "deny") AND (eventMessage CONTAINS[c] "Word" OR eventMessage CONTAINS[c] "doc-html")' 2>/dev/null | tail -40 >"$out/sandbox.log"
wc -l "$out/sandbox.log" | tee -a "$out/steps.log"
log 'processes at the end'
ps -axo pid,comm | grep -iE 'word|safari|chrome' | grep -v grep | cut -c1-160 | tee -a "$out/steps.log"
log 'done'
