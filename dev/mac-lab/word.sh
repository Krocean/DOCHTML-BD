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
    answer="$(osascript -l JavaScript "$here/ui.js" "$wd" macros "$1" 2>&1 | tr '\n' ' ')"
    log "macro sheet: $(echo "$answer" | cut -c1-500)"
    # (after the macro question the document comes up: nothing else is pressed in that round, or the
    # fallback of "dismiss" would close the window of the document)
    case "$answer" in *'clicked: Enable Macros'*|*'clicked: Disable Macros'*) sleep 8; continue ;; esac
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
  for base in "$HOME/Library/Containers/com.microsoft.Word" "$HOME/Library/Group Containers/UBF8T346G9.Office" /private/var/folders; do
    find "$base" -name 'word-snapshot.js' -not -path '*selftest_*' 2>/dev/null | while read -r f; do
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

# the check a person runs (a message box, and the same text as a file): $1 = name for the files of this step
check() {
  ask 'run VB macro macro name "DocHtml_Check"' "$1-as.txt" 9
  cliclick kp:return >/dev/null 2>&1
  sleep 2
  where_check "$1.txt"
}
# a picture of the page as Word wrote it (the screen of this machine shows the pages of Safari blank):
# $1 = name of the picture. The newest folder with word-snapshot.js is copied and shown by Chrome without a window.
page_picture() {
  newest="$(for base in "$HOME/Library/Containers/com.microsoft.Word" "$HOME/Library/Group Containers/UBF8T346G9.Office" /private/var/folders; do find "$base" -name 'word-snapshot.js' -not -path '*selftest_*' 2>/dev/null; done | head -1)"
  [ -z "$newest" ] && { log "page picture $1: no folder of a page"; return; }
  rm -rf "$out/$1.page"; cp -R "$(dirname "$newest")" "$out/$1.page"
  entry="$(ls "$out/$1.page" | grep -i '\.html$' | head -1)"
  ( '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome' --headless=new --no-first-run --disable-gpu --hide-scrollbars \
      --user-data-dir="$out/chrome-profile" --window-size=960,540 --virtual-time-budget=4000 \
      --screenshot="$out/$1.png" "file://$out/$1.page/$entry" >>"$out/steps.log" 2>&1 & pid=$!; sleep 25; kill $pid 2>/dev/null )
  rm -rf "$out/chrome-profile"
  [ -f "$out/$1.png" ] && log "page picture $1: taken from $newest" || log "page picture $1: Chrome wrote none"
}

# what happened after something was done that should open the page: $1 = prefix of the files, $2 = what was done
opened() {
  sleep 10
  shot "$1-after"
  log "$2 -> frontmost: $(front)"
  browsers
  where_files "$1-snapshot.js"
  if [ -f "$out/$1-snapshot.js" ]; then log "RESULT $2: the files of the page were written"; else log "RESULT $2: NO files of a page"; fi
  page_text "$1-page.txt"
  if grep -q 'Contoso' "$out/$1-page.txt" 2>/dev/null; then log "RESULT $2: the browser shows the page with the values of the document"; else log "RESULT $2: the browser does NOT show the page"; fi
  killall Safari >/dev/null 2>&1; sleep 2
  open -a "$app"; sleep 3
}
# the tab of the document in the ribbon: a button is pressed with the mouse. $1 = prefix, $2 = name of the button,
# $3 = where it is when the list of the window does not tell
ribbon_press() {
  told="$(osascript -l JavaScript "$here/ui.js" "$wd" ribbon HTML "$2" where 2>&1)"
  log "ribbon: $(printf '%s' "$told" | tr '\n' '~' | cut -c1-1500)"
  at="$(printf '%s\n' "$told" | sed -n 's/^spot: //p' | head -1)"
  [ -z "$at" ] && at="$3"
  sleep 1
  shot "$1-tab"
  log "mouse click on the button '$2' at $at"
  cliclick "c:$at" >>"$out/steps.log" 2>&1
  sleep 3
  shot "$1-pressed"
}
ribbon_open() {
  forget
  ribbon_press "$1" 'open in browser' 39,125
  opened "$1" 'the button of the ribbon'
}
# a page down at a time until the orange bar of the chart is seen, then a double click on it: $1 = prefix
double_click_picture() {
  spot=''
  for try in 1 2 3 4 5 6 7 8 9 10; do
    screencapture -x "$out/$1-looking.png" 2>>"$out/steps.log"
    spot="$(python3 "$here/find_color.py" "$out/$1-looking.png" 2>>"$out/steps.log")"
    [ -n "$spot" ] && break
    cliclick kp:page-down >>"$out/steps.log" 2>&1
    sleep 3
  done
  log "orange bar of the still picture after $try look(s) (x y of its middle, size of the screenshot): ${spot:-not found}"
  [ -z "$spot" ] && return
  read -r sx sy pw ph <<<"$spot"
  sw="$(osascript -e 'tell application "Finder" to get bounds of window of desktop' | awk -F', ' '{print $3}')"
  pt="$(awk -v x="$sx" -v y="$sy" -v pw="$pw" -v sw="$sw" 'BEGIN { s = sw / pw; printf "%d,%d", x * s, y * s }')"
  forget
  log "double click at $pt"
  cliclick "dc:$pt" >>"$out/steps.log" 2>&1
  opened "$1" 'a double click on the picture'
}
# opens a document: $1 = the document, $2 = prefix, $3 = fresh (Word is started by it) | running
open_doc() {
  if [ "$3" = fresh ]; then
    killall "$wd" >/dev/null 2>&1; sleep 6
  fi
  killall Safari 'Google Chrome' >/dev/null 2>&1
  forget
  open -a "$app" "$1"
  if [ "$3" = fresh ]; then sleep 45; else sleep 20; fi
  shot "$2-01-opened"
  sheets enable
  sleep 5
  shot "$2-02-ready"
}

log 'B. the document built on Windows; Word is started by opening it. No macro is run by hand before the button.'
open_doc "$out/win-built.docm" b fresh
ribbon_open b-ribbon
ribbon_press b-checkbutton 'check' 125,125
cliclick kp:return >/dev/null 2>&1
sleep 2
where_check b-check-by-button.txt
check b-check-after-ribbon

if grep -q 'Contoso' "$out/b-ribbon-page.txt" 2>/dev/null; then
  log 'V. not needed: the button opened the page'
else
  log 'V. the same pages, the buttons declared the usual way (control As IRibbonControl)'
  rm -rf "$out/vba-v"; cp -R "$root/scripts/vba" "$out/vba-v"
  sed -i '' 's/(Optional ByVal control As Object)/(control As IRibbonControl)/' "$out/vba-v/modDocHtml.bas"
  grep -c 'control As IRibbonControl' "$out/vba-v/modDocHtml.bas" | tee -a "$out/steps.log"
  python3 "$root/scripts/html2word.py" "$root/examples/quarterly-report/chart" --doc "$root/examples/quarterly-report/report.docx"     --at 'replace:{{chart}}' --caption 'Revenue by quarter' -o "$out/variant.docm" --no-author --lang en --vba-dir "$out/vba-v" >>"$out/steps.log" 2>&1
  if [ -f "$out/variant.docm" ]; then
    open_doc "$out/variant.docm" v fresh
    ribbon_open v-ribbon
    check v-check
  else
    log 'V. the builder wrote no file'
  fi
fi

log 'sandbox messages of the last minutes'
/usr/bin/log show --last 8m --style compact --predicate '(eventMessage CONTAINS[c] "deny") AND (eventMessage CONTAINS[c] "Word" OR eventMessage CONTAINS[c] "doc-html")' 2>/dev/null | tail -40 >"$out/sandbox.log"
wc -l "$out/sandbox.log" | tee -a "$out/steps.log"
log 'processes at the end'
ps -axo pid,comm | grep -iE 'word|safari|chrome' | grep -v grep | cut -c1-160 | tee -a "$out/steps.log"
log 'done'
