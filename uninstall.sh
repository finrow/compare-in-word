#!/bin/sh
# uninstall.sh — removes the Compare in Word Finder action and support files.
set -e
rm -rf "$HOME/Library/Services/Compare in Word.workflow"
rm -rf "$HOME/Library/Application Support/CompareInWord"
# Forget the launcher app's permissions too, so no dead rows are left behind
# under Privacy & Security.
/usr/bin/tccutil reset Accessibility com.compareinword.launcher >/dev/null 2>&1 || true
/usr/bin/tccutil reset AppleEvents com.compareinword.launcher >/dev/null 2>&1 || true
/System/Library/CoreServices/pbs -flush >/dev/null 2>&1 || true
/System/Library/CoreServices/pbs -update >/dev/null 2>&1 || true
echo "Compare in Word removed."
