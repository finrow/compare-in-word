#!/bin/sh
#
# install.sh — installs Compare in Word for the current user.
#
#   1. copies the scripts to ~/Library/Application Support/CompareInWord;
#   2. builds the launcher app that holds the macOS permissions;
#   3. installs the Finder Quick Action into ~/Library/Services;
#   4. checks the permissions, so macOS asks for them now.
#
# Re-run it any time to update. settings.conf is never overwritten, and the
# launcher app is left alone unless its source changed, so its permissions
# survive an update.
#
#   ./install.sh --no-setup    skip step 4

set -e
REPO=$(CDPATH= cd -- "$(dirname -- "$0")" && pwd)
SUPPORT="$HOME/Library/Application Support/CompareInWord"
SERVICES="$HOME/Library/Services"

RUN_SETUP=1
[ "$1" = "--no-setup" ] && RUN_SETUP=0

say() { printf '\033[1m%s\033[0m\n' "$1"; }

say "Installing support files to $SUPPORT"
mkdir -p "$SUPPORT"
for f in compare-in-word.sh compare-in-word.applescript show-dialog.applescript; do
    cp "$REPO/support/$f" "$SUPPORT/$f"
done
chmod +x "$SUPPORT/compare-in-word.sh"
cp "$REPO/README.md" "$SUPPORT/README.md" 2>/dev/null || true
if [ -f "$SUPPORT/settings.conf" ]; then
    cp "$REPO/support/settings.conf" "$SUPPORT/settings.conf.default"
else
    cp "$REPO/support/settings.conf" "$SUPPORT/settings.conf"
fi
# Files copied from a downloaded zip carry a quarantine flag; clear it.
xattr -dr com.apple.quarantine "$SUPPORT" 2>/dev/null || true

# --- launcher app ------------------------------------------------------------
# macOS grants Automation and Accessibility to an app, and for an ad-hoc signed
# one it identifies the app by its exact contents. Rebuilding it therefore
# throws the grants away, so it is rebuilt only when its source (or this
# recipe) changed, or when its signature no longer verifies.
APP="$SUPPORT/Compare in Word.app"
STAMP="$SUPPORT/.launcher.sha256"
RECIPE=1
want=$( { cat "$REPO/support/launcher.applescript"; echo "recipe $RECIPE"; } | /usr/bin/shasum -a 256 | cut -d' ' -f1)
have=$(cat "$STAMP" 2>/dev/null || true)
if [ ! -d "$APP" ] || [ "$want" != "$have" ] || ! /usr/bin/codesign --verify --strict "$APP" 2>/dev/null; then
    say "Building the launcher app"
    if [ -d "$APP" ]; then
        # The old grants are bound to the old build and can never match the
        # new one. Clear them, or the row under Accessibility stays switched
        # on while doing nothing.
        REBUILT=1
        /usr/bin/tccutil reset Accessibility com.compareinword.launcher >/dev/null 2>&1 || true
        /usr/bin/tccutil reset AppleEvents com.compareinword.launcher >/dev/null 2>&1 || true
    fi
    rm -rf "$APP"
    if ! out=$(/usr/bin/osacompile -o "$APP" "$REPO/support/launcher.applescript" 2>&1); then
        printf 'Could not build the launcher app:\n%s\n' "$out" >&2
        exit 1
    fi
    plist="$APP/Contents/Info.plist"
    /usr/bin/plutil -replace CFBundleIdentifier -string com.compareinword.launcher "$plist"
    /usr/bin/plutil -replace CFBundleName -string "Compare in Word" "$plist"
    # No Dock icon and no menu bar: it runs for a few seconds behind Word.
    /usr/bin/plutil -replace LSUIElement -bool true "$plist"
    /usr/bin/plutil -replace NSAppleEventsUsageDescription -string \
        "Compare in Word opens your two documents in Microsoft Word and fills in its Compare Documents dialog." "$plist"
    # osacompile declares every permission an applet could conceivably want.
    # This one wants none of these.
    for k in NSAppleMusicUsageDescription NSCalendarsUsageDescription NSCameraUsageDescription \
             NSContactsUsageDescription NSHomeKitUsageDescription NSMicrophoneUsageDescription \
             NSPhotoLibraryUsageDescription NSRemindersUsageDescription NSSiriUsageDescription \
             NSSystemAdministrationUsageDescription; do
        /usr/bin/plutil -remove "$k" "$plist" 2>/dev/null || true
    done
    /usr/bin/codesign --force --sign - "$APP" 2>/dev/null
    printf '%s\n' "$want" > "$STAMP"
else
    say "Launcher app is up to date (permissions kept)"
fi

say "Installing the Finder action to $SERVICES"
mkdir -p "$SERVICES"
dest="$SERVICES/Compare in Word.workflow"
rm -rf "$dest"
mkdir -p "$dest/Contents/Resources"
cp "$REPO/services/template/Contents/Info.plist" "$dest/Contents/Info.plist"
u1=$(uuidgen); u2=$(uuidgen); u3=$(uuidgen)
sed -e "s/__UUID1__/$u1/g" -e "s/__UUID2__/$u2/g" -e "s/__UUID3__/$u3/g" \
    "$REPO/services/template/Contents/Resources/document.wflow" > "$dest/Contents/Resources/document.wflow"
plutil -convert binary1 "$dest/Contents/Resources/document.wflow" >/dev/null 2>&1 || true
xattr -dr com.apple.quarantine "$dest" 2>/dev/null || true

# Make Finder notice the new service.
/System/Library/CoreServices/pbs -flush >/dev/null 2>&1 || true
/System/Library/CoreServices/pbs -update >/dev/null 2>&1 || true

say "Done."
cat <<'MSG'

Select two Word documents in Finder and right-click: "Compare in Word" is in
the menu (under Services if your menu is long).

It needs two permissions, both for "Compare in Word" (not Finder):
  - Accessibility: System Settings > Privacy & Security > Device Control and
    Data Access (called Accessibility on older macOS). Switch on "Compare in
    Word". Without it the dialog cannot be filled in.
  - Automation: allow it to control Microsoft Word and System Events when
    macOS asks.

Settings: ~/Library/Application Support/CompareInWord/settings.conf
Log of the last run: ~/Library/Application Support/CompareInWord/trace.txt
MSG

if [ "${REBUILT:-0}" = 1 ]; then
    cat <<'MSG'

The launcher app was rebuilt, so macOS treats it as a new app and will ask for
both permissions again.
MSG
fi

if [ "$RUN_SETUP" = 1 ]; then
    say "Checking permissions (macOS may ask you now)"
    # Not waited for: it ends in a dialog, and the installer should not hang on it.
    /usr/bin/open -n "$APP" --args --setup
fi
