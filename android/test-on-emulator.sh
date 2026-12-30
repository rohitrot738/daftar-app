#!/usr/bin/env bash
# Installs the app on the phone or emulator that is connected, and runs the tests of app/src/androidTest there.
# usage: test-on-emulator.sh <the app's APK> <the tests' APK> <folder for the log and what the tests keep> <a later version's APK> [<folder with the files of tests/sizes>]
# With the last one it measures how the phone gets on with large files, and does nothing else.
# ONLY="SlideMenusTest LargeLettersTest": runs these classes and nothing else
set -euo pipefail
app=app.daftar.office.trial
seen=$3
mkdir -p "$seen"
# On a slow computer a part of Android itself may "not respond" for a moment, and its question would lie above the app until
# someone answers. Without a question Android ends an app of which that is true, so a test still notices when it is ours.
adb shell settings put global hide_error_dialogs 1
# Android explains once how to leave a full screen. Here the back key would go to that question and not to the slide show.
adb shell settings put secure immersive_mode_confirmations confirmed
adb install -r "$1"
adb install -r "$2"
adb shell dumpsys package com.google.android.webview | grep -m 1 versionName || true
adb logcat -G 16M || true

# Android is busy with itself for some minutes after its first start. The tests begin when nothing of it is on the screen any
# more but the home screen, also no question from before the setting above: it goes away together with its app.
for _ in $(seq 30); do
  focus=$(adb shell dumpsys window | grep -m 1 mCurrentFocus | tr -d '\r' || true)
  echo "$focus  load: $(adb shell cat /proc/loadavg)"
  case $focus in
    *'Not Responding: '*) app_in_question=${focus##*Not Responding: }; adb shell am force-stop "${app_in_question%%[:\}]*}" ;;
    *aunch*) break ;; # the home screen is called NexusLauncherActivity or the like
  esac
  adb shell am broadcast -a android.intent.action.CLOSE_SYSTEM_DIALOGS > /dev/null || true
  adb shell input keyevent HOME || true
  sleep 5
done

failed=0
run() { # "am instrument" always ends well, so what it writes has to say OK
  adb shell am instrument -w "$@" "$app.test/androidx.test.runner.AndroidJUnitRunner" | tee "$seen/last-run.txt"
  grep -q '^OK (' "$seen/last-run.txt" || failed=1
  adb pull "/sdcard/Android/data/$app/files/kept" "$seen" || true
}
if [ $# -gt 4 ]; then
  adb push "$5" /data/local/tmp/large
  run -e class app.daftar.office.LargeFilesTest
  exit $failed
fi
if [ -n "${ONLY:-}" ]; then
  run -e class "$(printf 'app.daftar.office.%s\n' $ONLY | paste -sd ,)"
  adb logcat -d > "$seen/log.txt" || true
  exit $failed
fi
run -e notClass app.daftar.office.KilledAppTest,app.daftar.office.LargeFilesTest,app.daftar.office.UpdateItselfTest

# A new app again. Between the two halves of this test Android ends its process.
adb shell pm clear "$app"
run -e class app.daftar.office.KilledAppTest#leave
adb shell am force-stop "$app"
run -e class app.daftar.office.KilledAppTest#comeBack

# The app puts a later version in its own place, as one that has got the person's leave for that. Android ends it over that.
adb shell pm clear "$app"
adb push "$4" /data/local/tmp/later.apk
adb shell appops set "$app" REQUEST_INSTALL_PACKAGES allow
adb shell am instrument -w -e class app.daftar.office.UpdateItselfTest#leave "$app.test/androidx.test.runner.AndroidJUnitRunner" || true
run -e class app.daftar.office.UpdateItselfTest#comeBack

adb logcat -d > "$seen/log.txt" || true # it breaks off now and then
exit $failed
