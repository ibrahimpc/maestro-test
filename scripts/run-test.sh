#!/bin/bash
# Runs one Maestro test on TestMu's device.
adb devices
/home/ltuser/.maestro/bin/maestro -v
/home/ltuser/.maestro/bin/maestro test "$1" --debug-output ./MaestroLogs --format junit
