#!/bin/bash
# Runs on TestMu's machine. Based on TestMu's Maestro sample.

# Update adb, which Maestro needs
sudo rm -f /usr/bin/adb
sudo rm -rf /usr/lib/android-sdk/platform-tools
sudo mkdir -p /usr/local/android-sdk
cd /usr/local/android-sdk || exit 1
sudo curl -OL https://dl.google.com/android/repository/platform-tools-latest-linux.zip
sudo unzip -o platform-tools-latest-linux.zip
sudo rm -f platform-tools-latest-linux.zip
sudo ln -s /usr/local/android-sdk/platform-tools/adb /usr/bin/adb
sudo cp -r /usr/local/android-sdk/platform-tools /usr/lib/android-sdk/

# Install Maestro (2.6.1 is the version TestMu pins)
export MAESTRO_VERSION=2.6.1
curl -Ls "https://get.maestro.mobile.dev" | bash
sleep 5
