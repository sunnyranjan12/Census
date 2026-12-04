#!/bin/bash
set -e
python3 -m pip install --user --upgrade buildozer cython
buildozer android debug
echo "APK output is in bin/"
