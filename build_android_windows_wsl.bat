@echo off
echo Build this project inside Ubuntu WSL2. See README.md.
wsl bash -lc "cd '%CD%' && chmod +x build_android_linux.sh && ./build_android_linux.sh"
pause
