[app]
title = Census Report 2027
package.name = censusreport2027
package.domain = org.censusreport2027
source.dir = .
source.include_exts = py,kv,png,jpg,atlas,json,txt
version = 1.1.8
requirements = python3,kivy,openpyxl,et_xmlfile,reportlab,pillow,freetype,charset-normalizer
orientation = portrait
fullscreen = 0
android.api = 35
android.minapi = 23
android.ndk = 27c
android.archs = arm64-v8a
android.permissions =
android.enable_androidx = True
android.accept_sdk_license = True
android.private_storage = True
p4a.bootstrap = sdl2

[buildozer]
log_level = 2
warn_on_root = 1
