[app]
title = Ap 6 Ta Lai
package.name = ap6talai
package.domain = org.talai.ap6
source.dir = .
source.include_exts = py,png,jpg,kv,atlas,xlsx,md
version = 1.6.0
requirements = python3,kivy==2.3.0,requests,urllib3,certifi,charset-normalizer,idna,openpyxl,et_xmlfile,pillow
orientation = portrait
fullscreen = 0
android.permissions = INTERNET,ACCESS_NETWORK_STATE,READ_EXTERNAL_STORAGE,WRITE_EXTERNAL_STORAGE
android.api = 33
android.minapi = 21
android.ndk = 25b
android.archs = arm64-v8a,armeabi-v7a
android.accept_sdk_license = True
icon.filename = %(source.dir)s/assets/logo_ta_lai.png
presplash.filename = %(source.dir)s/assets/logo_ta_lai.png

[buildozer]
log_level = 2
warn_on_root = 1
