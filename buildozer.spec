[app]
title = ZDTakip
package.name = zdtakip
package.domain = org.zd
source.dir = .
source.include_exts = py,png,jpg,kv,atlas,json,ttf
version = 1.0

requirements = python3,kivy==2.3.0,numpy,pandas,python-dateutil,pytz,six,openpyxl,et_xmlfile,pillow

orientation = portrait
fullscreen = 0

# Depolama izinleri (ZDdrive klasörü ve yedekler için)
android.permissions = READ_EXTERNAL_STORAGE,WRITE_EXTERNAL_STORAGE,MANAGE_EXTERNAL_STORAGE

android.api = 33
android.minapi = 24
android.ndk = 25b
android.accept_sdk_license = True
# pandas/numpy derlemesi uzun sürdüğü için tek mimari
android.archs = arm64-v8a
android.allow_backup = True

p4a.branch = develop

[buildozer]
log_level = 2
warn_on_root = 1
