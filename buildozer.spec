[app]
title = SerialExcel
package.name = serialexcel
package.domain = org.example.serialexcel

source.dir = .
source.include_exts = py,kv,png,xml,jar,aar

requirements = python3,kivy,pyjnius,openpyxl

android.api = 33
android.minapi = 21
android.ndk = 25b

android.permissions = WRITE_EXTERNAL_STORAGE,READ_EXTERNAL_STORAGE
android.features = android.hardware.usb.host

android.add_aars = libs/usb-serial-for-android-3.9.0.aar

fullscreen = 0
orientation = portrait

[buildozer]
log_level = 2
warn_on_root = 0
