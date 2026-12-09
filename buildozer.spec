[app]
title = 收款管理系统
package.name = collectionapp
package.domain = org.collection
source.dir = .
source.include_exts = py,png,jpg,kv,atlas,ttf
version = 1.0.0
requirements = python3,kivy==2.2.1,openpyxl
orientation = portrait
android.permissions = WRITE_EXTERNAL_STORAGE,READ_EXTERNAL_STORAGE
android.api = 33
android.minapi = 21
android.ndk = 25b
android.accept_sdk_license = True
android.build_tools_version = 33.0.2

# 【核心修复】强制使用没有 Bug 的 2023 年稳定版 p4a
p4a.branch = 2023.09.12
