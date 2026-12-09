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
# 核心：强行指定编译工具版本
android.build_tools_version = 33.0.2
