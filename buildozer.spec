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
android.api = 34
android.minapi = 21
android.ndk = 25b
android.accept_sdk_license = True

# 核心修复1：只打 64 位包，减少一半的编译时间，避开 32 位的兼容性报错
android.archs = arm64-v8a

# 核心修复2：指定极度稳定的 p4a 分支版本
p4a.branch = v2023.09.12
