[app]

# 应用名称
title = 收款管理系统

# 包名
package.name = collectionapp

# 包域名
package.domain = org.collection

# 源码目录
source.dir = .

# 包含的文件（必须加上 ttf 和 spec，否则字体失效）
source.include_exts = py,png,jpg,kv,atlas,ttf,spec

# 版本号
version = 1.0.0

# 依赖（锁定 Kivy 版本，确保稳定）
requirements = python3,kivy==2.2.1,openpyxl

# 屏幕方向: portrait 竖屏
orientation = portrait

# 全屏模式 (0为不全屏)
fullscreen = 0

# Android 特定设置（申请存储权限，用于导入导出）
android.permissions = WRITE_EXTERNAL_STORAGE,READ_EXTERNAL_STORAGE

# API 版本 (33对应安卓13)
android.api = 33
android.minapi = 21

# 使用 AndroidX
android.enable_androidx = True

# 允许备份
android.allow_backup = True

# 日志级别
log_level = 2

# 允许自动接受协议
android.accept_sdk_license = True

# 锁定 api 版本
android.api = 33
android.minapi = 21
android.ndk = 25b
