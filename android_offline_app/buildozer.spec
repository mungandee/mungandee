[app]

title = Thai Replace Offline
package.name = thaireplace
package.domain = org.local

source.dir = .
source.include_exts = py,json
source.include_patterns = data/*.json
source.exclude_dirs = tests,bin,.buildozer,userdata

version = 0.1

# webviewjni = WebView bootstrap
# opencc-python-reimplemented = pure-python OpenCC
requirements = python3,webviewjni,opencc-python-reimplemented

orientation = portrait,landscape
fullscreen = 0
p4a.bootstrap = webview

android.archs = arm64-v8a
android.permissions = INTERNET
android.accept_sdk_license = True

[buildozer]

log_level = 2
warn_on_root = 1
