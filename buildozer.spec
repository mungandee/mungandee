[app]

title = Thai Replace Offline
package.name = thaireplace
package.domain = org.local

source.dir = .

# รวมสคริปต์ + ไฟล์ JSON ในโฟลเดอร์ data (แทนคำ.json / vocab.json)
source.include_exts = py,json
source.include_patterns = data/*.json

# ไม่ต้องบรรจุโฟลเดอร์ทดสอบหรือผลบิลด์
source.exclude_dirs = tests, bin, .buildozer

version = 0.1

requirements = python3,webviewjni,pyahocorasick,opencc-python-reimplemented

orientation = all

fullscreen = 0

# สร้างเฉพาะ arm64 ช่วยให้บิลด์เร็วขึ้น (แท็บเล็ต/มือถือส่วนใหญ่รองรับ)
android.archs = arm64-v8a

android.permissions = INTERNET

[p4a]

p4a.bootstrap = webview
p4a.port = 8787

[buildozer]

log_level = 2
warn_on_root = 1
