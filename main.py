"""
จุดเข้าแอปสำหรับบรรจุเป็น APK (python-for-android / Buildozer bootstrap webview).
เปิด WebView ไปที่เซิร์ฟเวอร์ในเครื่อง — ดู buildozer.spec (p4a.port).
"""

from android_webapp import run


if __name__ == "__main__":
    run(host="127.0.0.1", port=8787)
