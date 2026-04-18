from webapp import run


if __name__ == "__main__":
    # webview bootstrap จะเปิด localhost ตาม p4a.port ใน buildozer.spec
    run(host="127.0.0.1", port=5000)
