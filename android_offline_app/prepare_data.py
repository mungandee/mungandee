import os
import shutil


APP_DIR = os.path.dirname(os.path.abspath(__file__))
TARGET_DATA_DIR = os.path.join(APP_DIR, "data")
SOURCE_DATA_DIR = os.path.join(os.path.dirname(APP_DIR), "data")


def main():
    os.makedirs(TARGET_DATA_DIR, exist_ok=True)
    names = ["แทนคำ.json", "vocab.json"]
    for name in names:
        src = os.path.join(SOURCE_DATA_DIR, name)
        dst = os.path.join(TARGET_DATA_DIR, name)
        if not os.path.exists(src):
            print(f"ไม่พบไฟล์ต้นทาง: {src}")
            continue
        shutil.copy2(src, dst)
        print(f"คัดลอกแล้ว: {dst}")


if __name__ == "__main__":
    main()
