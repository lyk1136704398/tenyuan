import uvicorn
import webbrowser
import threading
import time
import os
from dotenv import load_dotenv

# 加载 .env 文件中的环境变量
load_dotenv()

HOST = os.environ.get("HOST", "127.0.0.1")
PORT = int(os.environ.get("PORT", 8000))
ROOT_PATH = ""  # 空，不使用 root_path

URL = f"http://{HOST}:{PORT}/easydata"

def open_browser():
    time.sleep(1.5)
    webbrowser.open(URL)

def main():
    print(f"\n服务地址: {URL}\n")
    threading.Thread(target=open_browser, daemon=True).start()

    uvicorn.run(
        "backend.api.app:app",
        host=HOST,
        port=PORT,
        log_level="info",
        reload=False,
        root_path=ROOT_PATH,
    )

if __name__ == "__main__":
    main()
