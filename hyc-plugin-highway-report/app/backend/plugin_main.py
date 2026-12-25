# -*- coding: utf-8 -*-
"""HycAgent 插件专用启动入口：复用桌面后端，支持插件私有数据目录与端口。"""
import os
import sys

BASE = os.path.dirname(os.path.abspath(__file__))
if BASE not in sys.path:
    sys.path.insert(0, BASE)

import uvicorn
from config import HOST, PORT
import main as backend

backend._recover_interrupted_generations()
if __name__ == "__main__":
    uvicorn.run(backend.app, host=HOST, port=PORT, log_level="warning", access_log=False)
