import platform
import psutil
import json
from datetime import datetime

info = {}

# OS
info["platform"] = platform.platform()
info["hostname"] = platform.node()
info["os"] = platform.system()
info["os_version"] = platform.version()

print(info)
