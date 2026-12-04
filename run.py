import glob
import os
import subprocess
import sys


项目目录 = os.path.dirname(os.path.abspath(__file__))
应用项目列表 = glob.glob(os.path.join(项目目录, "**", "*.App.csproj"), recursive=True)

if not 应用项目列表:
    print("未找到应用项目文件：*.App.csproj")
    sys.exit(1)

项目文件 = 应用项目列表[0]
项目文件名 = os.path.splitext(os.path.basename(项目文件))[0]
程序集目录 = os.path.join(
    os.path.dirname(项目文件),
    "bin",
    "Debug",
    "net9.0-windows",
)
可执行文件 = os.path.join(程序集目录, f"{项目文件名}.exe")

os.chdir(项目目录)

构建结果 = subprocess.run(
    ["dotnet", "build", 项目文件],
    cwd=项目目录,
)
if 构建结果.returncode != 0:
    sys.exit(构建结果.returncode)

if not os.path.exists(可执行文件):
    print(f"未找到可执行文件：{可执行文件}")
    sys.exit(1)

subprocess.Popen([可执行文件], cwd=项目目录)
