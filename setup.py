import sys
from cx_Freeze import setup, Executable

# 1. 配置打包选项
build_exe_options = {
    "packages": [],          # 需要额外包含的包，例如 ["os", "re"]
    "excludes": [],          # 需要排除的包，例如 ["tkinter"]
    "include_files": ["words.db","word_translate.xlsx"]      # 需要包含的额外文件，例如 ["config.json", "data/"]
}

# 2. 设置程序底座 (base)
# 如果是GUI程序且运行在Windows上，设为 "Win32GUI" 以隐藏控制台
base = None
if sys.platform == "win32":
    base = "gui"

# 3. 配置setup信息
setup(
    name = "words",
    version = "0.1",
    description = "Made by Victor",
    options = {"build_exe": build_exe_options},
    executables = [Executable("word_flashcard.py", base=base, icon="cc.ico")]
)