打包说明

准备

- 安装 Python 3.8+（64 位建议）
- 在项目根目录打开终端（包含 `main.py` 与 `gui_launcher.py`）

安装依赖

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

生成可执行文件（Windows）

1. 先为控制台主体生成 `main.exe`（保留控制台以便交互）

```powershell
pyinstaller --onefile --console main.py
```

2. 为图形选择器生成无控制台的 `gui_launcher.exe`

```powershell
pyinstaller --onefile --windowed gui_launcher.py
```

3. 打包完成后，会在 `dist` 目录下生成两个 exe：`main.exe` 与 `gui_launcher.exe`。
   将它们放在同一目录，即可直接运行 `gui_launcher.exe`，选择 Excel 文件夹后会启动 `main.exe`，在控制台中进行练习交互。

注意

- 如果需要包含额外的数据文件或更复杂的打包规则，可参考 PyInstaller 文档。
- 如果打包时出现缺少模块错误，请将相应库添加到 `requirements.txt` 并重新安装。
"# question" 
