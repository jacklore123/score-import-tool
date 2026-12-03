# 构建 EXE

## Windows 7–11 兼容构建

要兼容 Windows 7，请使用 Python 3.8 32 位或 64 位，以及 PyInstaller 5.13.2。

```powershell
python -m pip install -r requirements.txt
python -m pip install pyinstaller==5.13.2 pyinstaller-hooks-contrib==2023.8
```

## 64 位构建

```powershell
python -m PyInstaller --noconfirm --clean --onefile --windowed `
  --collect-all tkinterdnd2 `
  --name 小兔子成绩匹配导入工具9.3_Win7-11_x64 `
  score_match_import_tool.py
```

## 32 位构建

使用 32 位 Python 3.8 执行同样的命令，并将名称改为：

```text
小兔子成绩匹配导入工具9.3_Win7-11_x86
```

`--collect-all tkinterdnd2` 不能省略，否则单文件程序启动时可能提示找不到 `tkdnd`。

## 常见问题

### Windows 7 无法启动

- 确认使用 x86 或 x64 对应的程序。
- 确认系统为 Windows 7 SP1。
- 程序已内置 Python 3.8、Tk、VC++ 和 Universal C Runtime。

### 杀毒软件误报

PyInstaller 单文件 EXE 可能被误报，可将 `build` 和 `dist` 加入信任区。

### 拖拽功能不可用

确认打包时使用了 `--collect-all tkinterdnd2`。
