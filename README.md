# 文档格式转换台

一个 Windows 桌面版 `PDF <-> Word` 可视化工具，支持：

- `PDF -> Word`
- `Word -> PDF`
- 批量选择文件
- 自定义输出目录
- 自定义 UI 主题
- 专属应用图标

## 功能说明

工具默认优先使用 `Microsoft Word COM` 做双向转换：

- `PDF -> Word`：将 PDF 转为 `.docx`
- `Word -> PDF`：将 `.doc` / `.docx` 转为 PDF

界面内置主题编辑器，可修改：

- 窗口标题、主标题、副标题
- 主色、背景色、边框色、文字色
- 字体与字号
- 主题预设

主题配置默认保存在程序同目录下的 `ui_theme.json`。

## 运行要求

- Windows
- 已安装 Microsoft Word
- 建议首次使用前先手动打开过一次 Word

说明：

- 该工具依赖 Office 自动化接口完成转换，因此转换效果和兼容性主要取决于本机 Word。
- 如果本机未安装 Word，或者当前系统会话无法调用 Word 自动化，界面会直接提示原因。

## 项目文件

- `app.py`：主程序
- `build_exe.ps1`：PyInstaller 打包脚本
- `generate_icon.py`：图标生成脚本
- `document_converter.ico`：应用图标
- `ui_theme.json`：默认主题配置

## 本地运行

```powershell
python app.py
```

## 安装依赖

```powershell
pip install -r requirements.txt
```

## 打包 EXE

```powershell
powershell -ExecutionPolicy Bypass -File .\build_exe.ps1
```

打包输出目录：

- `release\DocumentConverter\DocumentConverter.exe`

快捷启动入口：

- `launch_document_converter.bat`

## 发布建议

建议将源码上传到 GitHub，`release/` 目录作为本地构建产物保留，不直接提交到仓库。
