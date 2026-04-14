# Word/Excel 批量替换工具

一个基于 Python + Tkinter 的 Windows 桌面工具，用于递归扫描指定目录下的 Word 和 Excel 文件，并将文件中的旧字符串替换为新字符串。

当前版本特性：
- 图形界面操作，适合非技术用户
- 支持选择处理目录
- 支持输入旧字符串和新字符串
- 支持处理范围选择：仅 Word、仅 Excel、两者都处理
- 支持实时日志输出
- 支持取消处理
- 不依赖 Microsoft Office
- 当前支持格式：`.docx`、`.xlsx`

## 项目文件

- [replace_office_text.py](replace_office_text.py)：主程序源码
- [requirements.txt](requirements.txt)：Python 依赖
- [dist/office_replace_gui.exe](dist/office_replace_gui.exe)：已打包的 Windows 可执行文件

## 运行方式

### 方式 1：直接运行 exe

双击 [dist/office_replace_gui.exe](dist/office_replace_gui.exe) 即可启动。

### 方式 2：运行 Python 源码

环境要求：
- Windows
- Python 3.11+（当前开发环境为 Python 3.14）

安装依赖：

```bash
pip install -r requirements.txt
```

运行程序：

```bash
python replace_office_text.py
```

## 使用说明

1. 启动程序
2. 选择需要处理的文件夹
3. 输入被替换的旧字符串
4. 输入替换后的新字符串
5. 选择处理范围：仅 Word / 仅 Excel / 两者都处理
6. 点击“开始处理”
7. 在日志区域查看处理进度和结果
8. 如需中断，点击“取消”

## 支持范围

支持：
- `.docx`
- `.xlsx`

暂不支持：
- `.doc`
- `.xls`

如果要支持 `.doc` / `.xls`，建议后续引入 LibreOffice 转换流程，或改用 Office COM 自动化方案。

## 打包 exe

本项目使用 PyInstaller 打包。

打包命令：

```bash
pyinstaller --noconfirm --clean --onefile --windowed --name office_replace_gui replace_office_text.py
```

打包输出目录：
- [dist](dist)

## 测试说明

如果需要手动验证递归扫描和中文路径处理，可自行创建或重新生成测试样例文件。

## 仓库建议

提交仓库时建议保留：
- 源代码
- README
- requirements.txt
- `.gitignore`

通常不建议提交：
- 虚拟环境目录
- Python 缓存目录
- 构建中间产物
- 临时压缩包

## 已知限制

- Word 替换基于 `python-docx`，复杂排版下如果目标字符串被拆分到多个 run，中间可能无法命中
- Excel 仅替换字符串类型单元格，不处理公式结果中的文本替换
- 单文件 exe 首次启动可能有短暂解包等待，这是 PyInstaller onefile 的正常表现
