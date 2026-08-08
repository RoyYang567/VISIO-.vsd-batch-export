# Visio 批量转图片 (vsd2png)

[**English**](README.en.md) | 中文

选好目录、一键批量把 `.vsd` / `.vsdx` 文件导出为 PNG/JPG 图片，自动保留目录结构。基于本地安装的 Microsoft Visio（COM 自动化）。

## 功能

- **批量导出**：递归扫描所选目录下的所有 `.vsd` / `.vsdx` 文件。
- **页面范围**：可「跳过每页最后 N 页」和「仅导出每页前 N 页」。
- **跳过背景页**：自动识别 Visio 背景页（PageType）并跳过。
- **独立输出目录 (xxx-en)**：可选将结果输出到 `<输入目录>-en`，保持原始目录结构、文件名追加 `-en`，便于区分不同版本。
- **图片格式**：支持 `.png` / `.jpg`。
- **界面日志**：后台线程 + 队列回显，转换大目录不卡 UI。

## 运行方式

### 直接运行（需安装 Python + 依赖）

```bash
pip install pywin32
python vsd2png.py
```

> 需要 Windows + 已安装 Microsoft Visio（本工具通过 COM 调用 Visio.Application）。

### 免安装 exe（Release 下载）

从 [Releases](https://github.com/RoyYang567/VISIO-.vsd-batch-export/releases) 下载 `Vsd2Png.exe`，双击即用（仍需本机装有 Visio）。

## 使用

1. 点击「浏览…」选择包含 `.vsd` 文件的根目录。
2. （可选）设置「跳过每页最后 N 页」「仅导出每页前 N 页」。
3. 选择图片格式、是否输出到 `xxx-en` 目录。
4. 点击「开始转换」，日志区实时显示进度。

## 构建 exe（可选）

```bash
pip install pyinstaller pywin32
pyinstaller Vsd2Png.spec
```

生成的可执行文件在 `dist/Vsd2Png.exe`。
