# 高等数学试卷答题程序（math-quiz-cut）

一个简单的 Windows 桌面答题小工具：导入一份试卷（`.doc` / `.docx` / `.pdf`），程序会把原卷按题目裁成一张张图片，**一题一页**显示。
程序是DeepSeek V4.1 Flash 1214写的

## 功能

- 支持 `.doc`、`.docx`、`.pdf` 试卷（`.doc` / `.docx` 会先用本机 Word 转成 PDF）
- 一题一页，原卷公式、插图、选项完整显示
- 「上一题 / 下一题」按钮；键盘 `←` `→`、`PageUp` `PageDown`、`Home` `End` 也能切换
- 下拉框直接跳到任意题号
- 右上角「打开试卷…」换一份试卷；自动记住上次打开的试卷和看到第几题
- 窗口大小自适应，题目图片自动缩放以完整显示

## 运行环境

- Windows
- Python 3.10+（开发环境 3.15）
- Python 依赖：`pip install -r requirements.txt`（PyMuPDF、Pillow、NumPy）
- 打开 `.doc` / `.docx` 需要本机安装 Microsoft Word；`.pdf` 可直接打开

## 启动

- 双击 `启动答题程序.bat`
- 或命令行：`python quiz_app.py [试卷路径]`
- 也可以把试卷文件拖到 `启动答题程序.bat` 图标上打开

## 文件说明

| 文件 | 说明 |
| --- | --- |
| `quiz_app.py` | 主程序（Tkinter 界面 + PyMuPDF 切题） |
| `convert_to_pdf.ps1` | 调用 Word 把 .doc / .docx 导出为 PDF |
| `启动答题程序.bat` | Windows 启动脚本（可接收拖入的试卷路径） |
| `requirements.txt` | Python 依赖 |

## 原理简述

1. `.doc` / `.docx` 通过 Word COM 导出为 PDF；`.pdf` 直接使用
2. 用 PyMuPDF 读取文字行，按题号（`1．`、`2．`…）定位每道题，并用像素墨迹块找出每一题的真实上下边界，避免公式、上标串到相邻题
3. 把每道题按原版面渲染成图片，界面中按窗口大小缩放显示

## 许可证

本项目基于 [GNU Lesser General Public License v2.1](LICENSE)（LGPL-2.1）授权。
