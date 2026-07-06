# 条款原文检索工具

一个 Windows 中文图形化小工具，用于在指定文件夹内搜索 PDF、Word、Excel 文件中的词条，并列出命中的原文片段。

## 功能

- 选择文件夹，输入词条后搜索。
- 可填写排除词，多个排除词可用空格、逗号、分号或顿号分隔。
- 支持 `.pdf`、`.docx`、`.xlsx`、`.xlsm`。
- 可选择是否包含子文件夹、是否区分大小写。
- 结果显示文件名、类型、位置、命中原文、完整路径。
- 支持复制选中、复制全部。
- 支持导出 CSV 和 Excel。
- 双击结果可打开对应文件。

## 运行

首次使用建议先双击：

```bat
install.bat
```

它会使用 `D:\Software\Anaconda\python.exe` 创建本地 `.venv` 虚拟环境，并安装依赖。

之后直接双击：

```bat
run.bat
```

如果你的 Anaconda 不在 `D:\Software\Anaconda`，请修改 `install.bat` 和 `run.bat` 里的 `ANACONDA_PY` 路径。

如果不想使用虚拟环境，也可以手动在本目录运行：

```bat
python -m pip install -r requirements.txt
```

## 打包 EXE

先完成依赖安装，然后双击：

```bat
build.bat
```

打包完成后，程序位于：

```text
dist\clause-searcher.exe
```

## 说明

PDF 目前依赖文本抽取。如果 PDF 是扫描图片，可能需要后续增加 OCR 才能搜索图片里的文字。
