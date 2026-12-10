# Datas-MD5-XLSX

Windows 图形界面工具，选择本地或 UNC 共享目录，递归计算 MD5 并生成 XLSX 提交清单。只读取源文件，不复制、删除或移动数据。

## 下载 Windows EXE

进入 [Actions](https://github.com/feeday/datas-md5-xlsx/actions/workflows/build-windows.yml)，选择成功的 Build Windows EXE 运行，从 Artifacts 下载 `Datas-MD5-XLSX-Windows-x64` 并解压，双击 `Datas-MD5-XLSX.exe`。成品无需单独安装 Python 或 xlsxwriter。

## 本地打包

安装 Python 3.12 x64 后，双击 `build.bat`。成品位于 `dist/Datas-MD5-XLSX.exe`。

## 使用说明

1. 选择数据目录（支持粘贴 UNC 路径）。
2. 选择源数据目录之外的 XLSX 保存路径。
3. 开始生成，等待 MD5 计算和目录复核完成。

表头：提交相对路径、MD5、字节数、源数据完整路径。支持进度、取消、重复文件统计和超行数分表。源目录中已有文件均纳入统计。不会覆盖已有提交表。
