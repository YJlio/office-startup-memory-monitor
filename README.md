# 办公软件启动与内存统计工具

Windows 桌面工具，用于统计办公软件的启动时间和内存占用，并将结果写入 Excel 工作簿。支持飞书、WorkBuddy、豆包、Microsoft Edge、Excel 和 PowerPoint，具体项目可自行选择。

**开始测试会结束所选软件的已有进程，请先保存工作。** Edge 测试会打开百度网页。工具会采集所选人员、部门及电脑信息，并在本地保存结果；分享结果前请检查其中的数据。

## 使用条件

- Windows 电脑，以及需要测试的软件。
- Microsoft Excel：用于保存测试结果到工作簿。PowerPoint 测试需要安装 PowerPoint。
- 从源码运行需要 Python 3.12，以及 `requirements.txt` 中的依赖。

## 从源码运行

在项目目录执行：

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
Copy-Item '空白人员表_模板.xlsx' '未命名表格.xlsx'
.\.venv\Scripts\python.exe main.py
```

首次使用时点击“添加人员”，选择用电状态和待测软件，检查程序路径后开始测试。测试结果保存在程序目录的“测试结果”文件夹，并写入所选的人员工作簿。软件支持调整测试顺序。`test.xlsx` 和 `test.pptx` 是启动计时使用的空白文件，请保留在程序目录。

程序会修改所选工作簿中的相应人员行，使用自己的表格前建议先备份。不要将填写后的工作簿、测试结果或本机路径配置上传到公共仓库。

## 功能范围

- 飞书和 Excel 测试三次，三次均成功时计算平均值；PowerPoint 测试一次，等待文件窗口出现。
- Edge 测试会打开多个窗口；完成启动测试后采集进程内存和系统内存。
- 云文档测试在此版本中关闭。原业务文档链接未包含在项目中，现有云文档识别逻辑也不保证适用于其他文档。
- 本项目在本机完成空白人员表读取和合成数据写入、回读测试；具体办公软件、版本和环境可能影响测试结果。

## 许可证

项目代码采用 [MIT License](LICENSE)。第三方依赖各自适用其许可证。
