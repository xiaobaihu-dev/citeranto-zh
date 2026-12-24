# 测试

```
python tests/run_all.py            # 全部运行
python tests/run_all.py run_exe    # 只运行其中几个脚本
python tests/run_all.py --update   # 把当前输出作为预期输出
```

每个 `run_*.py` 脚本在工作文件夹（临时文件夹，或 `CS_WORK`）里生成 Word 文档，用 `citeranto_zh.py` 处理，并打印结果。`run_all.py` 把路径、日期和版本号换成占位符后，与 `expected/<脚本>.txt` 比较。

- `run_convert.py`：Zotero、EndNote、Mendeley Cite、Citavi 和 Word 引文互相转换，列出写出的文件和其中的引文。
- `run_window.py`：在虚拟屏幕上操作窗口，需要 Linux、tkinter 和 Xvfb，否则跳过。
- `run_launch.py`：启动文件 `start_citeranto_zh.pyw` 的提示，只在 Linux 上运行。
- `run_exe.py`：编译 `tools/launcher/launcher.c`（`citeranto_zh.exe` 的源码），检查它让 Windows 做什么，需要 Linux 或 macOS 上的 C 编译器。
- `run_package.py`：制作安装包 `citeranto-zh.zip`，检查它单独解压后能否使用。
- `run_same.py`：检查 `citeranto_zh.py` 与英文版写出的文件是否完全相同，需要英文版的文件夹（环境变量 `CITERANTO_EN`），否则跳过。

`citeranto_zh.py` 和两个启动文件由 `tools/zh/make_zh.py` 生成。要修改界面文字，请改 `tools/zh/zh_CN.json`，然后重新生成。
