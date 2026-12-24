#!/bin/sh
# macOS：双击打开 Citeranto 窗口。请把此文件放在 citeranto_zh.py 旁边。
# 第一次 macOS 可能拒绝打开它：右键点它，选“打开”，再点“打开”。
cd "$(dirname "$0")" || exit 1
exec python3 citeranto_zh.py
