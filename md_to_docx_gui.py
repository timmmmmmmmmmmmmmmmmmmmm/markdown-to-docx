#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
md_to_docx GUI — 图形界面版
=============================
双击运行 → 弹窗选择 .md 文件 → 选择保存位置 → 自动转换 → 打开文件夹。

无需安装，首次运行会自动安装依赖。
"""

import sys
import os
import subprocess
import time
from pathlib import Path

# ═══════════════════════════════════════════════════════════════
# 自动安装依赖（优先用已安装的包，否则自动 pip）
# ═══════════════════════════════════════════════════════════════

try:
    from markdown_to_docx import MdToDocx
except ImportError:
    print("正在安装 markdown-to-docx 包...")
    subprocess.check_call(
        [sys.executable, '-m', 'pip', 'install', '--upgrade', 'markdown-to-docx']
    )
    print("安装完成！\n")
    from markdown_to_docx import MdToDocx

# ═══════════════════════════════════════════════════════════════
# tkinter（Python 内置，无需安装）
# ═══════════════════════════════════════════════════════════════

import tkinter as tk
from tkinter import filedialog, messagebox


def main():
    # ── 初始化 tkinter（隐藏主窗口）─────────────────────────
    root = tk.Tk()
    root.withdraw()

    # ── 第 1 步：选择源文件 ─────────────────────────────────
    files = filedialog.askopenfilenames(
        title="选择要转换的 Markdown 文件（可多选）",
        filetypes=[("Markdown 文件", "*.md"), ("所有文件", "*.*")],
    )
    if not files:
        # 用户取消选择，直接退出
        root.destroy()
        return

    paths = [Path(f) for f in files]
    print(f"已选择 {len(paths)} 个文件：")
    for p in paths:
        print(f"  {p.name}")

    # ── 第 2 步：选择输出目录 ───────────────────────────────
    output_dir = filedialog.askdirectory(
        title="选择转换后的文件保存位置",
        mustexist=True,
    )
    if not output_dir:
        print("未选择保存位置，已取消。")
        root.destroy()
        return

    out_root = Path(output_dir)
    print(f"输出目录: {out_root}\n")

    # ── 第 3 步：逐个转换 ───────────────────────────────────
    success = 0
    fail = 0
    all_warnings = []

    for i, src in enumerate(paths, 1):
        name = src.name
        dst = out_root / f"{src.stem}.docx"
        print(f"[{i}/{len(paths)}] {name} ... ", end='', flush=True)

        try:
            converter = MdToDocx(src)
            converter.convert(dst)
            success += 1
            print("OK")
            for w in converter.warnings:
                print(f"       ⚠ {w}")
                all_warnings.append(f"{name}: {w}")
        except Exception as e:
            print(f"失败: {e}")
            fail += 1

    # ── 第 4 步：结果弹窗 ───────────────────────────────────
    lines = [f"转换完成！"]
    lines.append(f"")
    lines.append(f"  成功: {success} 个文件")
    if fail:
        lines.append(f"  失败: {fail} 个文件")
    if all_warnings:
        lines.append(f"")
        lines.append(f"警告 ({len(all_warnings)} 条):")
        for w in all_warnings[:5]:
            lines.append(f"  · {w}")
        if len(all_warnings) > 5:
            lines.append(f"  · ... 等 {len(all_warnings)} 条")

    msg = "\n".join(lines)
    print(f"\n{msg}\n")
    messagebox.showinfo("转换结果", msg)

    # ── 第 5 步：打开输出文件夹 ─────────────────────────────
    try:
        os.startfile(str(out_root))
    except Exception:
        pass  # 非 Windows 系统忽略

    root.destroy()


if __name__ == '__main__':
    main()
