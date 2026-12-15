#!/usr/bin/env python3
"""工商银行历史明细 PDF 水印检测与移除（独立工具，不接入导入流程）。

分两部分：
1. detect() —— 定位两类水印对象
   - 斜向文字水印：独立内容流，带 /gs 透明度 + 旋转 Tm + 少量文本
   - 红色印章：嵌入 RGB 图像，红色像素占主导（黑白二维码不会误判）
2. strip() —— 生成无水印新 PDF（原文件不动）
   - 斜向水印：清空其独立内容流
   - 红色印章：从内容流删掉对应 `q ... cm /XiN Do Q` 绘制指令

用法：
  python py/icbc_watermark.py input.pdf [--output out.pdf] [--detect-only]
"""
import argparse
import os
import re
import sys
from dataclasses import dataclass

import pymupdf

TM_RE = re.compile(
    rb"([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)\s+Tm"
)


@dataclass
class Watermark:
    kind: str            # 'diagonal-text' | 'stamp-image'
    page: int
    stream_xref: int     # 承载绘制的内容流
    target_xref: int     # 水印内容流自身 / 印章图像 xref
    object_name: str = ""
    detail: str = ""


def _is_diagonal_stream(doc, xref: int) -> bool:
    """斜向水印流特征：extgstate 透明度 + 旋转 Tm + 文本数量很少。"""
    try:
        stream = doc.xref_stream(xref)
    except Exception:
        return False
    if b" gs" not in stream:
        return False
    tms = TM_RE.findall(stream)
    if not tms or len(tms) > 20:
        return False
    for a, b, c, d in (m[:4] for m in tms):
        if (a, b, c, d) != (b"1", b"0", b"0", b"1"):
            return True
    return False


def _is_red_image(doc, xref: int) -> bool:
    """红色像素占比 > 1% 且远高于黑白：红色印章。二维码/黑白图不会命中。"""
    try:
        pix = pymupdf.Pixmap(doc, xref)
    except Exception:
        return False
    n = pix.n
    if n < 3:
        return False
    data, total, red = pix.samples, 0, 0
    count = pix.width * pix.height
    step = max(1, count // 20000)
    for i in range(0, count, step):
        off = i * n
        r, g, b = data[off], data[off + 1], data[off + 2]
        total += 1
        if r > 110 and r > g + 35 and r > b + 35:
            red += 1
    return total > 0 and red / total > 0.01


def detect(doc) -> list[Watermark]:
    """定位全部水印对象。不修改文档。"""
    found: list[Watermark] = []
    for page in doc:
        streams = page.get_contents()
        # 1) 斜向文字：独立内容流，整段只画水印
        for xref in streams:
            if _is_diagonal_stream(doc, xref):
                found.append(Watermark(
                    kind="diagonal-text", page=page.number + 1,
                    stream_xref=xref, target_xref=xref,
                    detail=f"stream {xref}, {len(doc.xref_stream(xref))}B",
                ))
        # 2) 红色印章：图像 + 绘制它的内容流
        for img in page.get_images(full=True):
            xref = img[0]
            if not _is_red_image(doc, xref):
                continue
            # get_images(full=True)[7] 是该图像在页面资源里的名字，如 'Xi0'
            name = "/" + img[7] if len(img) > 7 and img[7] else ""
            owner = None
            if name:
                for sxref in streams:
                    if (name + " Do").encode() in doc.xref_stream(sxref):
                        owner = sxref
                        break
            found.append(Watermark(
                kind="stamp-image", page=page.number + 1,
                stream_xref=owner or 0, target_xref=xref, object_name=name,
                detail=f"image xref {xref} {img[2]}x{img[3]}, {name} in stream {owner}",
            ))
    return found


def strip(doc, marks: list[Watermark]) -> list[str]:
    """原地移除水印，返回实际执行的动作描述。"""
    actions: list[str] = []
    for wm in marks:
        if wm.kind == "diagonal-text":
            doc.update_stream(wm.stream_xref, b"")
            actions.append(f"p{wm.page} 清空斜向水印流 {wm.stream_xref}")
        elif wm.kind == "stamp-image":
            if wm.stream_xref and wm.object_name:
                pattern = re.compile(
                    rb"q\s+(?:[-\d.]+\s+){6}cm\s+"
                    + re.escape(wm.object_name.encode())
                    + rb"\s+Do\s+Q\s*"
                )
                stream = doc.xref_stream(wm.stream_xref)
                updated = pattern.sub(b"", stream)
                if updated != stream:
                    doc.update_stream(wm.stream_xref, updated)
                    actions.append(
                        f"p{wm.page} 从流 {wm.stream_xref} 删除印章 {wm.object_name}"
                    )
                    continue
            # 兜底：清空图像数据（保留结构，PDF 仍可打开）
            doc.update_stream(wm.target_xref, b"")
            actions.append(f"p{wm.page} 清空印章图像 {wm.target_xref}")
    return actions


def main() -> None:
    ap = argparse.ArgumentParser(description="工行 PDF 水印检测 / 移除")
    ap.add_argument("input", help="输入 PDF（原文件不改动）")
    ap.add_argument("--output", help="输出 PDF；默认同目录 <原名>_去水印.pdf")
    ap.add_argument("--detect-only", action="store_true", help="只报告水印，不生成文件")
    args = ap.parse_args()

    doc = pymupdf.open(args.input)
    marks = detect(doc)
    print(f"{os.path.basename(args.input)}: {doc.page_count} 页, 检测到 {len(marks)} 处水印")
    for wm in marks:
        print(f"  p{wm.page} {wm.kind}: {wm.detail}")
    if args.detect_only:
        doc.close()
        return
    if not marks:
        print("未检测到水印，不生成输出")
        doc.close()
        return
    for action in strip(doc, marks):
        print("  ->", action)
    output = args.output or os.path.join(
        os.path.dirname(os.path.abspath(args.input)),
        os.path.splitext(os.path.basename(args.input))[0] + "_去水印.pdf",
    )
    doc.save(output, garbage=3, deflate=True)
    doc.close()
    print(f"已生成: {output}")


if __name__ == "__main__":
    main()
