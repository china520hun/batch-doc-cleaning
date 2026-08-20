# -*- coding: utf-8 -*-
"""零汉字改动校验器
对比「提取文本」与「清洗稿正文」的汉字序列是否完全一致（排除 frontmatter 与 --- Slide/p --- 标记）。
用法: python verify_lossless.py <提取目录> <清洗稿目录> <清单文件>
清单: 每行相对路径, 用文件 stem 匹配两边。
通过标准: 每份文件汉字序列逐字一致。
"""
import re
import sys
from pathlib import Path

def zh_seq(t):
    return re.findall(r"[\u4e00-\u9fff]", t)

def strip_fm(t):
    m = re.match(r"^---\n.*?\n---\n", t, re.S)
    return t[m.end():] if m else t

def main():
    work_dir, clean_dir, lst = Path(sys.argv[1]), Path(sys.argv[2]), Path(sys.argv[3])
    ok = 0
    fails = []
    for rel in [l for l in lst.read_text(encoding="utf-8").splitlines() if l]:
        stem = Path(rel).stem
        src = work_dir / f"{stem}.txt"
        cln = clean_dir / f"{stem}.md"
        if not src.exists() or not cln.exists():
            fails.append((stem, "缺源/缺稿")); continue
        s1 = zh_seq(re.sub(r"^--- (Slide|p) \d+ ---\s*$", "", src.read_text(encoding="utf-8", errors="ignore"), flags=re.M))
        s2 = zh_seq(strip_fm(cln.read_text(encoding="utf-8", errors="ignore")))
        if s1 == s2:
            ok += 1
        else:
            fails.append((stem, f"字数 {len(s1)} vs {len(s2)}"))
    print(f"零汉字改动: {ok} 通过")
    for f in fails:
        print("  FAIL", f)

if __name__ == "__main__":
    main()
