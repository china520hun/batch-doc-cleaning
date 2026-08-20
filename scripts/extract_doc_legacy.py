# -*- coding: utf-8 -*-
"""旧版 .doc 文本启发式提取器（无 Office/LibreOffice 时的保底方案）
原理: .doc 是 OLE2 复合文档, 正文以 UTF-16LE 存储; 扫描二进制流提取连续可打印中文序列。
局限: 25MB 内嵌对象型 .doc 会提取出海量二进制噪音(几十万"汉字") → 直接放弃标 empty。
建议: 提取后按"汉字密度"过滤行, 去掉 OLE 头噪音(Root Entry/SummaryInformation 等)。
"""
import re
import sys
from pathlib import Path

def extract_doc_text(path: Path, zh_density: float = 0.35) -> str:
    data = path.read_bytes()
    chunks, cur = [], bytearray()

    def flush():
        if len(cur) >= 6:
            s = cur.decode("utf-16le", errors="ignore")
            zh = len(re.findall(r'[\u4e00-\u9fff]', s))
            if zh > 0 and zh / len(s) >= zh_density:
                chunks.append(s)
        cur.clear()

    i = 0
    while i + 1 < len(data):
        code = data[i] | (data[i + 1] << 8)
        ok = False
        if 0x4E00 <= code <= 0x9FFF or 0x3000 <= code <= 0x303F or 0xFF00 <= code <= 0xFFEF:
            ok = True
        elif 0x20 <= code < 0x7F:
            ok = True
        elif code in (0x201C, 0x201D, 0x2018, 0x2019, 0x2026, 0x2014, 0x3001, 0x3002, 0xFF0C, 0xFF1F, 0xFF01, 0xFF1B, 0xFF1A):
            ok = True
        if ok:
            cur.append(data[i]); cur.append(data[i + 1])
        else:
            flush()
        i += 2
    flush()

    bad = ("Root Entry", "SummaryInformation", "DocumentSummaryInformation",
           "WordDocument", "Normal.dotm", "WPS Office", "Administrator")
    lines = []
    for ln in "\n".join(chunks).splitlines():
        ln = ln.strip()
        if len(ln) < 2 or any(b in ln for b in bad):
            continue
        if len(re.findall(r'[\u4e00-\u9fff]', ln)) == 0:
            continue
        lines.append(ln)
    return "\n".join(lines)

if __name__ == "__main__":
    # 用法: python extract_doc_legacy.py 文件.doc [输出.txt]
    src = Path(sys.argv[1])
    t = extract_doc_text(src)
    zh = len(re.findall(r'[\u4e00-\u9fff]', t))
    print(f"提取 {zh} 汉字")
    if len(sys.argv) > 2:
        Path(sys.argv[2]).write_text(t, encoding="utf-8")
    else:
        print(t[:500])
    # 提示: 若 zh > 50000, 大概率是二进制噪音(内嵌对象), 建议放弃并标 empty
