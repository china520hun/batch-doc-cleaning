# -*- coding: utf-8 -*-
"""批量文档文本提取器（模板）
用法: python extract_all.py <清单文件> <源目录> <输出目录>
清单文件: 每行一个相对路径(如 "子目录/文件名.docx")
依赖: python-docx / python-pptx / openpyxl / pypdf
环境参考: managed python 可能缺库; 系统 python(E:\Python) 通常齐全
"""
import sys, re
from pathlib import Path

def docx_text(p):
    import docx
    d = docx.Document(str(p))
    parts = [pa.text for pa in d.paragraphs]
    for tb in d.tables:
        for row in tb.rows:
            parts.append(" | ".join(c.text.replace("\n", " ") for c in row.cells))
    return "\n".join(parts)

def pptx_text(p):
    from pptx import Presentation
    prs = Presentation(str(p))
    parts = []
    for i, slide in enumerate(prs.slides, 1):
        parts.append(f"\n--- Slide {i} ---")
        for sh in slide.shapes:
            if sh.has_text_frame:
                t = sh.text_frame.text.strip()
                if t: parts.append(t)
            if sh.has_table:
                for r in sh.table.rows:
                    parts.append(" | ".join(c.text.strip() for c in r.cells))
    return "\n".join(parts)

def pdf_text(p):
    from pypdf import PdfReader
    r = PdfReader(str(p))
    parts = []
    for i, pg in enumerate(r.pages, 1):
        t = pg.extract_text() or ""
        if t.strip(): parts.append(f"\n--- p{i} ---\n" + t)
    return "\n".join(parts)

def xlsx_probe(p):
    import openpyxl
    wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
    infos = []
    for s in wb.sheetnames[:6]:
        ws = wb[s]; hdr = ""
        for row in ws.iter_rows(min_row=1, max_row=1, values_only=True):
            hdr = " | ".join(str(v)[:15] for v in row[:6] if v is not None)
        infos.append(f"- **{s}**（{ws.max_row}行×{ws.max_column}列）：{hdr}")
    wb.close()
    return "\n".join(infos)

def csv_head(p):
    with open(p, encoding="utf-8-sig", errors="ignore") as f:
        head = f.readline().strip()[:90]
        n = sum(1 for _ in f)
    return f"CSV {n+1} 行 | 表头: {head}"

def main():
    lst, src, out = sys.argv[1], Path(sys.argv[2]), Path(sys.argv[3])
    out.mkdir(parents=True, exist_ok=True)
    for rel in [l for l in Path(lst).read_text(encoding="utf-8").splitlines() if l]:
        p = src / rel
        ext = p.suffix.lower()
        try:
            if ext == ".docx": t = docx_text(p)
            elif ext == ".pptx": t = pptx_text(p)
            elif ext == ".pdf": t = pdf_text(p)
            elif ext == ".xlsx": t = xlsx_probe(p)
            elif ext == ".csv": t = csv_head(p)
            else:
                print(f"[skip] {rel}"); continue
            (out / f"{p.stem}.txt").write_text(t, encoding="utf-8")
            zh = len(re.findall(r'[\u4e00-\u9fff]', t))
            print(f"[OK] {rel} | {zh} 汉字")
        except Exception as e:
            print(f"[FAIL] {rel} | {str(e)[:60]}")

if __name__ == "__main__":
    main()
