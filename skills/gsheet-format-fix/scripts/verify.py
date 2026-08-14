# -*- coding: utf-8 -*-
"""
證據型驗證：比對「儲存格內容」與「Excel 實際渲染出來的 PDF 文字」。
只要有一段文字在 PDF 裡找不到，就代表它在 Excel 裡看不見。

用法:
    python verify.py <xlsx> <renderdir> [--label 標題] [--json out.json]

離開碼: 0 = 沒有文字遺失；1 = 有遺失
"""
import sys, os, re, json, argparse, unicodedata
import openpyxl
import pymupdf

MIN_SEG = 4          # 太短的片段容易誤判，跳過


def norm(s: str) -> str:
    return re.sub(r'\s+', '', unicodedata.normalize('NFKC', s))


def audit(xlsx, renderdir):
    wb = openpyxl.load_workbook(xlsx, data_only=True)
    missing, cells = [], set()
    pages = blank = 0
    for idx, ws in enumerate(wb.worksheets, 1):
        p = os.path.join(renderdir, f"sheet{idx:02d}.pdf")
        if not os.path.exists(p):
            continue
        d = pymupdf.open(p)
        pages += len(d)
        blank += sum(1 for pg in d if not pg.get_text().strip() and not pg.get_images())
        txt = norm("\n".join(pg.get_text() for pg in d))
        d.close()
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not isinstance(v, str) or not v.strip():
                    continue
                for seg in v.split('\n'):
                    if len(norm(seg)) >= MIN_SEG and norm(seg) not in txt:
                        missing.append(dict(sheet=ws.title, cell=c.coordinate, text=seg[:120]))
                        cells.add((ws.title, c.coordinate))
    return dict(missing=missing, missing_segments=len(missing),
                affected_cells=len(cells), pages=pages, blank_pages=blank)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('xlsx')
    ap.add_argument('renderdir')
    ap.add_argument('--label', default='驗證')
    ap.add_argument('--json', dest='jsonout')
    a = ap.parse_args()

    r = audit(a.xlsx, a.renderdir)
    print(f"===== {a.label} =====")
    print(f"  看不見的文字段數 : {r['missing_segments']}")
    print(f"  受影響儲存格     : {r['affected_cells']}")
    print(f"  列印總頁數       : {r['pages']}   全空白頁: {r['blank_pages']}")
    for m in r['missing'][:60]:
        print(f"     {m['sheet'][:28]} {m['cell']} -> {m['text']}")
    if len(r['missing']) > 60:
        print(f"     ... 另有 {len(r['missing']) - 60} 段")

    if a.jsonout:
        with open(a.jsonout, 'w', encoding='utf-8') as f:
            json.dump(r, f, ensure_ascii=False, indent=1)

    sys.exit(1 if r['missing_segments'] else 0)


if __name__ == '__main__':
    main()
