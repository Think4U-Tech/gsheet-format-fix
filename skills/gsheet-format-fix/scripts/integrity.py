# -*- coding: utf-8 -*-
"""
完整性檢查：確認修正版與原始檔「只差格式，內容一字未動」。

用法:
    python integrity.py <original.xlsx> <fixed.xlsx>

離開碼: 0 = 內容完全一致；1 = 有差異（必須人工確認）
"""
import sys
import openpyxl


def main(src, dst):
    a = openpyxl.load_workbook(src, data_only=True)
    b = openpyxl.load_workbook(dst, data_only=True)

    ok = True
    print(f"分頁數: {len(a.sheetnames)} -> {len(b.sheetnames)}")
    if a.sheetnames != b.sheetnames:
        ok = False
        print("!! 分頁名稱不一致")
        print("   only in src:", set(a.sheetnames) - set(b.sheetnames))
        print("   only in dst:", set(b.sheetnames) - set(a.sheetnames))

    total = diff = 0
    for name in a.sheetnames:
        if name not in b.sheetnames:
            continue
        wa, wbs = a[name], b[name]
        va = {c.coordinate: c.value for r in wa.iter_rows() for c in r if c.value is not None}
        vb = {c.coordinate: c.value for r in wbs.iter_rows() for c in r if c.value is not None}
        total += len(va)
        lost = {k: v for k, v in va.items() if k not in vb}
        added = {k: v for k, v in vb.items() if k not in va}
        chg = {k: (va[k], vb[k]) for k in va if k in vb and va[k] != vb[k]}
        if lost or added or chg:
            ok = False
            diff += len(lost) + len(added) + len(chg)
            print(f"\n!! {name}")
            for k, v in list(lost.items())[:5]:
                print(f"   遺失 {k} = {str(v)[:60]!r}")
            for k, v in list(added.items())[:5]:
                print(f"   新增 {k} = {str(v)[:60]!r}")
            for k, (x, y) in list(chg.items())[:5]:
                print(f"   變更 {k}: {str(x)[:40]!r} -> {str(y)[:40]!r}")

    print(f"\n比對 {total:,} 個有值儲存格，內容差異 = {diff}")

    print("\n結構物件保留狀況:")
    for name in a.sheetnames:
        if name not in b.sheetnames:
            continue
        wa, wbs = a[name], b[name]
        ma = len(wa.merged_cells.ranges)
        mb = len(wbs.merged_cells.ranges)
        ia = len(getattr(wa, '_images', []))
        ib = len(getattr(wbs, '_images', []))
        ha = sum(1 for r in wa.iter_rows() for c in r if c.hyperlink)
        hb = sum(1 for r in wbs.iter_rows() for c in r if c.hyperlink)
        bad = (ma != mb) or (ia != ib) or (ha != hb)
        if bad:
            ok = False
        print(f"  {name[:34]:<36} 合併 {ma}->{mb}  圖片 {ia}->{ib}  超連結 {ha}->{hb}"
              + ("   <== 有變化" if bad else ""))

    sys.exit(0 if ok else 1)


if __name__ == '__main__':
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(2)
    main(sys.argv[1], sys.argv[2])
