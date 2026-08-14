# -*- coding: utf-8 -*-
"""
偵測 Google Sheets 匯出的 xlsx 會在 Excel 跑版的儲存格。

規則式偵測（不依賴渲染），輸出給修正腳本使用：
  ① 儲存格含換行字元 \n 但 wrap_text=False  -> Excel 會把多行擠成一行後切掉
  ② wrap_text=True 但列高被鎖死             -> 交給 Excel 實測列高處理
  ③ 合併儲存格 + 多行文字                    -> Excel 不會對合併格 AutoFit
  ④ 未換行、文字比欄寬長且右邊有內容          -> 被硬切

用法:
    python detect.py <xlsx> <outdir>
產出:
    wrap_targets.csv  要開自動換行的儲存格
    sheetinfo.csv     每張表的內容邊界（給清空白列/設列印範圍用）
    gs_ranges.csv     模式A：要在 Google Sheets 上設 WRAP 的 A1 範圍
    detect.json       完整偵測結果
"""
import sys, os, csv, json, math, unicodedata
import openpyxl
from openpyxl.utils import get_column_letter, range_boundaries

DEFAULT_COL_W = 12.63


def text_units(s: str, size: float) -> float:
    """估算文字寬度，單位為 Excel 欄寬（CJK 全形算 2）。只用於規則④的粗篩。"""
    u = 0.0
    for ch in s:
        u += 2.0 if unicodedata.east_asian_width(ch) in ('W', 'F') else 1.0
    return u * (size / 11.0)


def col_width(ws, idx):
    cd = ws.column_dimensions.get(get_column_letter(idx))
    if cd is not None and cd.width is not None:
        return cd.width
    return ws.sheet_format.defaultColWidth or DEFAULT_COL_W


def runs_to_a1(col_letter, rows):
    """把同一欄的列號壓成連續區間，減少 Google Sheets API 呼叫次數。"""
    out, rows = [], sorted(rows)
    start = prev = rows[0]
    for r in rows[1:]:
        if r == prev + 1:
            prev = r
            continue
        out.append(f"{col_letter}{start}:{col_letter}{prev}")
        start = prev = r
    out.append(f"{col_letter}{start}:{col_letter}{prev}")
    return out


def main(xlsx, outdir):
    os.makedirs(outdir, exist_ok=True)
    wb = openpyxl.load_workbook(xlsx, data_only=True)

    wrap_targets, info, detected = [], [], []
    gs_cells = {}   # sheet -> {col_idx: [rows]}

    for ws in wb.worksheets:
        merged_tl, merged_all = {}, set()
        for rng in ws.merged_cells.ranges:
            c0, r0, c1, r1 = range_boundaries(str(rng))
            merged_tl[(r0, c0)] = str(rng)
            for rr in range(r0, r1 + 1):
                for cc in range(c0, c1 + 1):
                    merged_all.add((rr, cc))

        last_r = last_c = 0
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None:
                    last_r = max(last_r, c.row)
                    last_c = max(last_c, c.column)
        for rng in ws.merged_cells.ranges:
            c0, r0, c1, r1 = range_boundaries(str(rng))
            last_r, last_c = max(last_r, r1), max(last_c, c1)
        has_img = len(getattr(ws, '_images', [])) > 0
        info.append([ws.title, last_r, last_c, get_column_letter(max(last_c, 1)), int(has_img)])

        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not isinstance(v, str) or not v.strip():
                    continue
                r, col = c.row, c.column
                if (r, col) in merged_all and (r, col) not in merged_tl:
                    continue                      # 合併範圍的非左上角，沒有自己的內容
                wrap = bool(c.alignment.wrap_text)
                mg = merged_tl.get((r, col), '')
                has_lf = '\n' in v
                cause = None

                if has_lf and not wrap:
                    cause = '1_有換行字元但自動換行關閉'
                elif has_lf and mg:
                    cause = '3_合併儲存格多行文字'
                elif wrap:
                    rd = ws.row_dimensions.get(r)
                    if rd is not None and rd.customHeight and rd.height:
                        # 粗估行數，只在明顯裝不下時才回報（實際列高一律由 Excel 實測）
                        size = c.font.size or 11
                        if mg:
                            b = range_boundaries(mg)
                            w = sum(col_width(ws, k) for k in range(b[0], b[2] + 1))
                            nrow = b[3] - b[1] + 1
                        else:
                            w, nrow = col_width(ws, col), 1
                        lines = sum(max(1, math.ceil(text_units(ln, size) / max(w - 1.2, 1)))
                                    for ln in v.split('\n'))
                        if lines * (size * 1.42) > rd.height * nrow + 2:
                            cause = '2_列高被鎖死'
                else:
                    size = c.font.size or 11
                    if mg:
                        b = range_boundaries(mg)
                        own_w = sum(col_width(ws, k) for k in range(b[0], b[2] + 1))
                        right_col = b[2]
                    else:
                        own_w = col_width(ws, col)
                        right_col = col
                    nxt = ws.cell(row=r, column=right_col + 1).value
                    blocked = nxt is not None and str(nxt).strip() != ''
                    need = text_units(v, size)
                    # 到本表最後一個有內容的欄為止，總共還有多少寬度可以溢出
                    spill_w = sum(col_width(ws, k) for k in range(col, max(last_c, right_col) + 1))
                    if need > own_w + 0.5 and blocked:
                        cause = '4_未換行且被右側擋住'
                    elif need > spill_w + 0.5:
                        # 目前靠溢出到右邊空白欄才看得到，一旦設了列印範圍就會被切
                        cause = '4_未換行且溢出到列印範圍外'

                if cause is None:
                    continue

                detected.append(dict(sheet=ws.title, cell=c.coordinate, merge=mg,
                                     cause=cause, text=v[:120]))
                # ①③④ 需要開自動換行；② 只需要調列高（交給 Excel 量測）
                if not cause.startswith('2_'):
                    wrap_targets.append([ws.title, c.coordinate, mg, 1 if mg else 0, cause])
                if has_lf:
                    gs_cells.setdefault(ws.title, {}).setdefault(col, []).append(r)

    def dump(name, header, rows):
        with open(os.path.join(outdir, name), 'w', encoding='utf-8-sig', newline='') as f:
            w = csv.writer(f)
            w.writerow(header)
            w.writerows(rows)

    dump('wrap_targets.csv', ['Sheet', 'Cell', 'MergeRange', 'IsMerged', 'Cause'], wrap_targets)
    dump('sheetinfo.csv', ['Sheet', 'LastRow', 'LastCol', 'LastColLetter', 'HasImage'], info)

    gs_rows = []
    for sheet, cols in gs_cells.items():
        for col, rows in sorted(cols.items()):
            for a1 in runs_to_a1(get_column_letter(col), rows):
                gs_rows.append([sheet, a1])
    dump('gs_ranges.csv', ['Sheet', 'A1Range'], gs_rows)

    with open(os.path.join(outdir, 'detect.json'), 'w', encoding='utf-8') as f:
        json.dump(detected, f, ensure_ascii=False, indent=1)

    from collections import Counter
    cc = Counter(d['cause'] for d in detected)
    print(f"偵測到需要處理的儲存格: {len(detected)}")
    for k, v in sorted(cc.items()):
        print(f"   {k}: {v}")
    print(f"要開自動換行: {len(wrap_targets)} 格")
    print(f"模式A 需要的 Google Sheets API 呼叫: {len(gs_rows)} 次")


if __name__ == '__main__':
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)
    main(sys.argv[1], sys.argv[2])
