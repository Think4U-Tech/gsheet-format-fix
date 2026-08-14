# -*- coding: utf-8 -*-
"""
產出可交付的問題清單 Excel（兩個分頁：修正明細 / 前後對照）。

用法:
    python report.py <workdir> <out.xlsx>

讀取 workdir 內的 detect.json、before.json、after.json
"""
import sys, os, json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

FONT = 'Microsoft JhengHei'
THIN = Side(style='thin', color='BFBFBF')

CAUSE_FIX = {
    '1_有換行字元但自動換行關閉': '開啟該格「自動換行」，列高改為自動',
    '2_列高被鎖死': '把該列列高改為自動調整',
    '3_合併儲存格多行文字': 'Excel 不會對合併格自動長高，需手動把列高調到足夠',
    '4_未換行且被右側擋住': '開啟自動換行或加寬欄位',
    '4_未換行且溢出到列印範圍外': '開啟自動換行（否則設了列印範圍就會被切掉）',
}


def style_header(sh, ncol, color):
    for c in sh[1]:
        c.font = Font(name=FONT, size=11, bold=True, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor=color)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    sh.row_dimensions[1].height = 30
    sh.freeze_panes = 'A2'
    sh.auto_filter.ref = f"A1:{get_column_letter(ncol)}{sh.max_row}"


def style_body(sh):
    for row in sh.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name=FONT, size=10)
            c.alignment = Alignment(vertical='top', wrap_text=True)
            c.border = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def load(work, name):
    p = os.path.join(work, name)
    if not os.path.exists(p):
        return None
    with open(p, encoding='utf-8') as f:
        return json.load(f)


def main(work, out):
    detected = load(work, 'detect.json') or []
    before = load(work, 'before.json')
    after = load(work, 'after.json')

    wb = openpyxl.Workbook()

    sh = wb.active
    sh.title = '修正明細'
    sh.append(['工作表', '儲存格', '合併範圍', '問題原因', '建議修法', '儲存格文字'])
    for d in detected:
        sh.append([d['sheet'], d['cell'], d.get('merge', ''), d['cause'],
                   CAUSE_FIX.get(d['cause'], ''), d['text'].replace('\n', ' ⏎ ')])
    for i, w in enumerate([32, 10, 12, 30, 38, 70], 1):
        sh.column_dimensions[get_column_letter(i)].width = w
    style_header(sh, 6, '2F5597')
    style_body(sh)

    s2 = wb.create_sheet('前後對照')
    s2.append(['指標', '修正前', '修正後', '結果'])
    if before and after:
        rows = [
            ('看不見的文字（段）', before['missing_segments'], after['missing_segments']),
            ('受影響儲存格（格）', before['affected_cells'], after['affected_cells']),
            ('列印總頁數', before['pages'], after['pages']),
            ('全空白頁', before['blank_pages'], after['blank_pages']),
        ]
        for label, b, a in rows:
            s2.append([label, b, a, 'PASS' if a <= b else 'CHECK'])
    else:
        s2.append(['（未執行前後渲染驗證）', '', '', ''])
    for i, w in enumerate([28, 14, 14, 12], 1):
        s2.column_dimensions[get_column_letter(i)].width = w
    style_header(s2, 4, 'C00000')
    style_body(s2)
    for row in s2.iter_rows(min_row=2):
        if row[3].value == 'PASS':
            row[3].fill = PatternFill('solid', fgColor='C6EFCE')
        elif row[3].value == 'CHECK':
            row[3].fill = PatternFill('solid', fgColor='FFC7CE')

    wb.save(out)
    print(f"報告已產出: {out}  (修正明細 {len(detected)} 列)")


if __name__ == '__main__':
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)
    main(sys.argv[1], sys.argv[2])
