"""今までの売上管理Excelから「しょぼい居酒屋 murameshi」の部分だけを抜き出し、
アプリが読み書きできる形式（1ヶ月1シート、シート名は YYYYMM）のExcelを作る。

    python3 tools/convert_excel.py 元のExcel.xlsx 出力先.xlsx

出力したファイルを Google ドライブでスプレッドシートとして開けば、過去の記録として使える。
株式会社ライトピースの列・店長・外注費・レジ金計算表は含めない。
年によって列の並びが違うので、見出しの名前を見て読み取る。
"""
import calendar
import datetime
import re
import sys

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

TITLE = 'しょぼい居酒屋 murameshi'
WEEKDAYS = ['月', '火', '水', '木', '金', '土', '日']  # date.weekday() の順
EXCEL_EPOCH = datetime.date(1899, 12, 30)

# 2020年のランチ／ディナー別の列
SPLIT_CASH = {'ランチ', 'ディナー', 'ランチ現金', 'ディナー現金'}
SPLIT_NONCASH = {'ランチQR', 'ディナーQR', 'ランチ商品券', 'ディナー商品券'}


def num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0


def to_date(v):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, (int, float)) and 30000 < v < 80000:
        return EXCEL_EPOCH + datetime.timedelta(days=int(v))
    return None


def read_month(ws):
    """シートを読んで ({日付: 1日分}, 元の合計行) を返す"""
    rows = list(ws.iter_rows(values_only=True))
    header_idx = next(i for i, r in enumerate(rows[:5]) if r and r[0] == '年月日')
    header = [str(h).strip() if h is not None else '' for h in rows[header_idx]]

    def first(*names):
        for i, h in enumerate(header):
            if h in names:
                return i
        return None

    if first('ランチ', 'ランチ現金') is not None:
        cash_cols = [i for i, h in enumerate(header) if h in SPLIT_CASH]
        noncash_cols = [i for i, h in enumerate(header) if h in SPLIT_NONCASH]
        guest_col = header.index('合計') + 1  # 「合計」のすぐ右が1日の合計客数
    else:
        # 同じ名前の列がライトピース側にもあるので、いちばん左（居酒屋側）を使う
        cash_cols = [first('現金')]
        noncash_cols = [c for c in (first('現金以外', 'QR'), first('商品券')) if c is not None]
        guest_col = first('客数')
    delivery_col = first('宅配売上')
    curry_col = first('通販カレー')
    memo_col = first('天気その他')
    # 見出しのない列に書かれたメモ（2020年3月など）
    unnamed_cols = [i for i, h in enumerate(header) if not h]

    days, total_row = {}, None
    for r in rows[header_idx + 1:]:
        if not r or r[0] is None:
            continue
        if r[0] == '合計':
            total_row = r
            break
        d = to_date(r[0])
        if not d:
            continue
        get = lambda c: r[c] if c is not None and c < len(r) else None
        memo = [str(get(memo_col))] if get(memo_col) not in (None, '') else []
        memo += [str(get(c)) for c in unnamed_cols if isinstance(get(c), str) and get(c).strip()]
        values = [get(c) for c in cash_cols + noncash_cols + [guest_col]]
        days[d] = {
            'cash': sum(num(get(c)) for c in cash_cols),
            'noncash': sum(num(get(c)) for c in noncash_cols),
            'guests': num(get(guest_col)),
            'delivery': num(get(delivery_col)) if delivery_col is not None else None,
            'curry': num(get(curry_col)) if curry_col is not None else None,
            'memo': '／'.join(memo),
            'blank': all(v is None for v in values) and not memo,
        }
    check = None
    if total_row:
        check = {
            'cash': sum(num(total_row[c]) for c in cash_cols),
            'noncash': sum(num(total_row[c]) for c in noncash_cols),
            'guests': num(total_row[guest_col]),
        }
    return days, check, delivery_col is not None, curry_col is not None


def write_month(wb, ym, days, has_delivery, has_curry):
    year, month = int(ym[:4]), int(ym[4:])
    n_days = calendar.monthrange(year, month)[1]
    headers = ['年月日', '曜日', '現金', '現金以外', '客数', '店舗売上', '客単価']
    if has_delivery:
        headers.append('宅配売上')
    if has_curry:
        headers.append('通販カレー')
    headers.append('メモ')
    col = {h: i + 1 for i, h in enumerate(headers)}
    L = {h: get_column_letter(i) for h, i in col.items()}

    ws = wb.create_sheet(ym)
    bold = Font(bold=True)
    fill = PatternFill('solid', fgColor='F3ECE2')
    ws.cell(1, 3, TITLE).font = bold
    for h, c in col.items():
        cell = ws.cell(2, c, h)
        cell.font, cell.fill = bold, fill

    first_row, last_row = 3, 3 + n_days - 1
    for i in range(n_days):
        r = first_row + i
        d = datetime.date(year, month, i + 1)
        ws.cell(r, 1, d).number_format = 'yyyy/mm/dd'
        ws.cell(r, 2, WEEKDAYS[d.weekday()])
        if d.weekday() in (5, 6):
            color = '2C6FBB' if d.weekday() == 5 else 'C0392B'
            ws.cell(r, 1).font = ws.cell(r, 2).font = Font(color=color)
        day = days.get(d)
        if day and not day['blank']:
            ws.cell(r, col['現金'], day['cash'])
            ws.cell(r, col['現金以外'], day['noncash'])
            ws.cell(r, col['客数'], day['guests'])
            if has_delivery:
                ws.cell(r, col['宅配売上'], day['delivery'])
            if has_curry:
                ws.cell(r, col['通販カレー'], day['curry'])
        if day and day['memo']:
            ws.cell(r, col['メモ'], day['memo'])
        ws.cell(r, col['店舗売上'], f'={L["現金"]}{r}+{L["現金以外"]}{r}')
        ws.cell(r, col['客単価'], f'=IFERROR({L["店舗売上"]}{r}/{L["客数"]}{r},"")')

    # 合計・平均（平均は客数が1人以上の日＝営業日だけ）。アプリが作る月シートと同じ式
    total_row, avg_row = last_row + 1, last_row + 2
    ws.cell(total_row, 1, '合計')
    ws.cell(avg_row, 1, '平均(営業日)')
    g = L['客数']
    for h in [h for h in headers if h not in ('年月日', '曜日', '客単価', 'メモ')]:
        c = L[h]
        ws.cell(total_row, col[h], f'=SUM({c}{first_row}:{c}{last_row})')
        ws.cell(avg_row, col[h], f'=IFERROR(AVERAGEIF({g}{first_row}:{g}{last_row},">0",{c}{first_row}:{c}{last_row}),"")')
    ws.cell(total_row, col['客単価'], f'=IFERROR({L["店舗売上"]}{total_row}/{g}{total_row},"")')
    for r in (total_row, avg_row):
        for c in range(1, len(headers) + 1):
            ws.cell(r, c).font, ws.cell(r, c).fill = bold, fill

    for r in range(first_row, avg_row + 1):
        for h in headers[2:-1]:
            ws.cell(r, col[h]).number_format = '#,##0'
    ws.column_dimensions['A'].width = 12
    ws.column_dimensions[L['メモ']].width = 30
    ws.freeze_panes = 'C3'


def main(src, dst):
    values = openpyxl.load_workbook(src, data_only=True)  # 数式ではなく計算済みの値を読む
    out = openpyxl.Workbook()
    out.remove(out.active)
    ok = True
    for ws in values.worksheets:
        if not re.fullmatch(r'\d{6}', ws.title):
            continue
        days, check, has_delivery, has_curry = read_month(ws)
        write_month(out, ws.title, days, has_delivery, has_curry)
        got = {k: sum(d[k] for d in days.values()) for k in ('cash', 'noncash', 'guests')}
        sales = got['cash'] + got['noncash']
        status = 'OK'
        if check and any(round(got[k]) != round(check[k]) for k in got):
            status = f'元の合計行と違う: 元={check}'
            ok = False
        print(f'{ws.title}: 店舗売上 {sales:>10,.0f}円  現金 {got["cash"]:>10,.0f}  現金以外 {got["noncash"]:>9,.0f}  客数 {got["guests"]:>4.0f}  {status}')
    out.save(dst)
    print(f'\n{len(out.sheetnames)}ヶ月分を {dst} に書き出しました')
    return ok


if __name__ == '__main__':
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    sys.exit(0 if main(sys.argv[1], sys.argv[2]) else 1)
