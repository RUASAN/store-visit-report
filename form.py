# -*- coding: utf-8 -*-
"""用紙の形（節・見るところ・撮るもの・欄・表の列・写真の枚数）を Excel とやり取りする。

  python form.py 出す              index.html の形から form.xlsx を作る
  python form.py 取り込む 直した.xlsx  直した Excel を確かめて index.html に入れ、form.xlsx も作り直す

取り込みは、おかしなところが1つでもあれば何も書き換えずに止まる。
"""
import json, re, sys, os
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

HERE = os.path.dirname(os.path.abspath(__file__))
HTML = os.path.join(HERE, 'index.html')
XLSX = os.path.join(HERE, 'form.xlsx')
SHEET = '用紙の形'
HEAD = ['種類', '中身', '薄く出る例文', '目次の名前', '記号（触らない）']
KINDS = ['節', '見るところ', '撮るもの', '欄', '表の列', '表の最初の行数', '写真の枚数', '自由に書く欄']
PAT = re.compile(r'(<script type="application/json" id="form">\n)(.*?)(\n</script>)', re.S)


def read_html():
    s = open(HTML, encoding='utf-8').read()
    m = PAT.search(s)
    if not m:
        sys.exit('index.html に形のデータ（id="form"）が見つかりません')
    return s, m, json.loads(m.group(2).replace('<\\/', '</'))


def to_rows(secs):
    rows = []
    for x in secs:
        rows.append(['節', x['name'], '', x.get('nav', ''), x['id']])
        for t in x.get('look', []): rows.append(['見るところ', t, '', '', ''])
        for t in x.get('shoot', []): rows.append(['撮るもの', t, '', '', ''])
        for g in x.get('grid', []): rows.append(['欄', g[0], g[1] if len(g) > 1 else '', '', ''])
        if x.get('table'):
            for i, h in enumerate(x['table']['heads']):
                rows.append(['表の列', h, x['table'].get('ex', '') if i == 0 else '', '', ''])
            rows.append(['表の最初の行数', x['table'].get('rows', 1), '', '', ''])
        if x.get('free'): rows.append(['自由に書く欄', '', x['free'], '', ''])
        if x.get('max'): rows.append(['写真の枚数', x['max'], '', '', ''])
    return rows


def write_xlsx(secs, path=XLSX):
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET
    navy, blue, pale, line = '002F6C', '004098', 'EAF0F8', 'D9DEE8'
    thin = Side(style='thin', color=line)
    ws.append(HEAD)
    for c in ws[1]:
        c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor=navy)
        c.alignment = Alignment(vertical='center')
    for r in to_rows(secs):
        ws.append(r)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical='top'); c.border = Border(top=thin, bottom=thin)
        if row[0].value == '節':
            for c in row:
                c.fill = PatternFill('solid', fgColor=pale); c.font = Font(bold=True, color=blue)
        row[4].font = Font(color='9AA3AF')
    for col, w in zip('ABCDE', (16, 60, 40, 18, 16)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = 'A2'
    dv = DataValidation(type='list', formula1='"' + ','.join(KINDS) + '"', allow_blank=True)
    ws.add_data_validation(dv); dv.add('A2:A500')

    hp = wb.create_sheet('使い方')
    lines = [
        '用紙の形の Excel の使い方',
        '',
        '1行が用紙の1つの部品です。上から順に、用紙の上から下へ並びます。',
        '「節」の行から次の「節」の行までが、その節の中身です。',
        '',
        '種類ごとの書き方',
        '  節：中身＝節の見出し。目次の名前＝上の目次に出る短い名前（空なら見出しをそのまま使う）',
        '  見るところ／撮るもの：中身＝「見るところ・撮るもの」を開いたときに出る1行',
        '  欄：中身＝左に出る欄の名前。薄く出る例文＝書く欄に薄く出る例',
        '  表の列：中身＝列の見出し。1列目の薄く出る例文＝1列目に薄く出る例',
        '  表の最初の行数：中身＝最初から出しておく行の数（あとで「＋ 行を足す」で増やせる）',
        '  写真の枚数：中身＝その節に入れられる写真の上限（書かなければ上限なし）',
        '  自由に書く欄：その節を「写真＋自由に書く欄」だけにする。薄く出る例文＝欄に薄く出る例',
        '',
        'してよいこと：行を足す・消す・順番を入れ替える・文を書き換える。節を足すときは「節」の行から書く',
        '触らないこと：「記号（触らない）」の列。新しい節は空のままでよい（取り込むときに付ける）',
        '',
        '前に書いた報告は、書いたときの形のまま残ります。消した節も、前の報告からは消えません。',
        '「見たこと・自社との差・見立て」の3段、基本の欄、要点の欄は、この Excel では変えられません。',
    ]
    for t in lines:
        hp.append([t])
    hp['A1'].font = Font(bold=True, size=13, color=navy)
    hp['A6'].font = Font(bold=True, color=blue)
    hp.column_dimensions['A'].width = 110
    wb.save(path)


def text(v):
    return '' if v is None else str(v).strip()


def from_xlsx(path):
    wb = load_workbook(path, data_only=True)
    if SHEET not in wb.sheetnames:
        sys.exit(f'「{SHEET}」のシートがありません')
    ws = wb[SHEET]
    head = [text(c.value) for c in ws[1]][:5]
    if head != HEAD:
        sys.exit(f'1行目の見出しが違います：{head}（{HEAD} のままにしてください）')
    secs, errs, cur, used = [], [], None, set()
    for r, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        row = (list(row) + [None] * 5)[:5]
        kind, body, ex, nav, sid = (text(v) for v in row)
        if not any((kind, body, ex, nav, sid)):
            continue
        if kind not in KINDS:
            errs.append(f'{r}行目：種類「{kind}」は使えません（{"・".join(KINDS)}）'); continue
        if kind == '節':
            if not body:
                errs.append(f'{r}行目：節の見出し（中身）が空です'); continue
            cur = {'id': sid, 'name': body, 'nav': nav or body}
            secs.append(cur); continue
        if cur is None:
            errs.append(f'{r}行目：最初の「節」の行より上にあります'); continue
        if kind in ('見るところ', '撮るもの'):
            if body: cur.setdefault('look' if kind == '見るところ' else 'shoot', []).append(body)
        elif kind == '欄':
            if not body: errs.append(f'{r}行目：欄の名前（中身）が空です'); continue
            cur.setdefault('grid', []).append([body, ex])
        elif kind == '表の列':
            if not body: errs.append(f'{r}行目：列の見出し（中身）が空です'); continue
            t = cur.setdefault('table', {'heads': [], 'ex': '', 'rows': 1})
            if not t['heads']: t['ex'] = ex
            t['heads'].append(body)
        elif kind in ('表の最初の行数', '写真の枚数'):
            try:
                n = int(float(body))
            except ValueError:
                errs.append(f'{r}行目：{kind}は数字で書いてください（「{body}」）'); continue
            lo, hi = (0, 10) if kind == '表の最初の行数' else (1, 20)
            if not lo <= n <= hi:
                errs.append(f'{r}行目：{kind}は {lo}〜{hi} にしてください（{n}）'); continue
            if kind == '写真の枚数': cur['max'] = n
            else: cur.setdefault('table', {'heads': [], 'ex': '', 'rows': 1})['rows'] = n
        elif kind == '自由に書く欄':
            cur['free'] = ex or '気づいたこと、気になったことを自由に'
    if not secs:
        errs.append('「節」の行が1つもありません')
    for x in secs:
        if x.get('table') and not x['table']['heads']:
            errs.append(f'節「{x["name"]}」：表の最初の行数だけあって、表の列がありません')
        if x['id']:
            if not re.fullmatch(r'[a-z][a-z0-9_]*', x['id']):
                errs.append(f'節「{x["name"]}」：記号「{x["id"]}」が壊れています（元に戻すか空にしてください）')
            elif x['id'] in used:
                errs.append(f'節「{x["name"]}」：記号「{x["id"]}」が2つあります（節の行を写したときは、写した方の記号を空にしてください）')
            used.add(x['id'])
    if errs:
        sys.exit('取り込みませんでした。直すところ：\n  ' + '\n  '.join(errs))
    n = 1
    for x in secs:
        if not x['id']:
            while f's{n}' in used: n += 1
            x['id'] = f's{n}'; used.add(x['id'])
    return secs


def main():
    if len(sys.argv) >= 2 and sys.argv[1] == '出す':
        _, _, d = read_html()
        write_xlsx(d['secs']); print('form.xlsx を作りました')
    elif len(sys.argv) >= 3 and sys.argv[1] == '取り込む':
        s, m, d = read_html()
        old = {x['id']: x['name'] for x in d['secs']}
        secs = from_xlsx(sys.argv[2])
        js = json.dumps({'secs': secs}, ensure_ascii=False, indent=1).replace('</', '<\\/')
        s = s[:m.start(2)] + js + s[m.end(2):]
        open(HTML, 'w', encoding='utf-8').write(s)
        write_xlsx(secs)
        new = {x['id']: x['name'] for x in secs}
        print(f'取り込みました：節 {len(secs)}')
        for i in new:
            if i not in old: print(f'  足した節：{new[i]}')
            elif old[i] != new[i]: print(f'  名前を変えた節：{old[i]} → {new[i]}')
        for i in old:
            if i not in new: print(f'  消した節：{old[i]}（前の報告には残る）')
    else:
        print(__doc__)


if __name__ == '__main__':
    main()
