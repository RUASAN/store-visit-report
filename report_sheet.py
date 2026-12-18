# -*- coding: utf-8 -*-
"""パソコンで直接書く人のための Excel の報告シート（report.xlsx）を、用紙の形から作る。

form.py の「出す」「取り込む」のたびに作り直す。節・見るところ・選ぶ欄・欄・表は形のデータから、
基本と要点の欄は下の BASE / AIMS から作る（index.html の基本・要点と同じ中身にしておく）。
"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties

# index.html の基本の欄と同じ（変えたら両方そろえる）
BASE = [
    ('見た店（社名・店名）', None, '例：○○スポーツ ○○店'),
    ('見た人（部署・役職）', None, '例：部署・役職'),
    ('競合店か自社店か', ['競合店', '自社店'], ''),
    ('見た品種・コーナー', None, '例：ランニングシューズ。店全体なら「店全体」'),
    ('店の種別', ['ロードサイド（単独の店）', 'モール・ショッピングセンターの中', '駅前・街なか', 'アウトレット', 'その他'], ''),
    ('目的：何を確かめに行ったか', None, '例：年末の初売り前に、値引きをどこでどう見せているか'),
    ('日時', None, '例：2026-12-20（日）14:00'),
]
AIMS = ['売上（客数・客単価）', '粗利率（値引きを減らす）', '在庫', 'メーカーの負担', '人の手間']

NAVY, BLUE, PALE, LINE, INK2, GRAY = '002F6C', '004098', 'EAF0F8', 'D9DEE8', '5A6472', 'F2F4F7'
F = 'Noto Sans JP'
thin = Side(style='thin', color=LINE)
box = Border(left=thin, right=thin, top=thin, bottom=thin)
dash = Side(style='dashed', color='9DB8DC')
dbox = Border(left=dash, right=dash, top=dash, bottom=dash)
LAST = 'E'          # 中身は B〜E の4列
WIDTH = {'A': 2, 'B': 26, 'C': 22, 'D': 22, 'E': 22}


class Sheet:
    def __init__(self, ws):
        self.ws, self.r, self.dvs, self.starts = ws, 1, {}, []

    def font(self, **k):
        k.setdefault('name', F); k.setdefault('size', 10.5)
        return Font(**k)

    def merge(self, c1='B', c2=LAST):
        self.ws.merge_cells(f'{c1}{self.r}:{c2}{self.r}')

    def gap(self, h=8):
        self.ws.row_dimensions[self.r].height = h; self.r += 1

    def title(self, t, sub):
        c = self.ws[f'B{self.r}']; c.value = t; c.font = self.font(size=10, bold=True, color=BLUE)
        self.r += 1
        c = self.ws[f'B{self.r}']; c.value = sub; c.font = self.font(size=9, color=INK2)
        for col in 'BCDE':
            self.ws[f'{col}{self.r}'].border = Border(bottom=Side(style='medium', color=BLUE))
        self.r += 1; self.gap()

    def h2(self, t):
        self.starts.append(self.r)   # 節の見出し・見るところ・選ぶ欄までを1つのまとまりにする
        self.gap(10)
        self.merge(); c = self.ws[f'B{self.r}']; c.value = t
        c.font = self.font(size=13, bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor=BLUE)
        c.alignment = Alignment(vertical='center', indent=1)
        self.ws.row_dimensions[self.r].height = 24; self.r += 1

    def h3(self, t):
        self.starts.append(self.r)   # 小見出しから下の欄・表までを1つのまとまりにする
        c = self.ws[f'B{self.r}']; c.value = t; c.font = self.font(size=11, bold=True, color=NAVY)
        self.ws.row_dimensions[self.r].height = 20; self.r += 1

    def note(self, t):
        self.merge(); c = self.ws[f'B{self.r}']; c.value = t
        c.font = self.font(size=9, color=INK2); c.fill = PatternFill('solid', fgColor=GRAY)
        c.alignment = Alignment(wrap_text=True, vertical='top', indent=1)
        lines = sum(1 + len(x) // 50 for x in t.split('\n'))
        self.ws.row_dimensions[self.r].height = 15.5 * lines + 6; self.r += 1

    def drop(self, opts, multi):
        key = (tuple(opts), multi)
        if key not in self.dvs:
            dv = DataValidation(type='list', formula1='"' + ','.join(opts) + '"', allow_blank=True)
            dv.showErrorMessage = False   # 一覧にない言葉も書ける（2つ以上あるとき）
            dv.promptTitle = '選ぶ'
            dv.prompt = '▼から選ぶ。2つ以上あるときは「、」でつないで書いてよい' if multi else '▼から1つ選ぶ'
            dv.showInputMessage = True
            self.ws.add_data_validation(dv); self.dvs[key] = dv
        return self.dvs[key]

    def field(self, label, opts=None, ph='', multi=True, big=False):
        """左に名前、右（C〜E）に書く欄。opts があれば▼で選ぶ欄"""
        a = self.ws[f'B{self.r}']; a.value = label
        a.font = self.font(size=10, color=INK2); a.alignment = Alignment(wrap_text=True, vertical='top')
        self.ws.merge_cells(f'C{self.r}:{LAST}{self.r}')
        c = self.ws[f'C{self.r}']
        c.font = self.font(size=10.5); c.alignment = Alignment(wrap_text=True, vertical='top', indent=1)
        for col in 'CDE':
            self.ws[f'{col}{self.r}'].border = box
        if opts:
            self.drop(opts, multi).add(f'C{self.r}')
            self.ws[f'C{self.r}'].fill = PatternFill('solid', fgColor=PALE)
            c.comment = None
        if ph and not opts:
            # Excel には消える例文が無いので、欄を選んだときに小さな案内で出す
            dv = DataValidation(allow_blank=True, showInputMessage=True, promptTitle='例', prompt=ph[:250])
            self.ws.add_data_validation(dv); dv.add(f'C{self.r}')
        h = 48 if big else (36 if len(label) > 13 else 22)
        self.ws.row_dimensions[self.r].height = h
        self.r += 1

    def bigbox(self, label, h=72):
        self.merge(); c = self.ws[f'B{self.r}']
        for col in 'BCDE':
            self.ws[f'{col}{self.r}'].border = box
        c.alignment = Alignment(wrap_text=True, vertical='top', indent=1); c.font = self.font(size=10.5)
        self.ws.row_dimensions[self.r].height = h
        self.r += 1

    def photo(self, t='写真を貼る場所（挿入 → 画像。撮っていなければ空けたままでよい）', h=112):
        self.starts.append(self.r)
        self.merge(); c = self.ws[f'B{self.r}']; c.value = t
        c.font = self.font(size=9, color='9DB8DC'); c.alignment = Alignment(horizontal='center', vertical='center')
        for col in 'BCDE':
            self.ws[f'{col}{self.r}'].border = dbox
        self.ws.row_dimensions[self.r].height = h; self.r += 1

    def table(self, heads, rows, ex='', drops=None):
        cols = 'BCDE'[:len(heads)] if len(heads) <= 4 else None
        if cols is None:
            raise ValueError('表の列は4つまで')
        # 列が4つより少ないときは最後の列を E までのばす
        spans = []
        for i, hd in enumerate(heads):
            c1 = 'BCDE'[i]; c2 = LAST if i == len(heads) - 1 else c1
            spans.append((c1, c2))
        for (c1, c2), hd in zip(spans, heads):
            if c1 != c2: self.ws.merge_cells(f'{c1}{self.r}:{c2}{self.r}')
            c = self.ws[f'{c1}{self.r}']; c.value = hd
            c.font = self.font(size=10, bold=True, color=BLUE); c.fill = PatternFill('solid', fgColor=PALE)
            for col in 'BCDE'[ 'BCDE'.index(c1): 'BCDE'.index(c2) + 1]:
                self.ws[f'{col}{self.r}'].border = Border(bottom=Side(style='medium', color=BLUE))
                self.ws[f'{col}{self.r}'].fill = PatternFill('solid', fgColor=PALE)
        self.ws.row_dimensions[self.r].height = 20; self.r += 1
        for k in range(rows):
            for i, (c1, c2) in enumerate(spans):
                if c1 != c2: self.ws.merge_cells(f'{c1}{self.r}:{c2}{self.r}')
                c = self.ws[f'{c1}{self.r}']; c.font = self.font(size=10.5)
                c.alignment = Alignment(wrap_text=True, vertical='top', indent=1)
                for col in 'BCDE'['BCDE'.index(c1): 'BCDE'.index(c2) + 1]:
                    self.ws[f'{col}{self.r}'].border = box
                if drops and i in drops:
                    self.drop(drops[i], False).add(f'{c1}{self.r}')
                    c.fill = PatternFill('solid', fgColor=PALE)
            self.ws.row_dimensions[self.r].height = 28; self.r += 1
        if ex:
            c = self.ws[f'B{self.r}']; c.value = ex; c.font = self.font(size=9, color=INK2); self.r += 1


def write_report(secs, path):
    wb = Workbook(); ws = wb.active; ws.title = '報告'
    for k, v in WIDTH.items(): ws.column_dimensions[k].width = v
    ws.sheet_view.showGridLines = False
    s = Sheet(ws)
    s.title('店舗視察報告', 'パソコンで書く報告シート。水色の欄は ▼ で選ぶ。書かない欄は空けたままでよい')

    for label, opts, ph in BASE:
        s.field(label, opts, ph, multi=False)

    s.h2('要点（最後に書く）')
    s.h3('結論（3つまで）：何を見て、だから自社は何をするか'); s.bigbox(None, 66)
    s.h3('自社との差：自社の同じ売場ではどうか。分からなければ「自社は未確認」'); s.bigbox(None, 40)
    s.h3('自社で変えること')
    s.table(['何を変えるか', '狙う数字（▼で選ぶ）', '何で確かめるか'], 3,
            '例：入口の値引きの POP をやめ、値引きなしの売れ筋を前に出す ／ 粗利率 ／ 値引きなしで売れた割合（店・半月）',
            drops={1: AIMS})

    for i, x in enumerate(secs, start=1):
        s.h2(f'{i}  {x["name"]}')
        if x.get('free'):
            s.h3(x['free']); s.bigbox(None, 90)
            for _ in range(2 if (x.get('max') or 0) > 2 else 1): s.photo()
            continue
        look, shoot = x.get('look', []), x.get('shoot', [])
        if look or shoot:
            s.note('\n'.join('・' + t for t in look) + ('\n撮るなら：' + '／'.join(shoot) if shoot else ''))
        for lab, opts in x.get('pick', []):
            s.field(lab, opts)
        for lab, ex in x.get('grid', []):
            s.field(lab, None, ex)
        s.h3('見たこと：場所・品種・数（目測でよい）。感想より、見えたこと'); s.bigbox(None, 54)
        t = x.get('table')
        if t and t.get('heads'):
            s.h3((t.get('title') or '表') + '（書きたいときだけ）')
            s.table(t['heads'][:4], 2, t.get('ex', ''))
        s.photo()

    # まとまりの途中でページが切れないように、収まらないまとまりの前で改ページする（A4 縦・余白 0.5in で 1 ページ約 760pt）
    from openpyxl.worksheet.pagebreak import Break
    def hgt(r):
        h = ws.row_dimensions[r].height
        return h if h else 15
    CAP, used = 760, 0
    starts = sorted(set(s.starts)) + [s.r]
    for r in range(1, starts[0]): used += hgt(r)
    for a, b in zip(starts, starts[1:]):
        blk = sum(hgt(r) for r in range(a, b))
        if used + blk > CAP and used > 0:
            ws.row_breaks.append(Break(id=a - 1)); used = 0
        used += blk
        while used > CAP: used -= CAP
    ws.print_area = f'A1:{LAST}{s.r}'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = 'portrait'
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.print_options.horizontalCentered = True
    ws.oddFooter.center.text = '&P / &N'

    hp = wb.create_sheet('使い方')
    hp.column_dimensions['A'].width = 100
    for t in ['パソコンで書く報告シートの使い方', '',
              '1. 「報告」のシートに書く。水色の欄は、押すと出る ▼ から選ぶ。2つ以上あるときは「、」でつないで書いてよい',
              '2. 写真は、点線の枠の上に「挿入 → 画像」で貼る。枠に合わせて小さくする',
              '3. 書かない欄・使わない写真の枠は空けたままでよい。消さなくてよい',
              '4. できたら「ファイル → 名前を付けて保存」で、ファイル名を「店舗視察報告_店名_日付」にする',
              '5. PDF にするときは「ファイル → エクスポート → PDF」。A4 縦で、横幅が1ページに収まる',
              '',
              'スマホで書いた報告と同じ節・同じ選ぶ言葉なので、並べて比べられる。']:
        hp.append([t])
    hp['A1'].font = Font(name=F, bold=True, size=13, color=NAVY)
    for row in hp.iter_rows(min_row=2):
        row[0].font = Font(name=F, size=10.5); row[0].alignment = Alignment(wrap_text=True)
    wb.active = 0
    wb.save(path)
