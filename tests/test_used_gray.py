# -*- coding: utf-8 -*-
"""C-02 写真選びの 「使用済」 (灰色) 表示の試験 — v15.18 (REQ 0003 ① · REQ 0004)
✦ Powered by LEENAI Automation System

要望: PHOTO REPORT に使った写真が、写真選びの一覧でも分かるように 半透明の灰色 (グレーアウト) で表示する。
決め: 灰色でも選べる (今の選び方のまま) · 今選んでいる枠に入っている写真も灰色 · 自動配置 · 組 · 日付 · Word は変えない。

本物の LEENAI_COMMON (Pages の leenai-common.js / .css) を読み込んだ状態で index.html を開き、架空の 1 件
(example.test の値だけ · ログイン · Graph · AI · 保存は通さない) を描いて、実際のクリックで確かめる。
  ① VAN の枠に使った写真 = 灰色 + 「使用済」 (VAN の写真選び)
  ② BALING に使った写真 = BALING の写真選びで灰色 + 「使用済」
  ③ 灰色の写真を押しても選べる
  ④ 選び直したあと もう一度開くと 外した写真は灰色でなくなり 新しい写真が灰色
  ⑤ Word (VAN · BALING) = v15.17 (git 447ba33) と同じ入力で 1 バイトも違わない

使い方:  python tests/test_used_gray.py [index.html のパス]
必要: Python Playwright と Chromium · git (v15.17 を取り出す) · ネット (共通ファイルを読むだけ)
共通ファイルを手元の写しで試すとき: 環境変数 LEENAI_COMMON_DIR=フォルダ
"""
import io
import os
import pathlib
import subprocess
import sys
import tempfile
import zipfile
from playwright.sync_api import sync_playwright

HERE = pathlib.Path(__file__).resolve().parent
INDEX = pathlib.Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else HERE.parent / 'index.html'
COMMON_DIR = os.environ.get('LEENAI_COMMON_DIR')
OLD_REV = '447ba33'   # v15.17
KEY = 'EXAMPLE-IV-900::1'

# 架空の 1 件: CT 1 本 (写真 4 · 6 枠のうち 空 · 半分 · 満載 · 右扉 · 検査員 · シール に c1..c6 は無し → c1 · c2 · c3 だけ枠に入れる)
# BALING 写真 6 (b1 = ヤード全景 · b2 = 検査員 · b3/b4 = 組 1 · b5/b6 = 使っていない)
FAKE = r"""
()=>{
  const mk=(c)=>{const cv=document.createElement('canvas');cv.width=120;cv.height=90;const x=cv.getContext('2d');x.fillStyle=c;x.fillRect(0,0,120,90);return cv.toDataURL('image/png');};
  let n=0;
  const ph=(id,name,extra)=>{n++;const u=mk('hsl('+(n*47%360)+',60%,50%)');return Object.assign({id,name,thumb:u,b64:u.split(',')[1],hasDate:true},extra||{});};
  const cp=[ph('c1','CT_1.JPG'),ph('c2','CT_2.JPG'),ph('c3','CT_3.JPG'),ph('c4','CT_4.JPG')];
  const bp=[ph('b1','YARD.JPG',{setName:'20260101_0900_aa11',type:'goods_yard',zip:'press',date:'2026-01-01'}),
            ph('b2','INSP.JPG',{setName:'20260101_0900_aa11',type:'inspector',zip:'bara',date:'2026-01-01'}),
            ph('b3','OPEN 1.JPG',{setName:'20260101_0900_aa11',type:'open_bale',zip:'bara'}),
            ph('b4','REB 1.JPG',{setName:'20260101_0900_aa11',type:'rebale',zip:'press'}),
            ph('b5','OPEN 2.JPG',{setName:'20260101_0900_aa11',type:'open_bale',zip:'bara'}),
            ph('b6','REB 2.JPG',{setName:'20260101_0900_aa11',type:'rebale',zip:'press'})];
  const row={groupKey:'EXAMPLE-IV-900::1',ivNo:'EXAMPLE-IV-900',partial:'1',voNo:'X.00.00',packer:'example.test',
             plantJa:'テスト',ctList:['TEST0000001'],workDates:['2026-01-01']};
  const job={row,state:'ok',issues:[],place:'テスト / Test',
    cts:[{ctNo:'TEST0000001',date:'2026-01-01',photos:cp,where:'test',seal:'',sealSrc:'',
          slots:{empty:cp[0],half:cp[1],full:cp[2],right_door:null,inspector:null,cotecna_seal:null},
          hasDate:{empty:true,half:true,full:true},reads:{}}],
    baling:{photos:bp,need:{'OCC':1},short:{},goods:[bp[0]],insp:[bp[1]],
            pairs:[{open:bp[2],rebale:bp[3],item:'OCC',num:1,date:'2026-01-01'}],dates:['2026-01-01'],seqByItem:{}}};
  S.jobs[row.groupKey]=job; S.inspList=[row];
  saveSealRecords=async function(){};   /* 保存はしない */
  document.getElementById('step2').classList.add('active','open');
  renderJob(job);
  return true;
}
"""

GRID = r"""
()=>{
  const pk=document.getElementById('picker');
  const items=[...document.querySelectorAll('#pickerGrid > div')].map(d=>{
    const cs=getComputedStyle(d);
    return {name:(d.querySelector('img')||{}).alt||'',used:d.classList.contains('used'),
            tag:!!d.querySelector('.used-tag'),text:d.textContent,opacity:parseFloat(cs.opacity),filter:cs.filter,
            visible:d.getBoundingClientRect().width>0};
  });
  return {on:pk.classList.contains('on'),display:getComputedStyle(pk).display,title:document.getElementById('pickerTitle').textContent,items};
}
"""

# Word を作る (保存 · 通信は止める) — 先に写真選びを開いて閉じる (開くだけで中身が変わらないこと)
WORD = r"""
async ()=>{
  const job=S.jobs['EXAMPLE-IV-900::1'];
  openPicker('EXAMPLE-IV-900::1',0,'right_door');closePicker();
  openBalingPicker('EXAMPLE-IV-900::1','open',0);closePicker();
  const got={};
  const bv=buildVanDocx,bb=buildBalingDocx;
  buildVanDocx=function(){const r=bv();got.van=r;return r;};
  buildBalingDocx=function(){const r=bb();got.baling=r;return r;};
  await buildReports(job);
  buildVanDocx=bv;buildBalingDocx=bb;
  const pack=async z=>{if(!z)return null;const bl=(z instanceof Blob)?z:new Blob([z]);return Array.from(new Uint8Array(await bl.arrayBuffer()));};
  return {van:await pack(got.van),baling:await pack(got.baling)};
}
"""


def open_page(br, index_path, errors):
    pg = br.new_page(viewport={'width': 1280, 'height': 900})
    pg.on('pageerror', lambda e: errors.append(str(e)))

    def route(r):
        u = r.request.url
        if '/LEENAI_COMMON/' in u:
            if COMMON_DIR:
                f = pathlib.Path(COMMON_DIR) / u.rsplit('/', 1)[-1].split('?')[0]
                return r.fulfill(path=str(f), content_type='text/css' if f.suffix == '.css' else 'application/javascript')
            return r.continue_()
        if u.startswith('file:') or u.startswith('data:') or u.startswith('blob:'):
            return r.continue_()
        return r.abort()   # ログイン · COMPASS · Graph · AI は通さない
    pg.route('**/*', route)
    pg.goto(pathlib.Path(index_path).as_uri())
    pg.wait_for_function('window.LEENAI && document.getElementById("ln-splash") && typeof openPicker==="function"')
    # ログイン後と同じ: splash を隠し #app だけ表示
    pg.evaluate("()=>{document.getElementById('ln-splash').style.display='none';document.getElementById('app').style.display='';}")
    pg.evaluate(FAKE)
    return pg


def grid(pg):
    pg.mouse.move(1, 1)   # マウスが写真の上に残っていると hover (少し濃く) になるので外して見る
    return pg.evaluate(GRID)


def docx_parts(arr):
    if not arr:
        return {}
    z = zipfile.ZipFile(io.BytesIO(bytes(arr)))
    return {n: z.read(n) for n in sorted(z.namelist())}


def main(index_path):
    results = []

    def check(name, ok, detail=''):
        results.append((name, bool(ok)))
        print(('PASS ' if ok else 'FAIL ') + name + ('  ' + str(detail) if detail != '' else ''))

    def by(g):
        return {i['name']: i for i in g['items']}

    def gray(i):
        return i['used'] and i['tag'] and '使用済' in i['text'] and i['opacity'] < 0.5 and 'grayscale' in i['filter'] and i['visible']

    def plain(i):
        return not i['used'] and not i['tag'] and '使用済' not in i['text'] and i['opacity'] == 1 and 'grayscale' not in i['filter']

    repo = HERE.parent
    old_src = subprocess.run(['git', '-C', str(repo), 'show', OLD_REV + ':index.html'], capture_output=True).stdout
    check('v15.17 を git から取り出せる', bool(old_src), OLD_REV)
    tmp = pathlib.Path(tempfile.mkdtemp()) / 'index_v15_17.html'
    tmp.write_bytes(old_src)

    with sync_playwright() as p:
        br = p.chromium.launch(headless=True)
        errors = []
        pg = open_page(br, index_path, errors)
        check('使用済の判定関数がある (usedPhotoIds)', pg.evaluate("()=>typeof usedPhotoIds==='function'"))

        # ① VAN の写真選び (右扉 = 空き枠) — 枠に入っている c1 · c2 · c3 = 灰色 · c4 = そのまま
        pg.click('.slot >> nth=3')   # SLOT_ORDER の 4 番目 = 右扉 (空き)
        g = grid(pg)
        m = by(g)
        check('① VAN 写真選びが見える', g['on'] and g['display'] != 'none', g['title'])
        check('① VAN: 枠に使った 3 枚 = 灰色 + 「使用済」', all(gray(m[k]) for k in ('CT_1.JPG', 'CT_2.JPG', 'CT_3.JPG')),
              [(k, m[k]['opacity'], m[k]['filter']) for k in m])
        check('① VAN: 使っていない 1 枚 = 灰色でない', plain(m['CT_4.JPG']), m['CT_4.JPG'])
        pg.keyboard.press('Escape')

        # ① 今選んでいる枠 (空) に入っている写真も灰色
        pg.click('.slot >> nth=0')
        m = by(grid(pg))
        check('① 今の枠 (空) に入っている写真も灰色', gray(m['CT_1.JPG']), m['CT_1.JPG'])
        pg.keyboard.press('Escape')

        # ② BALING の写真選び (組 1 の開梱) — b1 ~ b4 · VAN の c1 ~ c3 = 灰色 · b5 · b6 · c4 = そのまま
        pg.evaluate("()=>openBalingPicker('EXAMPLE-IV-900::1','open',0)")
        g = grid(pg)
        m = by(g)
        check('② BALING 写真選びが見える', g['on'] and g['display'] != 'none', g['title'])
        check('② BALING: 全景 · 検査員 · 組の開梱 / 再梱包 = 灰色 + 「使用済」',
              all(gray(m[k]) for k in ('YARD.JPG', 'INSP.JPG', 'OPEN 1.JPG', 'REB 1.JPG')), [(k, m[k]['used']) for k in m])
        check('② BALING: 使っていない写真 = 灰色でない', plain(m['OPEN 2.JPG']) and plain(m['REB 2.JPG']) and plain(m['CT_4.JPG']),
              [(k, m[k]['used']) for k in ('OPEN 2.JPG', 'REB 2.JPG', 'CT_4.JPG')])
        check('② BALING: VAN の枠に使った CT 写真も灰色 (同じ件の PHOTO REPORT)', gray(m['CT_1.JPG']), m['CT_1.JPG'])

        # ④ 組 1 の開梱を OPEN 1 → OPEN 2 に選び直す → もう一度開くと OPEN 1 は灰色でなく OPEN 2 が灰色
        pg.click('#pickerGrid > div:has(img[alt="OPEN 2.JPG"])')
        st = pg.evaluate("()=>{const B=S.jobs['EXAMPLE-IV-900::1'].baling;return {on:document.getElementById('picker').classList.contains('on'),open:B.pairs[0].open.name}}")
        check('④ BALING: 選んだ写真が組 1 の開梱に入る · 閉じる', st['open'] == 'OPEN 2.JPG' and not st['on'], st)
        pg.evaluate("()=>openBalingPicker('EXAMPLE-IV-900::1','open',0)")
        m = by(grid(pg))
        check('④ BALING: 外した OPEN 1 = 灰色でなくなる', plain(m['OPEN 1.JPG']), m['OPEN 1.JPG'])
        check('④ BALING: 新しく入れた OPEN 2 = 灰色', gray(m['OPEN 2.JPG']), m['OPEN 2.JPG'])

        # ③ 灰色の写真 (検査員 INSP) を押しても選べる (ここでは組 1 の開梱に)
        pg.click('#pickerGrid > div:has(img[alt="INSP.JPG"])')
        got = pg.evaluate("()=>S.jobs['EXAMPLE-IV-900::1'].baling.pairs[0].open.name")
        check('③ BALING: 灰色 (使用済) の写真を押しても選べる', got == 'INSP.JPG', got)

        # ③ VAN: 灰色の c3 (満載の枠) を 右扉 に選ぶ → 選べる (今まで通り 元の枠からは外れる)
        pg.click('.slot >> nth=3')
        pg.click('#pickerGrid > div:has(img[alt="CT_3.JPG"])')
        s = pg.evaluate("()=>{const c=S.jobs['EXAMPLE-IV-900::1'].cts[0];return {rd:c.slots.right_door&&c.slots.right_door.name,full:c.slots.full&&c.slots.full.name}}")
        check('③ VAN: 灰色 (使用済) の写真を押しても選べる (元の枠からは外れる = 今まで通り)', s['rd'] == 'CT_3.JPG' and s['full'] is None, s)

        # ④ VAN: 半分の枠を c2 → c4 に選び直す → c2 灰色でなく c4 灰色
        pg.click('.slot >> nth=1')
        pg.click('#pickerGrid > div:has(img[alt="CT_4.JPG"])')
        pg.click('.slot >> nth=1')
        m = by(grid(pg))
        check('④ VAN: 外した CT_2 = 灰色でなくなる', plain(m['CT_2.JPG']), m['CT_2.JPG'])
        check('④ VAN: 新しく入れた CT_4 = 灰色', gray(m['CT_4.JPG']), m['CT_4.JPG'])
        pg.keyboard.press('Escape')
        check('ページのエラー 0', not errors, errors[:3])
        pg.close()

        # ⑤ Word = v15.17 と同じ (同じ入力 · 写真選びを開いて閉じたあと)
        e_new, e_old = [], []
        pn = open_page(br, index_path, e_new)
        wn = pn.evaluate(WORD)
        pn.close()
        wo = {}
        if old_src:
            po = open_page(br, tmp, e_old)
            wo = po.evaluate(WORD)
            po.close()
        for kind in ('van', 'baling'):
            pa, pb = docx_parts(wn.get(kind)), docx_parts(wo.get(kind))
            diff = [n for n in sorted(set(pa) | set(pb)) if pa.get(n) != pb.get(n)]
            check(f'⑤ {kind} Word ができる', bool(pa), '')
            check(f'⑤ {kind} Word のファイル全体 = v15.17 と 1 バイトも違わない', wn.get(kind) and wn.get(kind) == wo.get(kind),
                  (len(wn.get(kind) or []), len(wo.get(kind) or []), diff[:3]))
        check('⑤ ページのエラー 0', not e_new and not e_old, (e_new[:2], e_old[:2]))
        br.close()

    bad = [r for r in results if not r[1]]
    print(f'\n{len(results) - len(bad)} / {len(results)} PASS')
    return 0 if not bad else 1


if __name__ == '__main__':
    sys.exit(main(INDEX))
