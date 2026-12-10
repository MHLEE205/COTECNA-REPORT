# -*- coding: utf-8 -*-
"""C-02 写真選び (#picker) の表示試験 — R2 (REQ 0001 #1 「選ぶ」 が反応しない)
✦ Powered by LEENAI Automation System

本物の LEENAI_COMMON (Pages の leenai-common.js / .css) を読み込んだ状態で index.html を開き、
ログイン後と同じ画面 (#app を表示) にしてから、架空の 1 件 (example.test の値だけ) を描き、
実際のクリックで写真選びの画面が「見える」かを確かめる。

原因 (v15.13 以前): LEENAI.init() が <body> 直下の要素すべてに style.display='none' を付け、
ログイン後は #app だけ戻す。#picker は #app の外にあったため、.picker.on{display:flex} を
付けてもインラインの display:none が勝ち、画面に何も出なかった。

使い方:  python tests/test_picker_visible.py [index.html のパス]
必要: Python Playwright と Chromium (この PC に既にあるもの) · ネット (共通ファイルを読むだけ)
共通ファイルを手元の写しで試すとき: 環境変数 LEENAI_COMMON_DIR=フォルダ (leenai-common.js / .css)
"""
import os
import sys
import pathlib
from playwright.sync_api import sync_playwright

HERE = pathlib.Path(__file__).resolve().parent
INDEX = pathlib.Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else HERE.parent / 'index.html'
COMMON_DIR = os.environ.get('LEENAI_COMMON_DIR')

PNG = ('data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk'
       '+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==')

FAKE_JOB = r"""
(png)=>{
  const ph=(n,extra)=>Object.assign({id:'t'+n,name:'TEST_'+n+'.JPG',thumb:png,date:'2026-01-01',hasDate:true},extra||{});
  const row={groupKey:'EXAMPLE-IV-001::1',ivNo:'EXAMPLE-IV-001',partial:'1',voNo:'X.00.00',packer:'example.test',
             plantJa:'テスト',ctList:['TEST0000001'],workDates:['2026-01-01']};
  const photos=[ph(1),ph(2),ph(3)];
  const job={row,state:'ng',issues:[],place:'テスト / Test',
    cts:[{ctNo:'TEST0000001',date:'2026-01-01',photos,where:'test',seal:'',sealSrc:'',
          slots:{empty:null,half:null,full:null,right_door:null,inspector:null,cotecna_seal:null},hasDate:{},reads:{}}],
    baling:{photos:[ph(11,{type:'open_bale',zip:'bara'}),ph(12,{type:'rebale',zip:'press'})],
            need:{'TEST':1},short:{'TEST':1},goods:[],insp:[],pairs:[{open:null,rebale:null,item:'TEST'}],dates:['2026-01-01'],seqByItem:{}}};
  S.jobs[row.groupKey]=job; S.inspList=[row];
  addIssue(job,'red','TEST0000001: 空 の写真がありません',{ct:'TEST0000001',slot:'empty',kind:'slot'});
  document.getElementById('step2').classList.add('active','open');  /* proceedSelected と同じ */
  renderJob(job);
  return true;
}
"""

VISIBLE = r"""
()=>{
  const pk=document.getElementById('picker');
  const cs=getComputedStyle(pk);
  const box=pk.querySelector('.picker-box');
  const r=box?box.getBoundingClientRect():{width:0,height:0,left:0,top:0};
  const hit=document.elementFromPoint(r.left+r.width/2,r.top+Math.min(20,r.height/2));
  return {on:pk.classList.contains('on'),display:cs.display,w:r.width,h:r.height,
          hitInside:!!(hit&&pk.contains(hit)),title:(document.getElementById('pickerTitle')||{}).textContent||''};
}
"""


def run(index_path):
    results = []

    def check(name, ok, detail=''):
        results.append((name, bool(ok), detail))
        print(('PASS ' if ok else 'FAIL ') + name + ('  ' + str(detail) if detail else ''))

    with sync_playwright() as p:
        br = p.chromium.launch(headless=True)
        pg = br.new_page(viewport={'width': 1280, 'height': 900})
        errors = []
        pg.on('pageerror', lambda e: errors.append(str(e)))
        # console.error は 6) でわざと出る (safeUi が記録する) ので数えない · 捕まらない例外だけ数える
        # 外へ出る通信は共通ファイルの GET だけ許す (ログイン · COMPASS · Graph · AI は止める)
        def route(r):
            u = r.request.url
            if '/LEENAI_COMMON/' in u:
                if COMMON_DIR:
                    f = pathlib.Path(COMMON_DIR) / u.rsplit('/', 1)[-1].split('?')[0]
                    ctype = 'text/css' if f.suffix == '.css' else 'application/javascript'
                    return r.fulfill(path=str(f), content_type=ctype)
                return r.continue_()
            if u.startswith('file:') or u.startswith('data:'):
                return r.continue_()
            return r.abort()
        pg.route('**/*', route)
        def click(sel):
            try:
                pg.click(sel, timeout=3000)
                return True
            except Exception as e:  # 見えない要素は押せない = 不合格として続ける
                check('押せる: ' + sel, False, str(e).splitlines()[0])
                return False
        pg.goto(index_path.as_uri())
        pg.wait_for_function('window.LEENAI && document.getElementById("ln-splash")')
        # LEENAI.init 直後: <body> 直下は全部 display:none (共通の仕様) — これが原因の前提
        pre = pg.evaluate("()=>document.getElementById('picker').style.display")
        print('info  init 後の #picker インライン display =', repr(pre))
        # ログイン後と同じ: 共通の _showApp は splash を隠し #app だけ表示に戻す
        pg.evaluate("()=>{document.getElementById('ln-splash').style.display='none';document.getElementById('app').style.display='';}")
        pg.evaluate(FAKE_JOB, PNG)

        # 1) BALING 空き枠 「選ぶ」 (ヤード全景)
        click('.bcell >> nth=0')
        v = pg.evaluate(VISIBLE)
        check('BALING 「選ぶ」 で写真選びが見える', v['on'] and v['display'] != 'none' and v['w'] > 0 and v['hitInside'], v)
        n = pg.locator('#pickerGrid > div').count()
        check('BALING 候補が並ぶ (BALING 2 + CT 3)', n == 5, n)
        click('#pickerGrid > div >> nth=0')
        v2 = pg.evaluate(VISIBLE)
        check('写真を選ぶと閉じる', not v2['on'], v2)
        got = pg.evaluate("()=>{const B=S.jobs['EXAMPLE-IV-001::1'].baling;return B.goods.length?B.goods[0].name:''}")
        check('選んだ写真がヤード全景に入る', got.startswith('TEST_'), got)

        # 2) VAN の枠 (openPicker)
        click('.slot >> nth=0')
        v = pg.evaluate(VISIBLE)
        check('VAN の枠で写真選びが見える', v['on'] and v['display'] != 'none' and v['hitInside'], v)
        pg.keyboard.press('Escape')
        check('Esc で閉じる', not pg.evaluate(VISIBLE)['on'])

        # 3) 組を足す (addPair → openBalingPicker)
        click('text=組を足す')
        v = pg.evaluate(VISIBLE)
        check('「組を足す」 で写真選びが見える', v['on'] and v['display'] != 'none' and v['hitInside'], v)
        click('#picker >> text=閉じる')
        check('「閉じる」 で閉じる', not pg.evaluate(VISIBLE)['on'])

        # 4) 処理中 (state=run) に VAN の枠を押す → 黙って終わらず理由が出る
        pg.evaluate("()=>{S.jobs['EXAMPLE-IV-001::1'].state='run';}")
        click('.slot >> nth=0')
        last = pg.evaluate("()=>{const b=document.getElementById('logBox');return b.lastElementChild?b.lastElementChild.textContent:''}")
        toast = pg.evaluate("()=>{const w=document.querySelector('.ln-toast-wrap');return w?w.textContent:''}")
        check('処理中は理由を記録に残す', '処理中' in last, last[-80:])
        check('処理中は画面に一言出す', '処理中' in toast, toast[-80:])
        check('処理中は写真選びを開かない', not pg.evaluate(VISIBLE)['on'])

        # 5) 無い件 (key 不一致) → 記録に err
        pg.evaluate("()=>{S.jobs['EXAMPLE-IV-001::1'].state='ng';openBalingPicker('NO-SUCH::0','goods',0);}")
        last = pg.evaluate("()=>{const b=document.getElementById('logBox');return b.lastElementChild?b.lastElementChild.textContent:''}")
        toast = pg.evaluate("()=>{const w=document.querySelector('.ln-toast-wrap');return w?w.textContent:''}")
        check('件が見つからないときは記録と画面に理由', '見つかりません' in last and '見つかりません' in toast, last[-80:])

        # 6) 例外 (写真データが壊れている) → 黙って終わらない
        pg.evaluate("()=>{const j=S.jobs['EXAMPLE-IV-001::1'];j.cts[0].photos=null;}")
        click('.slot >> nth=0')
        last = pg.evaluate("()=>{const b=document.getElementById('logBox');return b.lastElementChild?b.lastElementChild.innerHTML:''}")
        lastcls = pg.evaluate("()=>{const b=document.getElementById('logBox');return b.lastElementChild?b.lastElementChild.className:''}")
        check('関数の中の例外は記録に err', lastcls == 'log-err' and 'エラー' in last, (lastcls, last[-60:]))

        check('ページのエラー 0', not errors, errors[:3])
        br.close()
    bad = [r for r in results if not r[1]]
    print(f'\n{len(results) - len(bad)} / {len(results)} PASS')
    return 0 if not bad else 1


if __name__ == '__main__':
    sys.exit(run(INDEX))
